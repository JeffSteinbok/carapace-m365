#!/usr/bin/env node

import { prepareRotation, rollback } from "./rotation.mjs";
import http from "node:http";
import crypto from "node:crypto";
import { writeFileSync } from "node:fs";
import { setTimeout as delay } from "node:timers/promises";
import { spawn } from "node:child_process";
import {
  DEFAULT_M365_FEATURES,
  M365_FEATURES,
  deriveAllowedGraphScopes,
  inferM365FeaturesFromScopes,
  normalizeGraphScopeNames,
  parseM365Features,
} from "../packages/m365-graph-auth/src/feature-policy.js";

const DEFAULT_CLIENT_ID = "0c3df71b-4dc2-49a7-b6e7-e5c3c48bf501";

function arg(name, fallback) {
  const index = process.argv.indexOf(`--${name}`);
  return index !== -1 && process.argv[index + 1]
    ? process.argv[index + 1]
    : fallback;
}

function hasArg(name) {
  return process.argv.includes(`--${name}`);
}

function printHelp() {
  console.log(`Microsoft 365 PKCE login

Usage:
  npm run login -- --token-file <new-private-file>
  npm run login -- --features Mail.Read,Mail.Send
  npm run login -- --scopes "Mail.Read Files.Read"

Options:
  --features <list>  Comma-separated feature names
  --device-code      Sign in on a separate device (requires public client flows)
  --token-file <p>   Write refresh token to a new private file
  --env-file <p>     Existing private env file (repeatable, requires state and mailbox)
  --webhook-state <p> Existing private webhook JSON
  --expected-mailbox <address> Check inbox recipients before updating files
  --rollback <dir>   Restore an unchanged installation from a private backup
  --scopes <list>    Explicit comma- or space-separated delegated scopes
  --client-id <id>   Azure application client ID
  --tenant <tenant>  consumers (default), common, organizations, or tenant ID
  --port <port>      Loopback callback port (default 53682)
  --list-features    Print available feature names
  --help             Show this help

The default enables the core Microsoft 365 consent:
  ${DEFAULT_M365_FEATURES.join(", ")}

offline_access and openid are added only to this interactive authorization
request so Microsoft can issue a refresh token.`);
}

if (hasArg("help")) {
  printHelp();
  process.exit(0);
}
if (hasArg("list-features")) {
  for (const feature of M365_FEATURES) {
    console.log(
      `${feature.padEnd(26)} ${deriveAllowedGraphScopes([feature]).join(" ")}`,
    );
  }
  process.exit(0);
}

if (hasArg("rollback")) {
  try {
    if (process.argv.length !== 4) throw new Error();
    rollback(arg("rollback"));
    console.log("Restored. Restart the webhook service.");
    process.exit(0);
  } catch {
    console.error("Rollback refused or incomplete. Check backup and concurrent changes.");
    process.exit(1);
  }
}

const clientId = arg(
  "client-id",
  process.env.M365_CLIENT_ID || DEFAULT_CLIENT_ID,
);
const tenant = arg(
  "tenant",
  process.env.M365_TENANT || "consumers",
);
const port = Number(arg("port", "53682"));
if (!Number.isInteger(port) || port < 1 || port > 65535) {
  console.error("Error: --port must be an integer between 1 and 65535.");
  process.exit(1);
}

const explicitScopes = arg("scopes", "");
let requestedFeatures;
try {
  requestedFeatures = parseM365Features(
    arg("features", DEFAULT_M365_FEATURES.join(",")),
  );
} catch (error) {
  console.error(`Error: ${error.message}`);
  console.error("Run with --list-features to see valid names.");
  process.exit(1);
}

// Consent to every scope the broker may request for these features, including
// the read scopes that write features imply: read tools ask for Mail.Read or
// Calendars.Read, and Microsoft refuses a scope that wasn't consented by name
// even when its ReadWrite scope was (AADSTS70000, "scopes requested are
// unauthorized").
const explicitList = explicitScopes
  ? normalizeGraphScopeNames(explicitScopes.split(/[\s,]+/))
  : [];
const inferred = explicitScopes
  ? inferM365FeaturesFromScopes(explicitList)
  : { features: requestedFeatures, unknownScopes: [] };
const delegatedScopes = normalizeGraphScopeNames([
  ...explicitList,
  ...deriveAllowedGraphScopes(inferred.features),
]);
const scopes = normalizeGraphScopeNames([
  ...delegatedScopes,
  "offline_access",
  "openid",
  ...(hasArg("env-file") ? ["profile", "email"] : []),
]);
if (delegatedScopes.length === 0) {
  console.error("Error: select at least one feature or delegated scope.");
  process.exit(1);
}
if (inferred.unknownScopes.length) {
  console.warn(
    `Warning: these scopes are not represented by supported Microsoft 365 features: ${inferred.unknownScopes.join(", ")}`,
  );
  console.warn(
    "The broker will reject them until its shared feature policy and configured allowlist are updated manually.",
  );
}

const redirectUri = `http://localhost:${port}`;
const authUrlBase =
  `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/authorize`;
const tokenUrl =
  `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`;

function base64url(buffer) {
  return buffer.toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

function openBrowser(url) {
  const command = process.platform === "darwin"
    ? "open"
    : process.platform === "win32"
      ? "cmd"
      : "xdg-open";
  const args = process.platform === "win32"
    ? ["/c", "start", "", url]
    : [url];
  try {
    const child = spawn(command, args, { stdio: "ignore", detached: true });
    child.on("error", () => console.error("Open the sign-in URL manually."));
    child.unref();
  } catch {
    // The authorization URL is also printed for manual use.
  }
}

const verifier = base64url(crypto.randomBytes(32));
const challenge = base64url(crypto.createHash("sha256").update(verifier).digest());
const state = base64url(crypto.randomBytes(16));
const scope = scopes.join(" ");

async function exchange(code) {
  const response = await fetch(tokenUrl, {
    method: "POST",
    redirect: "error",
    signal: AbortSignal.timeout(30_000),
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: clientId,
      grant_type: "authorization_code",
      code,
      redirect_uri: redirectUri,
      code_verifier: verifier,
      scope,
    }),
  });
  const body = await response.json();
  if (!response.ok && !body.error) {
    body.error = `HTTP ${response.status}`;
  }
  return body;
}

const tokenFile = arg("token-file", "");
let rotate;
try {
  const envFiles = process.argv.flatMap((value, i) => value === "--env-file" ? [process.argv[i + 1]] : []);
  if (envFiles.length || hasArg("webhook-state") || hasArg("expected-mailbox")) {
    if (hasArg("token-file")) throw new Error();
    rotate = prepareRotation(envFiles, arg("webhook-state"), arg("expected-mailbox"));
  } else if (!tokenFile || tokenFile.startsWith("--")) throw new Error();
} catch {
  console.error("Specify --token-file or check private --env-file, --webhook-state and --expected-mailbox inputs.");
  process.exit(1);
}

async function postOAuth(url, parameters) {
  const response = await fetch(url, {
    method: "POST",
    redirect: "error",
    body: new URLSearchParams(parameters),
    signal: AbortSignal.timeout(30_000),
  });
  return response.json();
}

async function deviceLogin() {
  const device = await postOAuth(tokenUrl.replace(/\/token$/, "/devicecode"), { client_id: clientId, scope });
  if (!device.device_code || !device.user_code || !device.verification_uri || !device.expires_in) {
    throw new Error(`Device authorization failed: ${device.error ?? "invalid response"}`);
  }
  console.log(`Open ${device.verification_uri} and enter ${device.user_code}.`);
  const expires = Date.now() + device.expires_in * 1000;
  let interval = Math.max(5, Number(device.interval) || 0);
  while (Date.now() + interval * 1000 < expires) {
    await delay(interval * 1000);
    const tokens = await postOAuth(tokenUrl, {
      client_id: clientId,
      grant_type: "urn:ietf:params:oauth:grant-type:device_code",
      device_code: device.device_code,
    });
    if (tokens.refresh_token) return tokens;
    if (tokens.error === "authorization_pending") continue;
    if (tokens.error === "slow_down") {
      interval += 5;
      continue;
    }
    throw new Error(`Device sign-in failed: ${tokens.error ?? "no refresh token"}`);
  }
  throw new Error("The Microsoft device code expired");
}

async function saveToken(tokens) {
  if (rotate) {
    await rotate(tokens, delegatedScopes);
    console.log("Inbox verified and files updated. Restart the webhook service to renew subscriptions.");
    return;
  }
  // Rotation verifies the whole grant separately. Never seed a new rules
  // account with a partial grant that can break existing features.
  if (inferred.features.some(feature => feature === "MailboxSettings.Read" || feature === "MailboxSettings.ReadWrite")) {
    const granted = new Set(tokens.scope?.toLowerCase().split(/\s+/));
    if (delegatedScopes.some(scope => !granted.has(scope.toLowerCase()))) {
      throw new Error("Microsoft did not grant all requested scopes");
    }
  }
  const token = tokens.refresh_token;
  writeFileSync(tokenFile, token + "\n", { mode: 0o600, flag: "wx" });
  console.log("Refresh token saved to the private output file.");
}

if (hasArg("device-code")) {
  try {
    await saveToken(await deviceLogin());
  } catch (error) {
    console.error("Login or save failed. Check mailbox, scopes and concurrent changes.");
    process.exitCode = 1;
  }
}

if (!hasArg("device-code")) {
const authorizationUrl = `${authUrlBase}?${new URLSearchParams({
  client_id: clientId,
  response_type: "code",
  redirect_uri: redirectUri,
  response_mode: "query",
  scope,
  state,
  code_challenge: challenge,
  code_challenge_method: "S256",
})}`;

console.log(clientId === DEFAULT_CLIENT_ID
  ? `Using the published app registration (${clientId}).`
  : `Using client ID ${clientId}.`);
console.log(`Tenant: ${tenant}`);
console.log(`Delegated Graph scopes: ${delegatedScopes.join(" ")}`);

const server = http.createServer(async (req, res) => {
  let url;
  try {
    url = new URL(req.url, redirectUri);
  } catch {
    res.writeHead(400).end();
    return;
  }
  if (url.pathname !== "/") {
    res.writeHead(404).end();
    return;
  }
  if (url.searchParams.get("state") !== state) {
    res.writeHead(400).end("State mismatch");
    return;
  }
  const authError = url.searchParams.get("error");
  if (authError) {
    res.writeHead(400, { "Content-Type": "text/html; charset=utf-8" });
    res.end(`<h1>Login failed</h1>`);
    console.error("Authorization failed.");
    server.close();
    process.exitCode = 1;
    return;
  }
  const code = url.searchParams.get("code");
  if (!code) {
    res.writeHead(400).end("Missing code");
    return;
  }

  try {
    const tokens = await exchange(code);
    if (tokens.error || !tokens.refresh_token) {
      res.writeHead(400, { "Content-Type": "text/html; charset=utf-8" });
      res.end(`<h1>Token exchange failed</h1>`);
      console.error("Token exchange failed.");
      process.exitCode = 1;
      return;
    }
    await saveToken(tokens);
    res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
    res.end("<h1>Signed in</h1><p>You can close this tab and return to the terminal.</p>");
  } catch (error) {
    res.writeHead(500, { "Content-Type": "text/html; charset=utf-8" });
    res.end("<h1>Token exchange failed</h1>");
    console.error("Login or save failed. Check mailbox, scopes and concurrent changes.");
    process.exitCode = 1;
  } finally {
    server.close();
  }
});

server.listen(port, "127.0.0.1", () => {
  console.log(`Listening on ${redirectUri} for the OAuth redirect.`);
  console.log("Opening your browser. If it does not open, paste this URL:\n");
  console.log(`${authorizationUrl}\n`);
  openBrowser(authorizationUrl);
});

}
