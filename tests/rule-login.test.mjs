import { afterEach, expect, it, vi } from "vitest";
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

vi.mock("node:timers/promises", () => ({ setTimeout: async () => {} }));
const originalArgv = process.argv;
const originalExit = process.exitCode;
let dir;
afterEach(() => {
  process.argv = originalArgv;
  process.exitCode = originalExit;
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  rmSync(dir, { recursive: true, force: true });
});

const all = ["Mail.ReadWrite", "Mail.Read", "MailboxSettings.ReadWrite", "MailboxSettings.Read"];
it.each([
  ["--features", "Mail.ReadWrite,MailboxSettings.ReadWrite", all],
  ["--scopes", "MailboxSettings.ReadWrite Mail.ReadWrite", all],
  ["--features", "Mail.ReadWrite,MailboxSettings.ReadWrite", all.slice(0, -1)],
  ["--features", "Mail.ReadWrite,MailboxSettings.ReadWrite", all.slice(1)],
  ...["Notes.Read", "Notes.ReadWrite", "Notes.Create", "Files.Read"].map(scope => ["--features", scope, [scope], [scope]]),
  ["--features", "Notes.Read,Notes.Create", ["Notes.Read"], ["Notes.Read", "Notes.Create"]],
])("checks the entire mocked device grant for %s %s (%j)", async (flag, selection, grants, requested = all) => {
  vi.resetModules();
  dir = mkdtempSync(join(tmpdir(), "rule-login-"));
  const output = join(dir, "mock-token");
  process.argv = ["node", "login.mjs", "--device-code", "--client-id", "mock", "--tenant", "consumers",
    "--token-file", output, flag, selection];
  vi.spyOn(console, "log").mockImplementation(() => {});
  vi.spyOn(console, "error").mockImplementation(() => {});
  const http = vi.fn()
    .mockResolvedValueOnce(Response.json({
      device_code: "sample", user_code: "sample", verification_uri: "https://example.org", expires_in: 60,
    }))
    .mockResolvedValueOnce(Response.json({ refresh_token: "test-only", scope: grants.join(" ") }));
  vi.stubGlobal("fetch", http);
  await import("../scripts/login.mjs");
  expect(http).toHaveBeenCalledTimes(2);
  expect(http.mock.calls[0][1].body.get("scope").split(" ").sort())
    .toEqual([...requested, "offline_access", "openid"].sort());
  for (const [, init] of http.mock.calls) {
    expect(init.redirect).toBe("error");
    expect(init.signal).toBeInstanceOf(AbortSignal);
  }
  if (grants.length === requested.length) {
    expect(readFileSync(output, "utf8")).toBe("test-only\n");
    if (process.platform !== "win32") expect(statSync(output).mode & 0o777).toBe(0o600);
  } else {
    expect(process.exitCode).toBe(1);
    expect(existsSync(output)).toBe(false);
  }
});

it.each(["Mail.ReadWrite", "", undefined, "Mail.ReadWrite Mail.Read", "Mail.ReadWrite Mail.Read Contacts.Read",
  "Mail.ReadWrite Mail.Read Contacts.Read Calendars.ReadBasic"])(
  "requires a complete work grant even without mailbox rules (%s)", async scope => {
    vi.resetModules();
    dir = mkdtempSync(join(tmpdir(), "work-login-"));
    const output = join(dir, "mock-token");
    process.argv = ["node", "login.mjs", "--device-code", "--client-id", "work-app", "--tenant", "organizations",
      "--token-file", output, "--features", "Mail.ReadWrite,Contacts.Read,Calendars.ReadBasic"];
    vi.spyOn(console, "log").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
    const request = vi.fn()
      .mockResolvedValueOnce(Response.json({
        device_code: "code", user_code: "user", verification_uri: "https://example.org", expires_in: 60,
      }))
      .mockResolvedValueOnce(Response.json({ refresh_token: "test-only", scope }));
    vi.stubGlobal("fetch", request);
    await import("../scripts/login.mjs");
    expect(request.mock.calls.map(([url]) => url)).toEqual([
      "https://login.microsoftonline.com/organizations/oauth2/v2.0/devicecode",
      "https://login.microsoftonline.com/organizations/oauth2/v2.0/token",
    ]);
    expect(request.mock.calls[0][1].body.get("scope")).toBe("Mail.ReadWrite Contacts.Read Calendars.ReadBasic Mail.Read offline_access openid");
    expect(request.mock.calls[1][1].body.get("client_id")).toBe("work-app");
    expect(existsSync(output)).toBe(scope === "Mail.ReadWrite Mail.Read Contacts.Read Calendars.ReadBasic");
  },
);
