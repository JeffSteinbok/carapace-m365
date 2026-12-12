import { afterEach, beforeEach, expect, it, vi } from "vitest";
import fs from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { syncBuiltinESMExports } from "node:module";
import { prepareRotation, rollback } from "../scripts/rotation.mjs";

let dir, env, gateway, state;
const address = "user@example.org";
const original = "M365_REFRESH_TOKEN=old\n";
const tokens = {
  access_token: "sample", refresh_token: "new!$$*",
  scope: "Mail.Read", id_token: "x." + Buffer.from(JSON.stringify({ email: address })).toString("base64url") + ".x",
};
const inbox = recipient => Response.json({ value: [{ toRecipients: [{ emailAddress: { address: recipient } }] }] });
const prepare = () => prepareRotation([env, gateway], state, address);
const read = p => fs.readFileSync(p, "utf8");
const backup = () => join(dir, fs.readdirSync(dir).find(f => f.includes(".backup-")));

beforeEach(() => {
  dir = fs.realpathSync(fs.mkdtempSync(join(tmpdir(), "rotation-")));
  env = join(dir, ".env");
  gateway = join(dir, "gateway");
  state = join(dir, "state");
  fs.writeFileSync(env, original, { mode: 0o600 });
  fs.writeFileSync(gateway, "export M365_REFRESH_TOKEN='old'\n", { mode: 0o600 });
  fs.writeFileSync(state, JSON.stringify({ refreshToken: "broker", other: 1 }), { mode: 0o600 });
  vi.stubGlobal("fetch", vi.fn(async () => inbox(address.toUpperCase())));
  vi.spyOn(console, "log").mockImplementation(() => {});
});

afterEach(() => {
  vi.restoreAllMocks();
  syncBuiltinESMExports();
  vi.unstubAllGlobals();
  fs.rmSync(dir, { recursive: true, force: true });
});

it("checks inbox without a subscription, preserves quoting and rolls back", async () => {
  await prepare()(tokens, ["Mail.Read"]);
  expect(fetch).toHaveBeenCalledOnce();
  expect(fetch.mock.calls[0][0]).toContain("/me/mailFolders/inbox/messages");
  expect(read(env)).toBe("M365_REFRESH_TOKEN=" + tokens.refresh_token + "\n");
  expect(read(gateway)).toBe("export M365_REFRESH_TOKEN='" + tokens.refresh_token + "'\n");
  expect(JSON.parse(read(state))).toEqual({ refreshToken: tokens.refresh_token, other: 1 });
  expect(JSON.stringify(console.log.mock.calls)).not.toContain(tokens.refresh_token);
  for (const name of fs.readdirSync(backup())) expect(fs.statSync(join(backup(), name)).mode & 0o777).toBe(0o600);
  rollback(backup());
  expect(read(env)).toBe(original);
  expect(JSON.parse(read(state)).refreshToken).toBe("broker");
});

it("refuses an unexpected inbox", async () => {
  fetch.mockResolvedValueOnce(inbox("someone@example.org"));
  await expect(prepare()(tokens, [])).rejects.toThrow();
  expect(read(env)).toBe(original);
});

it("blocks changed state during sign-in and after installation", async () => {
  const rotate = prepare();
  fs.writeFileSync(state, '{"refreshToken":"elsewhere"}');
  await expect(rotate(tokens, [])).rejects.toThrow();
  expect(read(env)).toBe(original);
  await prepare()(tokens, []);
  fs.writeFileSync(state, '{"refreshToken":"later"}');
  expect(() => rollback(backup())).toThrow();
  expect(read(env)).toContain(tokens.refresh_token);
});

it("undoes earlier writes if a subsequent rename fails", async () => {
  const rename = fs.renameSync;
  vi.spyOn(fs, "renameSync").mockImplementation((src, dst) => {
    if (dst === gateway) throw new Error("disk failure");
    rename(src, dst);
  });
  syncBuiltinESMExports();
  await expect(prepare()(tokens, [])).rejects.toThrow();
  expect(read(env)).toBe(original);
});

it("rejects duplicated keys, unsafe files and missing grants", async () => {
  await expect(prepare()(tokens, ["Mail.Send"])).rejects.toThrow();
  fs.writeFileSync(env, original.repeat(2));
  expect(prepare).toThrow();
  fs.writeFileSync(env, original);
  fs.chmodSync(state, 0o644);
  expect(prepare).toThrow();
});

it("recovers an interrupted commit but never steals a live lock", async () => {
  fs.writeFileSync(state, '{"refreshToken":"broker","subscriptionId":"prior","expirationDateTime":"2099-01-01"}');
  await prepare()(tokens, []);
  expect(Date.parse(JSON.parse(read(state)).expirationDateTime)).toBe(0);
  const folder = backup();
  const paths = [env, gateway, state];
  for (const [i, path] of paths.entries()) {
    if (i) fs.writeFileSync(path, read(join(folder, String(i))));
    fs.mkdirSync(path + ".rotation-lock");
    fs.writeFileSync(join(path + ".rotation-lock", process.pid + "-abc"), "");
  }
  expect(() => rollback(folder)).toThrow();
  expect(read(env)).toContain(tokens.refresh_token);
  const kill = vi.spyOn(process, "kill").mockImplementation(() => {
    throw Object.assign(new Error("no such process"), { code: "ESRCH" });
  });
  rollback(folder);
  kill.mockRestore();
  expect(read(env)).toBe(original);
  for (const path of paths) expect(fs.existsSync(path + ".rotation-lock")).toBe(false);
  await prepare()(tokens, []);
});

it("preserves previous grants and checks both rules scopes before verified rotation", async () => {
  const scopes = ["Mail.Read", "Mail.Send", "MailboxSettings.Read", "MailboxSettings.ReadWrite"];
  for (const missing of scopes) {
    await expect(prepare()({ ...tokens, scope: scopes.filter(s => s !== missing).join(" ") }, scopes))
      .rejects.toThrow();
    expect(read(env)).toBe(original);
  }
  expect(fetch).not.toHaveBeenCalled();
  await prepare()({ ...tokens, scope: scopes.join(" ") }, scopes);
  expect(fetch).toHaveBeenCalledOnce();
  expect(JSON.parse(read(state)).refreshToken).toBe(tokens.refresh_token);
});
