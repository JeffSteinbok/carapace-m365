import { fixture, bindTestCaller } from "./account-fixture.js";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import type { PluginTool } from "carapace-plugin-sdk";
import { createEntry } from "../src/plugin.js";
import { GRAPH_BASE } from "../src/graph-url.js";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";

const versions = "m365_files_versions";
const sharing = "m365_files_sharing";
const notebooks = "m365_notes_notebooks";
const sections = "m365_notes_sections";
const pages = "m365_notes_pages";
const read = "m365_notes_read";
const search = "m365_notes_search";
const create = "m365_notes_create";
const append = "m365_notes_append";
const all = [versions, sharing, notebooks, sections, pages, read, search, create, append];
const features = ["Files.Read", "Notes.Create", "Notes.Read", "Notes.ReadWrite"];
const notes = GRAPH_BASE + "/me/onenote";
const drive = GRAPH_BASE + "/me/drive";
let seq = 0;
function profile(features: string[], optionalTools: string[]) {
  return { features, optionalTools, tokenBrokerUrl: "https://broker.invalid/token/test" + ++seq,
    tokenBrokerSecret: "mock-secret-" + seq };
}
function registered(config: object) {
  const tools: Record<string, PluginTool & ((ctx: { agentId: string }) => PluginTool | null)> = {};
  createEntry().register({
    pluginConfig: "accounts" in config ? { ...config } : fixture({ ...config }, ["test", "guest"]),
    registerTool(tool, opts) { tools[opts!.name!] = bindTestCaller(tool) as typeof tools[string]; },
  });
  return tools;
}
const call = async (tool: PluginTool, params: object) => (await tool.execute("call", params)).details;
const json = (data: object, status = 200): MockResponse => [JSON.stringify(data), status];
const grant = (scope: string) => json({ access_token: "fake", scope });
const page = (value: object[], next?: string) => json({ value, "@odata.nextLink": next });
const body = (wire: ReturnType<typeof mockHttpsSeq>, i: number) => wire.mock.results[i].value.write.mock.calls[0][0];
const file = { id: "F/=", name: "Memo.txt", file: {}, parentReference: { id: "root" }, webUrl: "PRIVATE" };
const target = { item_id: file.id };
const root = json({ id: "root", root: {}, folder: {} });
const allowed = [json(file), root, root];
const denied = [json({ ...file, parentReference: { id: "s", path: "/drive/root:/public" } }), root,
  json({ id: "s", name: "Secret", folder: {}, parentReference: { id: "root" } }), root];
const version = { id: "2.0", size: 30, lastModifiedDateTime: "2026-10-03T11:12:00Z",
  lastModifiedBy: { user: { displayName: "PRIVATE" } }, "@microsoft.graph.downloadUrl": "PRIVATE" };
const permission = { id: "PRIVATE", roles: ["read", "PRIVATE"], shareId: "PRIVATE", grantedToV2: { user: "PRIVATE" },
  invitation: { email: "PRIVATE" }, inheritedFrom: { path: "PRIVATE" },
  link: { type: "view", scope: "anonymous", webUrl: "PRIVATE", webHtml: "PRIVATE", password: "PRIVATE" } };
const html: MockResponse = ['<html><head><title>PRIVATE</title></head><body><p>Hello &amp; <a href="PRIVATE">Sam</a></p>' +
  '<script>PRIVATE</script><style>PRIVATE</style><div hidden>PRIVATE</div><!-- PRIVATE -->' +
  '<object data="PRIVATE">PRIVATE</object><img src="PRIVATE"><template>PRIVATE</template>' +
  '<p style="display: none">PRIVATE</p><div>Next</div></body></html>', 200];

beforeEach(() => {
  for (const key of ["TOKEN_BROKER_URL", "TOKEN_BROKER_SECRET", "FEATURES"]) vi.stubEnv("M365_" + key, "");
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

it("keeps each capability separate without broad scope fallback or account overrides", async () => {
  const wire = mockHttpsSeq();
  for (const name of all) expect(registered(profile(features, []))[name]).toBeUndefined();
  expect(Object.keys(registered(profile(["Notes.Create"], all))).sort()).toEqual([create, notebooks, sections].sort());
  expect(Object.keys(registered(profile(["Notes.Read"], all))).sort()).toEqual([notebooks, sections, pages, read, search].sort());
  expect(Object.keys(registered(profile(["Notes.ReadWrite"], all)))).toEqual([append]);
  const home = { ...profile(features, all), agents: { "a": ["*"] } };
  const other = { ...profile(features, []), agents: { "b": ["*"] } };
  const tools = registered({ accounts: { home, other } });
  for (const name of all) expect(tools[name]({ agentId: "b" })).toBeNull();
  const bound = tools[append]({ agentId: "a" })!;
  const params = { page_id: "p", text: "text" };
  for (const key of ["account", "agentId", "sender", "scopes", "target", "tokenBrokerUrl"]) {
    expect(await call(bound, { ...params, [key]: "b" })).toHaveProperty("error");
  }
  home.optionalTools = [];
  expect(await call(bound, params)).toHaveProperty("error");
  expect(wire).not.toHaveBeenCalled();
});

it("rejects malformed, ambiguous, excluded and oversized inputs before auth", async () => {
  const wire = mockHttpsSeq();
  const tools = registered({ ...profile(features, all), oneDriveDeniedPaths: ["Secret"] });
  for (const [name, params] of [
    [sharing, { path: "%2553ecret%2FMemo.txt" }], [versions, { path: "/SECRET/Memo.txt" }],
    [versions, { path: "a", item_id: "a" }], [sharing, {}], [sharing, { ...target, limit: 201 }],
    [read, { page_id: ".." }], [read, { page_id: "a", max_chars: 100001 }], [pages, { limit: 0 }],
    [search, { query: "abc", scan_limit: 21 }], [search, { query: " " }],
    [create, { section_id: "s", title: "t", text: "x".repeat(16001) }], [append, { page_id: "p", text: "\0" }],
  ] as const) expect(await call(tools[name], params)).toHaveProperty("error");
  for (const oneDriveDeniedPaths of [["/"], [".."], "malformed", [false]]) {
    if (!Array.isArray(oneDriveDeniedPaths) || typeof oneDriveDeniedPaths[0] !== "string") {
      expect(() => registered({ ...profile(features, [versions]), oneDriveDeniedPaths })).toThrow(/oneDriveDeniedPaths/);
      continue;
    }
    const tool = registered({ ...profile(features, [versions]), oneDriveDeniedPaths })[versions];
    expect(await call(tool, target)).toHaveProperty("error");
  }
  expect(wire).not.toHaveBeenCalled();
});

it.each([versions, sharing])("blocks denied ancestors before and after each %s page", async name => {
  const tool = () => registered({ ...profile(features, [name]), oneDriveDeniedPaths: ["SECRET"] })[name];
  const next = drive + "/items/F%2F%3D/" + (name === versions ? "versions" : "permissions") + "?%24skiptoken=Ab%2Bcd%3D";
  for (const before of [[], [...allowed, page([name === versions ? version : permission], next)]]) {
    const wire = mockHttpsSeq(grant("Files.Read"), ...before, ...denied);
    const result = await call(tool(), target);
    expect(result).toMatchObject({ error: expect.stringMatching(/denied/) });
    expect(wire).toHaveBeenCalledTimes(1 + before.length + denied.length);
    expect(wire.mock.calls.some(([url]) => url === next)).toBe(false);
    wire.mockRestore();
  }
});

it.each([{ ...file, remoteItem: {} }, { ...file, deleted: {} }, { ...file, parentReference: {} },
  { ...file, id: "wrong" }])("rejects unverifiable OneDrive metadata %#", async item => {
  const wire = mockHttpsSeq(grant("Files.Read"), json(item), root);
  const tools = registered({ ...profile(features, [sharing]), oneDriveDeniedPaths: ["Secret"] });
  expect(await call(tools[sharing], target)).toHaveProperty("error");
  expect(wire.mock.calls.some(([url]) => String(url).includes("/permissions"))).toBe(false);
});

it("reads only version metadata by encoded verified ID with Files.Read even for writers", async () => {
  const next = drive + "/items(%27F%2F=%27)/versions?%24skiptoken=Ab%2Bcd%3D";
  const wire = mockHttpsSeq(grant("Files.Read"), ...allowed, page([], next), ...allowed,
    page([version, version]), ...allowed);
  const tools = registered({ ...profile(["Files.ReadWrite"], [versions]), oneDriveDeniedPaths: ["Secret"] });
  const result = await call(tools[versions], { path: "A #/Memo.txt", limit: 1 });
  expect(result).toMatchObject({ versions: [{ version_id: "2.0", size: 30, last_modified: version.lastModifiedDateTime }],
    count: 1, truncated: true });
  expect(JSON.parse(body(wire, 0))).toEqual({ scopes: ["Files.Read"] });
  expect(wire.mock.calls[1][0]).toContain("/drive/root:/A%20%23/Memo.txt?");
  expect(wire.mock.calls[4][0]).toBe(drive + "/items/F%2F%3D/versions");
  expect(wire.mock.calls[8][0]).toBe(next);
  expect(wire.mock.calls.slice(1).every(([, opts]) => opts.method === "GET")).toBe(true);
  expect(wire).toHaveBeenCalledTimes(12);
});

it("projects caller-visible sharing through a strict field and value allowlist", async () => {
  const wire = mockHttpsSeq(grant("Files.Read"), json({ ...file, file: null, folder: {} }),
    page([permission, { roles: ["owner"], link: { scope: "PRIVATE", type: "PRIVATE" } }]));
  const result = await call(registered(profile(features, [sharing]))[sharing], target);
  expect(result).toMatchObject({ count: 2, truncated: false, visibility: "caller_only", permissions: [
    { roles: ["read", "unknown"], inherited: true, link_scope: "anonymous", link_type: "view" },
    { roles: ["owner"], inherited: false, link_scope: "unknown", link_type: "unknown" },
  ] });
  expect(JSON.parse(body(wire, 0))).toEqual({ scopes: ["Files.Read"] });
  expect(wire.mock.calls[2][0]).toBe(drive + "/items/F%2F%3D/permissions?$select=roles,link,inheritedFrom");
});

it.each([
  [notebooks, "Notes.Create", {}, "/notebooks"],
  [sections, "Notes.Create", { notebook_id: "N/=" }, "/notebooks/N%2F%3D/sections"],
  [sections, "Notes.Read", {}, "/sections"],
  [pages, "Notes.Read", { section_id: "S/=" }, "/sections/S%2F%3D/pages"],
] as const)("discovers %s with only %s", async (name, scope, params, path) => {
  const account = { ...profile([scope], [name]), agents: { "a": ["*"] } };
  const next = notes + path + "?%24skip=20&%24select=id%2C" + (name === pages ? "title" : "displayName");
  const wire = mockHttpsSeq(grant(scope), page([], next), page([{ id: "n", displayName: "name", title: "title", links: "PRIVATE" }]));
  const tool = registered({ accounts: { Home: account } })[name]({ agentId: "a" })!;
  const result = await call(tool, params);
  expect(result).toMatchObject({ count: 1, truncated: false, account: { alias: "Home", access: scope },
    ...(name === pages ? { pages: [{ page_id: "n", title: "title" }] } : { items: [{ id: "n", name: "name" }] }) });
  expect(JSON.parse(body(wire, 0))).toEqual({ scopes: [scope] });
  expect(wire.mock.calls[0][0]).toBe(account.tokenBrokerUrl);
  expect(wire.mock.calls[1][0]).toBe(notes + path + "?$select=id," + (name === pages ? "title" : "displayName"));
  expect(wire.mock.calls[2][0]).toBe(next);
});

it("refuses mismatched grants and never retries discovery with another scope", async () => {
  const wire = mockHttpsSeq(grant("Notes.ReadWrite"));
  expect(await call(registered(profile(features, [notebooks]))[notebooks], {})).toHaveProperty("error");
  expect(JSON.parse(body(wire, 0))).toEqual({ scopes: ["Notes.Create"] });
  expect(wire).toHaveBeenCalledTimes(1);
});

it("reads bounded inert text without exposing HTML or fetching linked resources", async () => {
  const wire = mockHttpsSeq(grant("Notes.Read"), html, html);
  const tool = registered(profile(features, [read]))[read];
  expect(await call(tool, { page_id: "P/=", max_chars: 5 })).toMatchObject({
    page_id: "P/=", text: "Hello", total_chars: 16, offset: 0, truncated: true, next_offset: 5,
  });
  expect(await call(tool, { page_id: "P/=", offset: 5 })).toMatchObject({ text: " & Sam\nNext", next_offset: null });
  expect(wire.mock.calls[1][0]).toBe(notes + "/pages/P%2F%3D/content");
  expect(wire.mock.calls[1][1]).toMatchObject({ method: "GET", headers: { Accept: "text/html" } });
  expect(wire).toHaveBeenCalledTimes(3);
});

it("limits search to recent pages, skipping body fetches for title matches", async () => {
  const next = notes + "/sections(%27S%2F=%27)/pages?%24skip=20";
  const wire = mockHttpsSeq(grant("Notes.Read"), page([{ title: "Hi Sam", id: "1" }], next),
    page([{ title: "Plan", id: "P/=" }, { title: "PRIVATE", id: "3" }]), html);
  const result = await call(registered(profile(features, [search]))[search], { section_id: "S/=", query: "sam", scan_limit: 2 });
  expect(result).toMatchObject({ count: 2, scanned: 2, truncated: true, matches: [
    { page_id: "1", title: "Hi Sam", matched: "title" }, { page_id: "P/=", title: "Plan", matched: "body" },
  ] });
  expect(wire.mock.calls.slice(1).map(([url]) => url)).toEqual([
    notes + "/sections/S%2F%3D/pages?$select=id,title", next, notes + "/pages/P%2F%3D/content",
  ]);
});

it.each([["not HTML PRIVATE"], ["a".repeat(1024 * 1024 + 1)]])("fails closed on invalid or oversized content %#", async data => {
  const wire = mockHttpsSeq(grant("Notes.Read"), [data, 200]);
  const result = await call(registered(profile(features, [read]))[read], { page_id: "p" });
  expect(result).toHaveProperty("error");
  expect(JSON.stringify(result)).not.toContain("PRIVATE");
  expect(wire).toHaveBeenCalledTimes(2);
});

it.each([notes + "/sections/other/pages", GRAPH_BASE + "/users/other/onenote/pages", "https://other.invalid/v1.0/me/onenote/pages"])(
  "rejects switched continuation %s", async url => {
    const wire = mockHttpsSeq(grant("Notes.Read"), page([], url + "?%24skip=20"));
    expect(await call(registered(profile(features, [pages]))[pages], {})).toHaveProperty("error");
    expect(wire).toHaveBeenCalledTimes(2);
  });

const note = "A & B\n<img>";
const writes = [
  [create, "Notes.Create", { section_id: "S/=", title: "</title>", text: note }, "POST", "/sections/S%2F%3D/pages"],
  [append, "Notes.ReadWrite", { page_id: "P/=", text: note }, "PATCH", "/pages/P%2F%3D/content"],
] as const;
it.each(writes)("escapes plain text and verifies %s", async (name, scope, params, method, path) => {
  const success: MockResponse = name === create ? json({ id: "new", links: "PRIVATE" }, 201) : ["", 204];
  const wire = mockHttpsSeq(grant(scope), success);
  const result = await call(registered(profile(features, [name]))[name], params);
  expect(result).toMatchObject({ ok: true, page_id: name === create ? "new" : "P/=" });
  expect(JSON.parse(body(wire, 0))).toEqual({ scopes: [scope] });
  expect(wire.mock.calls[1][0]).toBe(notes + path);
  expect(wire.mock.calls[1][1]).toMatchObject({ method, headers: { "Content-Type": name === create ? "text/html" : "application/json" } });
  const content = "<p>A &amp; B<br>&lt;img&gt;</p>";
  if (name === create) expect(body(wire, 1)).toBe("<!DOCTYPE html><html><head><title>&lt;/title&gt;</title></head><body>" + content + "</body></html>");
  else expect(JSON.parse(body(wire, 1))).toEqual([{ target: "body", action: "append", content }]);
});

it.each(writes)("never replays %s or exposes error bodies", async (name, scope, params) => {
  for (const status of [200, 403, 429, 503]) {
    const wire = mockHttpsSeq(grant(scope), json({ error: { message: "PRIVATE" } }, status));
    const result = await call(registered(profile(features, [name]))[name], params);
    expect(result).toHaveProperty("error");
    expect(JSON.stringify(result)).not.toContain("PRIVATE");
    expect(wire).toHaveBeenCalledTimes(2);
    wire.mockRestore();
  }
});
