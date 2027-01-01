import { fixture, bindTestCaller } from "./account-fixture.js";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { EventEmitter } from "node:events";
import { existsSync, linkSync, mkdirSync, readFileSync, rmSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import https from "node:https";
import { issueReference } from "../src/local-file.js";
import { join, resolve } from "node:path";

interface ToolDef {
  (ctx: { workspaceDir: string; agentId?: string }): ToolDef;
  name: string;
  execute: (id: string, params: Record<string, unknown>) => Promise<unknown>;
}

const scratch = resolve("tests", "onedrive-test-state");
let tokenSequence = 0;
const host = { agentId: "test", workspaceDir: join(scratch, "workspace") };
const roots = {
  uploadRoot: join(scratch, "upload"), downloadRoot: join(scratch, "download"),
  approvalDirectory: join(scratch, "approvals"),
};

function makeApi(oneDriveDeniedPaths?: string[], localTransfers: object | null = roots) {
  const tools: Record<string, ToolDef> = {};
  return {
    pluginConfig: fixture({ features: ["Files.ReadWrite"], oneDriveDeniedPaths, localTransfers: localTransfers ?? undefined }),
    registerTool(tool: unknown) {
      tools[(tool as ToolDef).name] = bindTestCaller(tool) as ToolDef;
    },
    tools,
  };
}

function resultText(result: unknown): Record<string, unknown> {
  return JSON.parse((result as { content: Array<{ text: string }> }).content[0].text) as Record<string, unknown>;
}

function mockHttpsSeq(...responses: Array<[string | Buffer, number, Record<string, string>?]>) {
  const spy = vi.spyOn(https, "request").mockImplementation(() => { throw new Error("Unexpected Graph request"); });
  const writtenBodies: string[] = [];
  for (const [body, status, headers = {}] of responses) {
    const res = new EventEmitter() as NodeJS.EventEmitter & {
      statusCode: number;
      headers: Record<string, string>;
      resume: () => void;
    };
    res.statusCode = status;
    res.headers = headers;
    res.resume = () => {};
    (res as unknown as { destroy: () => void }).destroy = vi.fn();
    const req = new EventEmitter() as NodeJS.EventEmitter & {
      destroy: () => void;
      end: () => void;
      write: () => void;
    };
    req.destroy = vi.fn();
    req.end = vi.fn();
    req.write = vi.fn((value: string | Buffer) => {
      writtenBodies.push(value.toString());
    });
    spy.mockImplementationOnce((_url, _options, callback) => {
      callback?.(res as Parameters<NonNullable<typeof callback>>[0]);
      setTimeout(() => {
        res.emit("data", Buffer.isBuffer(body) ? body : Buffer.from(body));
        res.emit("end");
      }, 0);
      return req as unknown as ReturnType<typeof https.request>;
    });
  }
  return { spy, writtenBodies };
}

async function loadTools(denied?: string[], localTransfers: object | null = roots) {
  const { createEntry } = await import("../src/index.js");
  const api = makeApi(denied, localTransfers);
  createEntry().register(api);
  return api.tools;
}

beforeEach(() => {
  rmSync(scratch, { recursive: true, force: true });
  mkdirSync(scratch, { recursive: true });
  for (const dir of [host.workspaceDir, ...Object.values(roots)]) mkdirSync(dir, { mode: 0o700 });
  delete process.env.M365_CLIENT_ID;
  delete process.env.M365_CLIENT_SECRET;
  delete process.env.M365_REFRESH_TOKEN;
  delete process.env.M365_TENANT;
  delete process.env.M365_TOKEN_BROKER_URL;
  delete process.env.M365_TOKEN_BROKER_SECRET;
  delete process.env.M365_DIRECT_TOKEN_STATE_PATH;
  delete process.env.M365_FEATURES;
  delete process.env.M365_DIRECT_TOKEN_STATE_PATH;
  delete process.env.M365_FEATURES;
  const sequence = tokenSequence++;
  process.env.M365_CLIENT_ID = "client";
  process.env.M365_REFRESH_TOKEN = `onedrive-refresh-${sequence}`;
  process.env.M365_TENANT = "consumers";
  process.env.M365_DIRECT_TOKEN_STATE_PATH = join(
    scratch,
    `direct-token-${sequence}.json`,
  );
});

afterEach(() => {
  vi.restoreAllMocks();
  rmSync(scratch, { recursive: true, force: true });
});

const TOKEN = JSON.stringify({ access_token: "drive-token", expires_in: 3600 });
const ITEM = {
  id: "item-1",
  name: "Report.txt",
  size: 12,
  webUrl: "https://onedrive.test/report",
  file: { mimeType: "text/plain" },
  parentReference: { id: "root", path: "/drive/root:" },
};

describe("OneDrive tools", () => {
  it("lists the root and searches with Files.Read", async () => {
    const { spy, writtenBodies } = mockHttpsSeq(
      [TOKEN, 200],
      [JSON.stringify({ value: [ITEM] }), 200],
      [JSON.stringify({ value: [ITEM] }), 200],
    );
    const tools = await loadTools();

    const listed = resultText(await tools.m365_files_list.execute("id", {}));
    const searched = resultText(await tools.m365_files_search.execute("id", { query: "Report" }));

    expect(listed.count).toBe(1);
    expect(searched.count).toBe(1);
    expect(writtenBodies[0]).toContain("scope=Files.Read");
    expect(writtenBodies[0]).not.toContain("offline_access");
    expect(String((spy.mock.calls[0][1] as { method?: string }).method)).toBe("POST");
    expect(String(spy.mock.calls[2][0])).toContain("search(q='Report')");
  });

  it("gets metadata using safe path encoding", async () => {
    const { spy } = mockHttpsSeq([TOKEN, 200], [JSON.stringify(ITEM), 200]);
    const tools = await loadTools();
    const metadata = resultText(await tools.m365_files_metadata.execute("id", {
      path: "Work Plans/Report #1.txt",
    }));

    expect(metadata.id).toBe("item-1");
    expect(String(spy.mock.calls[1][0])).toContain("Work%20Plans/Report%20%231.txt");
  });

  it("requires separate local permission even with cloud features and legacy roots", async () => {
    const tools = await loadTools(undefined, null);
    const { spy } = mockHttpsSeq();
    expect(resultText(await tools.m365_files_download(host).execute("id", {
      item_id: ITEM.id, output_path: "saved.txt",
    })).error).toContain("disabled");
    expect(resultText(await tools.m365_files_upload(host).execute("id", {
      file_ref: "0".repeat(64),
    })).error).toContain("disabled");
    expect(spy).not.toHaveBeenCalled();
  });

  it("downloads private workspace files with relative or guard-expanded destinations", async () => {
    const downloadRoot = "scratch/onedrive";
    const dir = join(host.workspaceDir, downloadRoot);
    mkdirSync(dir, { recursive: true, mode: 0o700 });
    const download = (await loadTools(undefined, { downloadRoot })).m365_files_download(host);
    const data = Buffer.from([0, 255, 1]);
    const item = json({ ...ITEM, size: data.length, file: { mimeType: "application/octet-stream" } });
    mockHttpsSeq([TOKEN, 200], item, [data, 200], item, [data, 200]);
    for (const output_path of ["sample.bin", join(dir, "photo.png")]) {
      const params = { item_id: ITEM.id, output_path };
      expect(resultText(await download.execute("id", params)).ok).toBe(true);
      const file = resolve(dir, output_path);
      expect(readFileSync(file)).toEqual(data);
      if (process.platform !== "win32") expect(statSync(file).mode & 0o777).toBe(0o600);
      expect(resultText(await download.execute("id", params)).error).toContain("already exists");
    }
  });

  it("confines workspace downloads and keeps the 100 MiB limit", async () => {
    const dir = join(host.workspaceDir, "downloads");
    mkdirSync(dir, { mode: 0o700 });
    symlinkSync(roots.downloadRoot, join(dir, "link"));
    const { spy } = mockHttpsSeq([TOKEN, 200], json({ ...ITEM, size: 100 * 1024 * 1024 + 1 }));
    const run = async (downloadRoot: string, output_path: string) => {
      const tool = (await loadTools(undefined, { downloadRoot })).m365_files_download(host);
      return resultText(await tool.execute("id", { item_id: ITEM.id, output_path })).error;
    };
    for (const root of ["../download", "downloads/link", dir]) expect(await run(root, "file")).toBeTruthy();
    for (const path of ["../file", "link/file", dir + "-other/file", dir + "/../file", join(host.workspaceDir, "file")]) {
      expect(await run("downloads", path)).toBeTruthy();
    }
    expect(spy).not.toHaveBeenCalled();
    expect(await run("downloads", "large")).toContain("104857600");
    expect(spy).toHaveBeenCalledTimes(2);
    expect(existsSync(join(dir, "large"))).toBe(false);
  });

  it("never overwrites even with an explicit flag", async () => {
    const output = join(roots.downloadRoot, "download.txt");
    writeFileSync(output, "existing");
    const tools = await loadTools();
    const { spy } = mockHttpsSeq();
    for (const overwrite of [false, true]) {
      const refused = resultText(await tools.m365_files_download(host).execute("id", {
        item_id: ITEM.id, output_path: "download.txt", overwrite,
      }));
      expect(refused.error).toContain("Unsupported tool argument");
    }
    expect(readFileSync(output, "utf8")).toBe("existing");
    expect(spy).not.toHaveBeenCalled();
  });

  it("refuses absolute paths, escapes, missing parents, symlinks and hardlinks before Graph", async () => {
    const outside = join(scratch, "gateway-config.json");
    writeFileSync(outside, "original");
    symlinkSync(scratch, join(roots.downloadRoot, "linked-dir"));
    symlinkSync(outside, join(roots.downloadRoot, "linked-file"));
    linkSync(outside, join(roots.downloadRoot, "hardlinked-file"));
    const tools = await loadTools();
    const { spy } = mockHttpsSeq();
    for (const output_path of [
      outside, join(roots.downloadRoot, "new.txt"), "../new.txt", ".hidden", "linked-dir/outside.txt",
      "linked-file", "hardlinked-file", "missing/new.txt", "C:/config", "a\\b", "file:stream",
    ]) {
      expect(resultText(await tools.m365_files_download(host).execute("id", { item_id: ITEM.id, output_path })).error).toBeTruthy();
    }
    expect(resultText(await tools.m365_files_download.execute("id", { item_id: ITEM.id, output_path: "new.txt" })).error)
      .toContain("agent workspace");
    expect(spy).not.toHaveBeenCalled();
    expect(readFileSync(outside, "utf8")).toBe("original");
    expect(existsSync(join(roots.downloadRoot, "missing"))).toBe(false);
  });

  it("binds a single-use upload to the approved target and preserves remote conflict checks", async () => {
    writeFileSync(join(roots.uploadRoot, "upload.txt"), "upload body");
    const file_ref = await issueReference({
      agent: host.agentId, account: "accounts.primary", action: "upload", file: "upload.txt",
      root: roots.uploadRoot, approvalDirectory: roots.approvalDirectory,
      destination: { parent_id: "", parent_path: "Documents", name: "upload.txt", overwrite: false },
    });
    const { spy, writtenBodies } = mockHttpsSeq([TOKEN, 200], ["{}", 404], [JSON.stringify(ITEM), 201]);
    const upload = (await loadTools()).m365_files_upload(host);
    const params = { file_ref, parent_path: "Documents" };
    for (const change of [{ overwrite: true }, { name: "other" }, { parent_path: "Elsewhere" }]) {
      expect(resultText(await upload.execute("id", { ...params, ...change })).error).toContain("reference");
    }
    expect(spy).not.toHaveBeenCalled();
    expect(resultText(await upload.execute("id", params)).ok).toBe(true);
    expect(writtenBodies.at(-1)).toBe("upload body");
    expect(new URL(String(spy.mock.calls[2][0])).searchParams.get("@microsoft.graph.conflictBehavior")).toBe("fail");
    expect(resultText(await upload.execute("id", params)).error).toContain("reference");
    expect(spy).toHaveBeenCalledTimes(3);
  });

  it.each([
    [409, "nameAlreadyExists", "409"],
    [400, "notSupported", "400"],
    [200, "unexpected update", "did not confirm file creation"],
  ] as const)("fails closed after a missing-item check and HTTP %i on the conditional PUT", async (status, code, error) => {
    const name = "late #1.txt";
    writeFileSync(join(roots.uploadRoot, name), "synthetic");
    const file_ref = await issueReference({
      agent: host.agentId, account: "accounts.primary", action: "upload", file: name,
      root: roots.uploadRoot, approvalDirectory: roots.approvalDirectory,
      destination: { parent_id: "folder", parent_path: "", name, overwrite: false },
    });
    const response = status === 200 ? ITEM : { error: { code } };
    const { spy } = mockHttpsSeq([TOKEN, 200], ["{}", 404], [JSON.stringify(response), status]);
    const upload = (await loadTools()).m365_files_upload(host);
    const result = resultText(await upload.execute("id", { file_ref, parent_id: "folder" }));
    expect(result.error).toContain(error);
    expect(spy).toHaveBeenCalledTimes(3);
    const [, check, put] = spy.mock.calls;
    expect(check[1]).toMatchObject({ method: "GET" });
    expect(put[1]).toMatchObject({ method: "PUT" });
    expect(String(put[0])).toBe("https://graph.microsoft.com/v1.0/me/drive/items/folder:/late%20%231.txt:/content?@microsoft.graph.conflictBehavior=fail");
  });

  it("requests replacement only with explicit matching host approval", async () => {
    const name = "replacement.txt";
    writeFileSync(join(roots.uploadRoot, name), "synthetic");
    const file_ref = await issueReference({
      agent: host.agentId, account: "accounts.primary", action: "upload", file: name,
      root: roots.uploadRoot, approvalDirectory: roots.approvalDirectory,
      destination: { parent_id: "", parent_path: "", name, overwrite: true },
    });
    const { spy } = mockHttpsSeq([TOKEN, 200], [JSON.stringify(ITEM), 200]);
    const upload = (await loadTools()).m365_files_upload(host);
    expect(resultText(await upload.execute("id", { file_ref, overwrite: true })).ok).toBe(true);
    expect(spy).toHaveBeenCalledTimes(2);
    expect(new URL(String(spy.mock.calls[1][0])).searchParams.get("@microsoft.graph.conflictBehavior")).toBe("replace");
  });

  it("never accepts raw workspace, media, credential or legacy paths as references", async () => {
    const { spy } = mockHttpsSeq();
    const upload = (await loadTools()).m365_files_upload(host);
    for (const file_ref of ["../outside.txt", "link.txt", ".hidden", join(scratch, ".openclaw", "media", "file"),
      join(scratch, ".openclaw", ".env"), join(roots.uploadRoot, "file.txt")]) {
      expect(resultText(await upload.execute("id", { file_ref })).error).toContain("reference");
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it("creates, moves, renames, and deletes items", async () => {
    const folder = { id: "folder-1", name: "Archive", folder: { childCount: 0 } };
    const moved = { ...ITEM, name: "Renamed.txt", parentReference: { id: "folder-1" } };
    const { spy } = mockHttpsSeq(
      [TOKEN, 200],
      [JSON.stringify(folder), 201],
      [JSON.stringify(ITEM), 200],
      [JSON.stringify(moved), 200],
      ["", 204],
    );
    const tools = await loadTools();

    const created = resultText(await tools.m365_files_create_folder.execute("id", { name: "Archive" }));
    const movedResult = resultText(await tools.m365_files_move.execute("id", {
      item_id: "item-1",
      new_name: "Renamed.txt",
      parent_id: "folder-1",
    }));
    const deleted = resultText(await tools.m365_files_delete.execute("id", { item_id: "item-1" }));

    expect(created.ok).toBe(true);
    expect(movedResult.ok).toBe(true);
    expect(deleted.ok).toBe(true);
    expect(String(spy.mock.calls[4][0])).toContain("/me/drive/items/item-1");
  });

  it("rejects ambiguous and traversal-style addresses", async () => {
    const tools = await loadTools();
    const ambiguous = resultText(await tools.m365_files_list.execute("id", {
      item_id: "item-1",
      path: "Documents",
    }));
    const unsafe = resultText(await tools.m365_files_metadata.execute("id", {
      path: "../Secrets",
    }));

    expect(ambiguous.error).toContain("either item_id or path");
    expect(unsafe.error).toContain("safe");
  });
});

const ROOT = { id: "root", name: "", root: {}, folder: {} };
const SECRET = { id: "secret", name: "Secrets", folder: {}, parentReference: { id: "root" } };
const HIDDEN = { ...ITEM, parentReference: { id: "secret", path: "/drive/root:/Public" } };
const json = (value: unknown): [string, number] => [JSON.stringify(value), 200];
const allowed = () => [json(ITEM), json(ROOT), json(ROOT)];
const hidden = () => [json(HIDDEN), json(ROOT), json(SECRET), json(ROOT)];

describe("OneDrive exclusion policy", () => {
  it.each(["m365_files_metadata", "m365_files_read", "m365_files_download", "m365_files_list"])("blocks denied descendants via IDs in %s", async name => {
    const { spy } = mockHttpsSeq([TOKEN, 200], ...hidden());
    const tools = await loadTools(["Secrets"]);
    const result = resultText(await tools[name](host).execute("id", { item_id: "item-1", ...(name === "m365_files_download" && { output_path: "secret.txt" }) }));
    expect(result.error).toContain("denied");
    expect(spy.mock.calls.some(c => String(c[0]).endsWith("/content"))).toBe(false);
    expect(existsSync(join(roots.downloadRoot, "secret.txt"))).toBe(false);
  });

  it.each(["/SECRETS/Report.txt", "Secrets\\Report.txt", "%53ecrets/Report.txt", "%2553ecrets/Report.txt", "Secrets/%2e%2e/Public", "Secrets%2fReport.txt"])("blocks normalized or encoded path %s", async path => {
    const { spy } = mockHttpsSeq();
    const tools = await loadTools(["Secrets"]);
    for (const name of ["m365_files_read", "m365_files_metadata", "m365_files_list", "m365_files_download"]) {
      const result = resultText(await tools[name](host).execute("id", { path,
        ...(name === "m365_files_download" && { output_path: "blocked.txt" }) }));
      expect(result.error).toBeTruthy();
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it.each([
    { ...ITEM, remoteItem: { id: "elsewhere" } },
    { ...ITEM, parentReference: {} },
    { ...ITEM, deleted: {} },
    { ...ITEM, name: ".." },
    { ...ITEM, name: "Secrets%2fReport.txt" },
  ])("fails closed for unverifiable metadata %#", async item => {
    mockHttpsSeq([TOKEN, 200], json(item), json(ROOT));
    const tools = await loadTools(["Secrets"]);
    expect(resultText(await tools.m365_files_metadata.execute("id", { item_id: "item-1" })).error).toBeTruthy();
  });

  it("detects ancestry cycles", async () => {
    mockHttpsSeq([TOKEN, 200], json({ ...ITEM, parentReference: { id: ITEM.id } }), json(ROOT), json(ITEM));
    const tools = await loadTools(["Secrets"]);
    expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).error).toContain("ancestry");
  });

  it("filters search results using fresh ancestry, never search paths", async () => {
    mockHttpsSeq([TOKEN, 200], json({ value: [HIDDEN, ITEM, { id: "remote", remoteItem: {} }] }), ...hidden(), ...allowed());
    const tools = await loadTools(["Secrets"]);
    const result = resultText(await tools.m365_files_search.execute("id", { query: "Report" }));
    expect(result.count).toBe(1);
    expect(result.items).toEqual([expect.objectContaining({ id: ITEM.id })]);
  });

  it("filters children and allows similarly prefixed siblings", async () => {
    const sibling = { ...ITEM, name: "Secrets-public.txt" };
    mockHttpsSeq([TOKEN, 200], json(ROOT), json(ROOT), json({ value: [HIDDEN, sibling] }), ...hidden(), json(sibling), json(ROOT), json(ROOT));
    const tools = await loadTools(["Secrets"]);
    const result = resultText(await tools.m365_files_list.execute("id", {}));
    expect(result.count).toBe(1);
    expect(result.items).toEqual([expect.objectContaining({ name: sibling.name })]);
  });

  it.each(["m365_files_upload", "m365_files_create_folder", "m365_files_move", "m365_files_delete"])("blocks alternate write route %s before access", async name => {
    const spy = vi.spyOn(https, "request").mockImplementation(() => { throw new Error("Unexpected Graph request"); });
    const tools = await loadTools(["Secrets"]);
    const args = name.endsWith("upload") ? { file_ref: "0".repeat(64) } : name.endsWith("create_folder") ? { name: "x" } : { item_id: ITEM.id };
    expect(resultText(await tools[name].execute("id", args)).error).toContain("writes are disabled");
    expect(spy).not.toHaveBeenCalled();
  });

  it("rechecks policy after downloading and refuses a file moved into exclusions", async () => {
    mockHttpsSeq([TOKEN, 200], ...allowed(), ["hello", 200], ...hidden());
    const tools = await loadTools(["Secrets"]);
    expect(resultText(await tools.m365_files_download(host).execute("id", { item_id: ITEM.id, output_path: "moved.txt" })).error).toContain("denied");
    expect(existsSync(join(roots.downloadRoot, "moved.txt"))).toBe(false);
  });

  it("supports a root deny and fails closed on malformed policy", async () => {
    mockHttpsSeq([TOKEN, 200], ...allowed());
    const tools = await loadTools(["/"]);
    expect(resultText(await tools.m365_files_metadata.execute("id", { item_id: ITEM.id })).error).toContain("denied");
    const invalid = await loadTools(["../bad"]);
    expect(resultText(await invalid.m365_files_search.execute("id", { query: "x" })).error).toContain("safe");
  });
});

describe("OneDrive bounded reads and pagination", () => {
  it("reads a bounded text window by path using the resolved ID content route", async () => {
    const { spy } = mockHttpsSeq([TOKEN, 200], json(ITEM), ["hello world", 200]);
    const tools = await loadTools();
    const result = resultText(await tools.m365_files_read.execute("id", { path: "Report.txt", offset: 1, max_chars: 4 }));
    expect(result).toMatchObject({ content: "ello", next_offset: 5, total_chars: 11 });
    expect(String(spy.mock.calls[2][0])).toBe("https://graph.microsoft.com/v1.0/me/drive/items/item-1/content");
  });

  it("publishes nothing when the response is shorter than the verified size", async () => {
    mockHttpsSeq([TOKEN, 200], json(ITEM), ["short", 200]);
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_download(host).execute("id", { path: "Report.txt", output_path: "path.txt" })).error).toContain("size changed");
    expect(existsSync(join(roots.downloadRoot, "path.txt"))).toBe(false);
  });

  it("downloads a path through a correctly formed ID content URL", async () => {
    const { spy } = mockHttpsSeq([TOKEN, 200], json({ ...ITEM, size: 5 }), ["hello", 200]);
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_download(host).execute("id", { path: "Report.txt", output_path: "path.txt" })).ok).toBe(true);
    expect(readFileSync(join(roots.downloadRoot, "path.txt"), "utf8")).toBe("hello");
    expect(String(spy.mock.calls[2][0])).toMatch(/items\/item-1\/content$/);
  });

  it.each([{ ...ITEM, name: "report.pdf" }, { ...ITEM, size: 1024 * 1024 + 1 }, { ...ITEM, file: undefined, folder: {} }])("rejects unsupported or oversized content before download %#", async item => {
    const { spy } = mockHttpsSeq([TOKEN, 200], json(item));
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).error).toBeTruthy();
    expect(spy.mock.calls).toHaveLength(2);
  });

  it.each([Buffer.from([0xff]), Buffer.from("binary\0data"), Buffer.alloc(1024 * 1024 + 1, 65)])("rejects malformed, binary or over-limit bodies %#", async body => {
    mockHttpsSeq([TOKEN, 200], json(ITEM), [body, 200]);
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).error).toBeTruthy();
  });

  it.each(["m365_files_list", "m365_files_search"])("continues %s with a bound cursor", async name => {
    const route = name === "m365_files_list" ? "/me/drive/root/children" : "/me/drive/root/search(q='Report')";
    const next = `https://graph.microsoft.com/v1.0${route}?$skiptoken=abc`;
    const { spy } = mockHttpsSeq([TOKEN, 200], json({ value: [], "@odata.nextLink": next }), json({ value: [ITEM] }));
    const tools = await loadTools();
    const params = name === "m365_files_search" ? { query: "Report" } : {};
    const first = resultText(await tools[name].execute("id", params));
    expect(first.count).toBe(0);
    expect(first.next_cursor).toBeTypeOf("string");
    const second = resultText(await tools[name].execute("id", { ...params, cursor: first.next_cursor }));
    expect(second).toMatchObject({ count: 1, next_cursor: null });
    expect(String(spy.mock.calls[2][0])).toBe(next);
    for (const args of [{ cursor: first.next_cursor + "x" }, { cursor: first.next_cursor, limit: 1 }]) {
      expect(resultText(await tools[name].execute("id", { ...params, ...args })).error).toContain("cursor");
    }
    expect(spy.mock.calls).toHaveLength(3);
  });

  it.each(["https://evil.test/v1.0/me/drive/root/children", "https://graph.microsoft.com/v1.0/me/messages", "https://graph.microsoft.com/v1.0/me/drive/root/children#fragment"])("rejects unsafe Graph continuation %s", async next => {
    mockHttpsSeq([TOKEN, 200], json({ value: [], "@odata.nextLink": next }));
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_list.execute("id", {})).error).toContain("Unsafe");
  });

  it("strips authorization on content CDN redirects", async () => {
    const { spy } = mockHttpsSeq([TOKEN, 200], json(ITEM), ["", 302, { location: "https://cdn.example.test/file" }], ["hello", 200]);
    const tools = await loadTools();
    expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).content).toBe("hello");
    expect((spy.mock.calls[3][1] as { headers: Record<string, string> }).headers.Authorization).toBeUndefined();
  });
});

it("reads an allowed file with exclusions and verifies ancestry before and after content", async () => {
  mockHttpsSeq([TOKEN, 200], ...allowed(), ["hello", 200], ...allowed());
  const tools = await loadTools(["Secrets"]);
  expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).content).toBe("hello");
});

it("rechecks exclusions on subsequent search pages", async () => {
  const next = "https://graph.microsoft.com/v1.0/me/drive/root/search(q='Report')?$skiptoken=next";
  mockHttpsSeq([TOKEN, 200], json({ value: [], "@odata.nextLink": next }), json({ value: [HIDDEN] }), ...hidden());
  const tools = await loadTools(["Secrets"]);
  const first = resultText(await tools.m365_files_search.execute("id", { query: "Report" }));
  const second = resultText(await tools.m365_files_search.execute("id", { query: "Report", cursor: first.next_cursor }));
  expect(second).toMatchObject({ count: 0, items: [], truncated: false, next_cursor: null });
});

it("rejects cursor reuse for a different query, tool or policy", async () => {
  const next = "https://graph.microsoft.com/v1.0/me/drive/root/search(q='Report')?$skiptoken=next";
  const { spy } = mockHttpsSeq([TOKEN, 200], json({ value: [], "@odata.nextLink": next }));
  const tools = await loadTools();
  const first = resultText(await tools.m365_files_search.execute("id", { query: "Report" }));
  expect(resultText(await tools.m365_files_search.execute("id", { query: "Other", cursor: first.next_cursor })).error).toContain("cursor");
  expect(resultText(await tools.m365_files_list.execute("id", { cursor: first.next_cursor })).error).toContain("cursor");
  const protectedTools = await loadTools(["Secrets"]);
  expect(resultText(await protectedTools.m365_files_search.execute("id", { query: "Report", cursor: first.next_cursor })).error).toContain("cursor");
  expect(spy.mock.calls).toHaveLength(2);
});

it("rejects insecure content redirects and does not follow JSON redirects", async () => {
  const { spy } = mockHttpsSeq([TOKEN, 200], json(ITEM), ["", 302, { location: "http://cdn.example.test/file" }], ["", 302, { location: "https://graph.microsoft.com/v1.0/me/messages" }]);
  const tools = await loadTools();
  expect(resultText(await tools.m365_files_read.execute("id", { item_id: ITEM.id })).error).toContain("Unsafe");
  expect(resultText(await tools.m365_files_metadata.execute("id", { item_id: ITEM.id })).error).toContain("302");
  expect(spy.mock.calls).toHaveLength(4);
});
