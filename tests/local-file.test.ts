import {
  appendFileSync, chmodSync, existsSync, linkSync, mkdirSync, mkdtempSync, readFileSync,
  readdirSync, renameSync, rmSync, statSync, symlinkSync, truncateSync, writeFileSync,
} from "node:fs";
import { open } from "node:fs/promises";
import { join, resolve } from "node:path";
import { saveDraft, sendMessage } from "../src/handlers.js";
import { resolveConfig } from "../src/index.js";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  checkIsolation, issueReference, MAIL_FILE_LIMIT, MAIL_REQUEST_LIMIT, MAIL_TOTAL_LIMIT,
  ONEDRIVE_SIMPLE_UPLOAD_LIMIT, prepareLocalDownload, readApprovedFiles, readMailSignature, type TransferContext,
} from "../src/local-file.js";

vi.mock("node:fs/promises", async importOriginal => {
  const actual = await importOriginal<typeof import("node:fs/promises")>();
  return { ...actual, open: vi.fn(actual.open) };
});
const actualOpen = (await vi.importActual<typeof import("node:fs/promises")>("node:fs/promises")).open;
let scratch: string;
let workspace: string;
let outside: string;
let sendRoot: string;
let downloadRoot: string;
let approvalDirectory: string;
let context: TransferContext;
const destination = () => ({ to: ["reader@example.invalid"], cc: [] });
const read = (refs: string[], envelope = 1) => readApprovedFiles(context, "send", refs, destination, () => envelope);

beforeEach(() => {
  scratch = mkdtempSync(resolve("tests", "local-file-"));
  workspace = join(scratch, "Workspace");
  outside = join(scratch, "Outside");
  sendRoot = join(scratch, "Send");
  downloadRoot = join(scratch, "Downloads");
  approvalDirectory = join(scratch, "Approvals");
  const roots = { sendRoot, downloadRoot, approvalDirectory };
  context = { agent: "test", account: "default", workspace, roots, accounts: [{ localTransfers: roots }] };
  for (const dir of [workspace, outside, ...Object.values(roots)]) mkdirSync(dir, { mode: 0o700 });
  writeFileSync(join(outside, "gateway.json"), "synthetic");
});

afterEach(() => {
  vi.mocked(open).mockReset();
  vi.useRealTimers();
  vi.unstubAllEnvs();
  rmSync(scratch, { recursive: true, force: true });
});

function issue(file: string, data: string | Buffer = "approved") {
  writeFileSync(join(sendRoot, file), data);
  return issueReference({ agent: "test", account: "default", root: sendRoot, approvalDirectory,
    action: "send", destination: destination(), file });
}

describe("mail signature files", () => {
  const error = "Cannot read the configured mail signature";

  it("reads only a bounded, nonempty regular UTF-8 file with a canonical absolute path", async () => {
    const file = join(outside, "signature.txt");
    const alias = join(scratch, "alias");
    symlinkSync(outside, alias, "dir");
    writeFileSync(file, "Sam ✓", { mode: 0o600 });
    await expect(readMailSignature(file, context)).resolves.toBe("Sam ✓");
    for (const path of ["signature.txt", outside, join(outside, "missing"), join(alias, "signature.txt"),
      outside + "/../Outside/signature.txt"]) {
      await expect(readMailSignature(path, context)).rejects.toThrow(error);
    }
    const linked = join(outside, "link.txt");
    symlinkSync(file, linked);
    await expect(readMailSignature(linked, context)).rejects.toThrow(error);
    linkSync(file, join(outside, "copy.txt"));
    await expect(readMailSignature(file, context)).rejects.toThrow(error);
    rmSync(join(outside, "copy.txt"));
    for (const data of ["   ", "Sam\0", Buffer.from([0xff]), Buffer.alloc(65537, 65)]) {
      writeFileSync(file, data);
      await expect(readMailSignature(file, context)).rejects.toThrow(error);
    }
  });

  it.skipIf(process.platform === "win32")("requires owner-only files and directories", async () => {
    const file = join(outside, "signature.txt");
    writeFileSync(file, "Private");
    chmodSync(file, 0o644);
    await expect(readMailSignature(file, context)).rejects.toThrow(error);
    chmodSync(file, 0o600);
    chmodSync(outside, 0o755);
    await expect(readMailSignature(file, context)).rejects.toThrow(error);
  });

  it("excludes all accounts' transfer, report, workspace, credential and attachment paths including aliases", async () => {
    const file = join(outside, "signature.txt");
    writeFileSync(file, "Private", { mode: 0o600 });
    const alias = join(scratch, "alias");
    symlinkSync(outside, alias, "dir");
    for (const sibling of [
      { localTransfers: { downloadRoot: outside } }, { localTransfers: { approvalDirectory: outside } },
      { reportDirectories: [outside] }, { attachmentSaveDirectory: alias }, { directTokenStatePath: file },
    ]) {
      await expect(readMailSignature(file, { ...context, accounts: [...context.accounts, sibling] })).rejects.toThrow(error);
    }
    await expect(readMailSignature(file, { ...context, workspace: alias })).rejects.toThrow(error);
    vi.stubEnv("OPENCLAW_CONFIG_PATH", file);
    await expect(readMailSignature(file, context)).rejects.toThrow(error);
  });

  it("blocks workspace-relative downloads into a sibling account's signature directory", async () => {
    const root = join(workspace, "Downloads");
    mkdirSync(root, { mode: 0o700 });
    const roots = { downloadRoot: "Downloads" };
    const accounts = [{ localTransfers: roots }, { signatureFile: join(root, "signature.txt") }];
    await expect(prepareLocalDownload("signature.txt", { ...context, roots, accounts })).rejects.toThrow();
  });
});

describe("transfer isolation", () => {
  it("rejects shared, nested, hidden, aliased, state, workspace and token roots", async () => {
    const nested = join(sendRoot, "nested");
    const hidden = join(scratch, ".openclaw", "media");
    const alias = join(scratch, "alias");
    mkdirSync(nested, { mode: 0o700 });
    mkdirSync(hidden, { recursive: true, mode: 0o700 });
    symlinkSync(sendRoot, alias, "dir");
    for (const draftRoot of [nested, hidden, sendRoot, alias, workspace, "relative", join(scratch, "missing")]) {
      await expect(checkIsolation([...context.accounts, { localTransfers: { draftRoot } }], workspace)).rejects.toThrow();
    }
    for (const account of [{ attachmentSaveDirectory: nested }, { directTokenStatePath: join(sendRoot, "tokens.json") }]) {
      await expect(checkIsolation([...context.accounts, account])).rejects.toThrow("protected");
    }
    vi.stubEnv("HOME", scratch);
    vi.stubEnv("OPENCLAW_CONFIG_PATH", join(sendRoot, "gateway.json"));
    await expect(checkIsolation(context.accounts)).rejects.toThrow("protected");
    vi.stubEnv("OPENCLAW_CONFIG_PATH", "");
    vi.stubEnv("OPENCLAW_STATE_DIR", outside);
    await expect(checkIsolation([{ localTransfers: { sendRoot: outside } }])).rejects.toThrow("protected");
  });

  it.skipIf(process.platform === "win32")("requires private directories and private approvals", async () => {
    const ref = await issue("test");
    chmodSync(join(approvalDirectory, ref), 0o644);
    await expect(read([ref])).rejects.toThrow("reference");
    chmodSync(downloadRoot, 0o755);
    await expect(prepareLocalDownload("test", context)).rejects.toThrow("private");
  });

  it("does not trust cross-account, agent, action, stale or substituted approvals", async () => {
    const ref = await issue("memo");
    for (const change of [{ account: "accounts.other" }, { agent: "other" }]) {
      await expect(readApprovedFiles({ ...context, ...change }, "send", [ref], destination, () => 1)).rejects.toThrow("reference");
    }
    const draftRoot = outside;
    const roots = { ...context.roots, draftRoot };
    await expect(readApprovedFiles({ ...context, roots, accounts: [{ localTransfers: roots }] },
      "draft", [ref], destination, () => 1)).rejects.toThrow("reference");
    writeFileSync(join(sendRoot, "memo"), "modified");
    await expect(read([ref])).rejects.toThrow("reference");
    writeFileSync(join(sendRoot, "memo"), "approved");
    vi.useFakeTimers();
    vi.advanceTimersByTime(300001);
    await expect(read([ref])).rejects.toThrow("reference");
  });

  it("allows only one concurrent consumer", async () => {
    const ref = await issue("memo");
    const results = await Promise.allSettled(Array.from({ length: 12 }, () => read([ref])));
    expect(results.filter(r => r.status === "fulfilled")).toHaveLength(1);
    expect(readdirSync(approvalDirectory)).toEqual([]);
  });

  it("rejects hard links, source symlinks and ancestor replacement immediately before open", async () => {
    const dir = join(sendRoot, "reports");
    mkdirSync(dir, { mode: 0o700 });
    const ref = await issue("reports/gateway.json", "synthetic");
    const path = join(dir, "gateway.json");
    linkSync(path, join(outside, "hardlink"));
    await expect(read([ref])).rejects.toThrow("allowed directory");
    rmSync(join(outside, "hardlink"));
    renameSync(path, join(dir, "real"));
    symlinkSync(join(outside, "gateway.json"), path);
    await expect(read([ref])).rejects.toThrow("allowed directory");
    rmSync(path);
    renameSync(join(dir, "real"), path);
    vi.mocked(open).mockImplementation(async (...args) => {
      if (args[0] === path) {
        renameSync(dir, join(sendRoot, "original"));
        symlinkSync(outside, dir, "dir");
      }
      return actualOpen(...args);
    });
    await expect(read([ref])).rejects.toThrow("allowed directory");
  });
});

describe("bounded descriptor reads", () => {
  it("accepts ten distinct approved files but refuses an eleventh", async () => {
    const refs = await Promise.all(Array.from({ length: 11 }, (_, i) => issue("item-" + i)));
    await expect(read(refs)).rejects.toThrow("reference");
    expect((await read(refs.slice(0, 10))).length).toBe(10);
  });

  it("rejects different approvals for the same file before reading content", async () => {
    const a = await issue("memo");
    const b = await issue("memo");
    await expect(read([a, b])).rejects.toThrow("Duplicate attachment");
    expect(readdirSync(approvalDirectory)).toHaveLength(2);
  });

  it("budgets report paths and references together without consuming approvals on preflight failure", async () => {
    const reportDirectories = [outside];
    context.reportDirectories = reportDirectories;
    context.accounts.push({ reportDirectories });
    const report = join(outside, "weekly.pdf");
    const ref = await issue("approved", Buffer.alloc(MAIL_TOTAL_LIMIT - MAIL_FILE_LIMIT + 1));
    writeFileSync(report, Buffer.alloc(MAIL_FILE_LIMIT + 1));
    await expect(read([report])).rejects.toThrow("limit");
    truncateSync(report, MAIL_FILE_LIMIT);
    await expect(read([report, ref])).rejects.toThrow("Total");
    await expect(read([report], MAIL_REQUEST_LIMIT)).rejects.toThrow("Encoded");
    expect(readdirSync(approvalDirectory)).toEqual([ref]);
    writeFileSync(report, "published");
    const files = await read([report, ref]);
    expect(files.map(file => file.name)).toEqual(["weekly.pdf", "approved"]);
    expect(files[0].data.toString()).toBe("published");
    expect(readdirSync(approvalDirectory)).toEqual([]);
    await expect(read([report, ref])).rejects.toThrow("reference");
    expect((await read([report]))[0].data.toString()).toBe("published");
  });

  it("never treats a report path as an approved upload even with an upload grant", async () => {
    const uploadRoot = join(scratch, "uploads");
    mkdirSync(uploadRoot, { mode: 0o700 });
    const roots = { uploadRoot, approvalDirectory };
    const reportDirectories = [outside];
    const scope = { ...context, roots, reportDirectories, accounts: [{ localTransfers: roots, reportDirectories }] };
    const path = join(outside, "weekly.pdf");
    writeFileSync(path, "report");
    await expect(readApprovedFiles(scope, "upload", [path], destination)).rejects.toThrow("reference");
  });

  it("refuses a report changed during mail preflight or accessed via a linked parent", async () => {
    context.reportDirectories = [outside];
    context.accounts.push({ reportDirectories: [outside] });
    const path = join(outside, "weekly.pdf");
    writeFileSync(path, "published");
    await expect(readApprovedFiles(context, "send", [path], destination, () => {
      appendFileSync(path, "replacement");
      return 1;
    })).rejects.toThrow("changed");
    symlinkSync(sendRoot, join(outside, "other"), "dir");
    writeFileSync(join(sendRoot, "weekly.pdf"), "private");
    await expect(read([join(outside, "other/weekly.pdf")])).rejects.toThrow();
  });

  it("shares the account and gateway caps across send and draft, releasing slots on failure", async () => {
    const roots = { ...context.roots, draftRoot: outside };
    const config = (account: string) => ({
      ...resolveConfig({ refreshToken: "synthetic" }),
      transferContext: { ...context, account, roots, accounts: [{ localTransfers: roots }] },
    });
    const params = { attachment: ["0".repeat(64)], to: "test@example.invalid", subject: "test", body: "test" };
    // All four calls enter filesystem preflight before the first await.
    const held = Promise.allSettled(["a", "b", "c", "d"].map(id => saveDraft(config(id), params)));
    await expect(sendMessage(config("e"), params)).rejects.toThrow("busy");
    expect((await held).every(r => r.status === "rejected")).toBe(true);
    const first = saveDraft(config("a"), params);
    await expect(sendMessage(config("a"), params)).rejects.toThrow("busy");
    await expect(first).rejects.toThrow("reference");
    await expect(sendMessage(config("a"), params)).rejects.toThrow("reference");
  });

  it("checks aggregate and encoded budgets before reading any source, including base64 padding", async () => {
    const a = await issue("a", Buffer.alloc(MAIL_FILE_LIMIT));
    const b = await issue("b", Buffer.alloc(MAIL_TOTAL_LIMIT - MAIL_FILE_LIMIT));
    const c = await issue("c", "x");
    const reads = vi.fn();
    vi.mocked(open).mockImplementation(async (...args) => {
      const file = await actualOpen(...args);
      if (String(args[0]).startsWith(sendRoot)) {
        const original = file.read.bind(file);
        file.read = ((...params: Parameters<typeof file.read>) => {
          reads();
          return original(...params);
        }) as typeof file.read;
      }
      return file;
    });
    await expect(read([a, b, c])).rejects.toThrow("Total");
    await expect(read([a, b], 0)).rejects.toThrow("Encoded");
    await expect(read([c], MAIL_REQUEST_LIMIT - 3)).rejects.toThrow("Encoded");
    expect(reads).not.toHaveBeenCalled();
    expect((await read([c], MAIL_REQUEST_LIMIT - 4))[0].data.toString()).toBe("x");
    expect((await read([a]))[0].data.length).toBe(MAIL_FILE_LIMIT);
  });

  it("refuses oversized and growing files", async () => {
    const ref = await issue("source");
    const path = join(sendRoot, "source");
    truncateSync(path, MAIL_FILE_LIMIT + 1);
    await expect(read([ref])).rejects.toThrow("limit");
    writeFileSync(path, "approved");
    const sizes: number[] = [];
    vi.mocked(open).mockImplementation(async (...args) => {
      const file = await actualOpen(...args);
      if (args[0] === path) {
        const original = file.read.bind(file);
        file.read = (async (buffer: Buffer, offset: number, length: number) => {
          sizes.push(length);
          const result = await original(buffer, offset, Math.min(length, 5));
          if (offset === 0) appendFileSync(path, Buffer.alloc(MAIL_FILE_LIMIT));
          return result;
        }) as typeof file.read;
      }
      return file;
    });
    await expect(read([ref])).rejects.toThrow("changed");
    expect(sizes).toEqual([9, 4]); // initial size + 1, then only the remaining bytes
  });

  it("enforces the OneDrive file limit before and after approval", async () => {
    const roots = { uploadRoot: outside, approvalDirectory };
    const scope = { ...context, roots, accounts: [{ localTransfers: roots }] };
    const target = () => ({ parent_id: "", parent_path: "", name: "upload", overwrite: false });
    const path = join(outside, "upload");
    writeFileSync(path, Buffer.alloc(ONEDRIVE_SIMPLE_UPLOAD_LIMIT));
    const approve = () => issueReference({ agent: "test", account: "default", root: outside, approvalDirectory,
      action: "upload", destination: target(), file: "upload" });
    const ref = await approve();
    expect((await readApprovedFiles(scope, "upload", [ref], target))[0].data.length).toBe(ONEDRIVE_SIMPLE_UPLOAD_LIMIT);
    const next = await approve();
    appendFileSync(path, "x");
    await expect(approve()).rejects.toThrow("limit");
    await expect(readApprovedFiles(scope, "upload", [next], target)).rejects.toThrow("limit");
  });
});

describe("atomic local publication", () => {
  it("publishes privately without staging debris", async () => {
    const write = await prepareLocalDownload("saved.txt", context);
    const body = Buffer.alloc(1048577, 42);
    await write(body);
    const path = join(downloadRoot, "saved.txt");
    expect(readFileSync(path).equals(body)).toBe(true);
    if (process.platform !== "win32") expect(statSync(path).mode & 0o777).toBe(0o600);
    expect(readdirSync(downloadRoot)).toEqual(["saved.txt"]);
  });

  it("cleans up after a late collision and preserves the original", async () => {
    const write = await prepareLocalDownload("race", context);
    writeFileSync(join(downloadRoot, "race"), "original");
    await expect(write(Buffer.from("other"))).rejects.toThrow("safe local download");
    expect(readFileSync(join(downloadRoot, "race"), "utf8")).toBe("original");
    expect(readdirSync(downloadRoot)).toEqual(["race"]);
  });

  it("does not create a file if the download parent is swapped after validation", async () => {
    const dir = join(downloadRoot, "reports");
    mkdirSync(dir, { mode: 0o700 });
    const write = await prepareLocalDownload("reports/new.txt", context);
    renameSync(dir, join(downloadRoot, "original"));
    symlinkSync(outside, dir, "dir");
    await expect(write(Buffer.from("download"))).rejects.toThrow("safe local download");
    expect(existsSync(join(outside, "new.txt"))).toBe(false);
  });
});
