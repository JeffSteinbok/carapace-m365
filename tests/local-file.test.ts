import { existsSync, linkSync, mkdirSync, mkdtempSync, readFileSync, renameSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { open } from "node:fs/promises";
import { join, resolve } from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { prepareLocalDownload, readLocalFile } from "../src/local-file.js";

vi.mock("node:fs/promises", async (importOriginal) => {
  const actual = await importOriginal<typeof import("node:fs/promises")>();
  return { ...actual, open: vi.fn(actual.open) };
});

const actualOpen = (await vi.importActual<typeof import("node:fs/promises")>("node:fs/promises")).open;
let scratch: string;
let workspace: string;
let outside: string;

beforeEach(() => {
  scratch = mkdtempSync(resolve("tests", "local-file-"));
  workspace = join(scratch, "Workspace");
  outside = join(scratch, "Outside");
  mkdirSync(workspace);
  mkdirSync(outside);
  writeFileSync(join(outside, "file.txt"), "outside");
});

afterEach(() => {
  vi.mocked(open).mockReset();
  rmSync(scratch, { recursive: true, force: true });
});

describe("local file policy", () => {
  it("rejects a multiply linked regular file", async () => {
    linkSync(join(outside, "file.txt"), join(workspace, "file.txt"));
    await expect(readLocalFile("file.txt", workspace)).rejects.toThrow("allowed directory");
  });

  it("refuses a different file if an ancestor is replaced immediately before open", async () => {
    const dir = join(workspace, "reports");
    mkdirSync(dir);
    writeFileSync(join(dir, "file.txt"), "inside");
    vi.mocked(open).mockImplementationOnce((...args) => {
      renameSync(dir, join(workspace, "original"));
      symlinkSync(outside, dir, "dir");
      return actualOpen(...args);
    });
    await expect(readLocalFile(join("reports", "file.txt"), workspace)).rejects.toThrow("allowed directory");
    expect(open).toHaveBeenCalledOnce();
  });

  it("matches case variants only when the filesystem resolves them to the same root", async () => {
    writeFileSync(join(workspace, "file.txt"), "inside");
    const variant = join(scratch, "wORKSPACE");
    const file = join(variant, "file.txt");
    if (existsSync(variant)) {
      await expect(readLocalFile(file, workspace)).resolves.toEqual(Buffer.from("inside"));
      const download = await prepareLocalDownload(join(variant, "saved.txt"), workspace, false);
      await download.write(Buffer.from("saved"));
      expect(readFileSync(join(workspace, "saved.txt"), "utf8")).toBe("saved");
    } else {
      mkdirSync(variant);
      writeFileSync(file, "different directory");
      await expect(readLocalFile(file, workspace)).rejects.toThrow("allowed directory");
    }
  });

  it("does not create a file if the download parent is swapped after validation", async () => {
    const dir = join(workspace, "reports");
    mkdirSync(dir);
    const download = await prepareLocalDownload(join(dir, "new.txt"), workspace, false);
    renameSync(dir, join(workspace, "original"));
    symlinkSync(outside, dir, "dir");
    await expect(download.write(Buffer.from("download"))).rejects.toThrow("safe local download");
    expect(existsSync(join(outside, "new.txt"))).toBe(false);
  });
});
