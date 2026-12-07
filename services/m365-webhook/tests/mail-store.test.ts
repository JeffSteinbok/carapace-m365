import { chmodSync, mkdtempSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { MailStore } from "@carapace/m365-mail-store";
import { expect, it } from "vitest";

it.skipIf(process.platform === "win32")("uses owner-only modes for new and existing mail caches", () => {
  const scratch = mkdtempSync(join(tmpdir(), "m365-mail-store-"));
  const path = join(scratch, "private", "mail.sqlite");
  const mode = (file: string) => statSync(file).mode & 0o777;
  const files = [path, path + "-wal", path + "-shm"];
  try {
    const store = new MailStore(path);
    try {
      expect(mode(dirname(path))).toBe(0o700);
      expect(files.map(mode)).toEqual([0o600, 0o600, 0o600]);
      for (const file of files) chmodSync(file, 0o644);
      const reopened = new MailStore(path);
      try {
        expect(files.map(mode)).toEqual([0o600, 0o600, 0o600]);
        expect(reopened.count()).toBe(0);
      } finally {
        reopened.close();
      }
    } finally {
      store.close();
    }
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});
