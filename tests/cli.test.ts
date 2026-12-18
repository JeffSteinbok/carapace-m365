import { afterEach, expect, it, vi } from "vitest";
import { run } from "carapace-plugin-sdk/cli";
import { createEntry } from "../src/plugin.js";

vi.mock("../src/handlers.js", async importOriginal => {
  const echo = async (_config: unknown, params: unknown) => params;
  return {
    ...await importOriginal<typeof import("../src/handlers.js")>(),
    getInbox: echo, fetchCalendar: echo, readMessage: echo, deleteMessage: echo,
    searchMail: echo, listTasks: echo, labelMessage: echo,
  };
});

vi.mock("../src/onedrive.js", async importOriginal => ({
  ...await importOriginal<typeof import("../src/onedrive.js")>(),
  readOneDriveFile: async (_config: unknown, params: unknown) => params,
}));

const originalArgv = process.argv;
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  process.argv = originalArgv;
});

async function cli(...args: string[]) {
  const log = vi.spyOn(console, "log").mockImplementation(() => {});
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  vi.spyOn(process, "exit").mockImplementation(() => { throw new Error(String(error.mock.lastCall?.[0])); });
  process.argv = ["node", "dist/bin/m365.js", ...args, "--json"];
  await run(createEntry(), { binName: "m365", envPrefix: "M365" });
  return JSON.parse(log.mock.lastCall![0]);
}

it.each(["personal", "family", "all"])("passes the scheduled %s calendar window as days", async calendar => {
  vi.stubEnv("M365_FEATURES", "Calendars.Read");
  expect(await cli("m365-calendars-fetch", calendar, "7")).toMatchObject({ calendar, days: 7 });
});

it.each([
  [["m365-mail-list-inbox", "inbox", "3"], { folder: "inbox", limit: 3 }],
  [["m365-mail-list-inbox", "--limit=3", "--unread"], { limit: 3, unread: true }],
  [["m365-mail-read", "00123"], { message_id: "00123" }],
  [["m365-mail-label", "id", "--add", "work", "--remove", '["old","done"]'], { add: ["work"], remove: ["old", "done"] }],
  [["m365-files-read", "id", "--offset", "0", "--max-chars", "12"], { offset: 0, max_chars: 12 }],
  [["m365-mail-search", "--limit", "10"], { limit: 10 }],
  [["m365-mail-delete", "id", "--permanent=false"], { message_id: "id", permanent: false }],
  [["m365-tasks-list", "Tasks", "false", "20"], { include_completed: false, limit: 20 }],
  [["m365-calendars-fetch", "personal", "--days-ahead", "2"], { days: 2 }],
] as const)("parses %j", async (args, expected) => {
  if (args[0] === "m365-files-read") vi.stubEnv("M365_FEATURES", "Files.Read");
  expect(await cli(...args)).toMatchObject(expected);
});

it.each([
  ["m365-mail-list-inbox", "--limit", "3x"],
  ["m365-mail-list-inbox", "--limit", "1.5"],
  ["m365-calendars-fetch", "--days", "0"],
  ["m365-tasks-list", "--limit", "9007199254740992"],
  ["m365-mail-delete", "--permanent", "no"],
])("rejects %s %s %s", async (command, flag, value) => {
  await expect(cli(command, flag, value)).rejects.toThrow(flag.slice(2) + " must be");
});
