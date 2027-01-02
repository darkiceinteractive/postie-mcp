import { describe, expect, it } from "vitest";
import { search } from "../src/outlook-tools";
import type { ToolCtx } from "../src/tools";
import { FOLDER_IDS } from "./fake-microsoft";

const hit = (id: string, day: number, folder: string, conversationId = id) => ({ id, conversationId, subject: id, receivedDateTime: `2026-11-${day}T09:00:00Z`, parentFolderId: folder });

function run(pages: Record<string, object[]>, max_results: number) {
  const graph = { folders: async () => FOLDER_IDS, request: async (_method: string, path: string) => ({ value: pages[path] ?? [] }) };
  return search({ alias: "pat", provider: "microsoft", graph } as unknown as ToolCtx, { query: "quarterly", max_results, include_spam_trash: true });
}

describe("#50 Outlook search orders $search hits by received time", () => {
  it("keeps the newest threads when folders are searched separately", async () => {
    const result = await run({
      messages: [hit("A", 23, FOLDER_IDS.inbox)],
      "mailFolders/deleteditems/messages": [hit("C", 25, FOLDER_IDS.deleteditems), hit("D", 26, FOLDER_IDS.deleteditems)],
    }, 2);
    expect(result.threads.map((t) => t.thread_id)).toEqual(["D", "C"]);
    expect(result.more).toBe(true);
  });

  it("summarises a thread from its newest message, not the most relevant one", async () => {
    const result = await run({ messages: [hit("old", 23, FOLDER_IDS.inbox, "conv"), hit("new", 27, FOLDER_IDS.inbox, "conv")] }, 5);
    expect(result.threads).toMatchObject([{ thread_id: "conv", subject: "new", date: "2026-11-27T09:00:00Z", messages: 2 }]);
  });
});
