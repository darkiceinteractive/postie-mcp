import { expect } from "vitest";
import { AREAS } from "../../src/areas";
import { PROVIDERS } from "../../src/providers";
import { stub } from "../helpers";
import { officeFake } from "../fake-zoho-office";
import { zohoJourney } from "./zoho";

type Context = { account: string; email: string; sub: string; call: (name: string, args?: Record<string, unknown>) => Promise<any>; deny: (name: string, args?: Record<string, unknown>) => Promise<string>; change: (target: { group: string }, on: boolean) => Promise<void> };

async function gate(j: Context, areaId: string, tool: string, args: Record<string, unknown>, group: string, missing: string) {
  const before = officeFake.calls.length;
  await j.change({ group }, false);
  expect(await j.deny(tool, args)).toContain("switched off");
  expect(officeFake.calls).toHaveLength(before);
  await j.change({ group }, true);
  const area = AREAS.find((item) => item.id === areaId)!;
  const scopes = [...new Set([...PROVIDERS.zoho.baseScopes, ...area.scopes.zoho, ...Object.values(area.services ?? {}).flatMap((item) => item.scopes.zoho)])];
  await stub().upsertAccount({ sub: j.sub, email: j.email, provider: "zoho", scopes: scopes.filter((scope) => scope !== missing) });
  expect(await j.deny(tool, args)).toContain("needs_scopes");
  expect(officeFake.calls).toHaveLength(before);
  await stub().upsertAccount({ sub: j.sub, email: j.email, provider: "zoho", scopes });
}

zohoJourney("docs", async (context) => {
  officeFake.reset();
  const j = context as Context, { account, call, deny } = j;
  const doc = { account, document_id: "doc" };
  await gate(j, "docs", "get_document", doc, "docs", "ZohoWriter.documentEditor.ALL");
  expect(await call("get_document", doc)).toMatchObject({ document_id: "doc", title: "Example" });
  expect((await call("read_document", doc)).text).toContain("Example text");
  expect(await call("create_document", { account, title: "New" })).toMatchObject({ document_id: "newdoc" });
  expect(await call("export_document", { ...doc, format: "pdf" })).toMatchObject({ format: "pdf", bytes: 8 });
  expect(await deny("append_document_text", { ...doc, text: "Text" })).toContain("not available");
});

zohoJourney("sheets", async (context) => {
  officeFake.reset();
  const j = context as Context, { account, call, deny } = j;
  const book = { account, workbook_id: "book" };
  const base = { ...book, sheet: "Sheet1", range: "A1:B2" };
  await gate(j, "sheets", "read_range", base, "sheets", "ZohoSheet.dataAPI.READ");
  expect(await call("get_workbook", book)).toMatchObject({ workbook_id: "book", sheets: [{ id: "0", name: "Sheet1" }] });
  expect((await call("read_range", base)).values).toEqual([["sample", "3"], ["", ""]]);
  expect(await call("create_workbook", { account, title: "New" })).toMatchObject({ workbook_id: "newbook" });
  expect(await deny("append_rows", { ...base, values: [["next", "4"]] })).toContain("zoho_append_sheet_end");
  expect(await call("append_rows", { ...base, values: [["next", "4"]], zoho_append_sheet_end: true })).toMatchObject({ rows_written: 1 });
  expect((await call("read_range", base)).values).toEqual([["sample", "3"], ["next", "4"]]);
  expect(await call("write_range", { ...base, range: "A1:B1", values: [["changed", "5"]] })).toMatchObject({ cells_written: 2 });
  expect((await call("read_range", base)).values).toEqual([["changed", "5"], ["next", "4"]]);
  expect(await call("export_workbook", { account, workbook_id: "book", format: "pdf" })).toMatchObject({ format: "pdf", size: 8 });
});

zohoJourney("slides", async (context) => {
  officeFake.reset();
  const j = context as Context, { account, call, deny } = j, deck = { account, presentation_id: "deck" };
  await gate(j, "slides", "get_presentation", deck, "slides", "ZohoShow.showdocslist.READ");
  expect(await call("get_presentation", deck)).toMatchObject({ presentation_id: "deck", slide_count: 1 });
  expect((await call("read_slides", deck)).slides[0].text).toContain("First slide");
  expect(await call("create_presentation", { account, title: "New" })).toMatchObject({ presentation_id: "newdeck" });
  expect(await call("append_slide", { ...deck, title: "Heading", text: "Body" })).toMatchObject({ slide_id: "slide2" });
  expect((await call("read_slides", deck)).slides[1].text).toContain("Body");
  expect(await deny("export_presentation", { ...deck, format: "pdf" })).toContain("not available");
});

zohoJourney("chat", async (context) => {
  officeFake.reset();
  const j = context as Context, { account, call, deny } = j, dest = { account, space_id: "cliq:CT_1" };
  await gate(j, "chat", "list_chat_spaces", { account }, "chat", "ZohoCliq.Chats.READ");
  expect((await call("list_chat_spaces", { account })).items).toMatchObject([{ space_id: "cliq:CT_1" }]);
  expect(await call("get_chat_space", dest)).toMatchObject({ space_id: "cliq:CT_1" });
  const first = (await call("list_chat_messages", dest)).items[0];
  expect(first.text).toContain("First message");
  expect(first.thread_id).toBe("CT_1-T-1");
  expect(await call("get_chat_message", { ...dest, message_id: "1_1" })).toMatchObject({ message_id: "1_1" });
  await j.change({ group: "chat_send" }, false);
  expect(await deny("send_chat_message", { ...dest, text: "Hello" })).toContain("switched off");
  await j.change({ group: "chat_send" }, true);
  expect(await call("send_chat_message", { ...dest, text: "Hello" })).toMatchObject({ message_id: "1_2" });
  expect((await call("list_chat_messages", dest)).items[1].text).toContain("Hello");
  const reply = { ...dest, thread_id: first.thread_id, text: "Reply" };
  await gate(j, "chat", "reply_chat_message", reply, "chat_send", "ZohoCliq.Messages.READ");
  expect(await call("reply_chat_message", reply)).toMatchObject({ message_id: "1_3" });
  expect(officeFake.replies).toEqual([{ id: "1_3", content: "Reply" }]);
  expect(officeFake.calls.at(-1)).toMatchObject({ method: "POST", path: "/api/v2/chats/CT_1-T-1/message", body: { text: "Reply", sync_message: true } });
});
