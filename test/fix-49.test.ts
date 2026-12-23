import { describe, expect, it, vi } from "vitest";
import { splitAddresses } from "../src/tool-common";
import { TOOL_BY_NAME, type ToolCtx } from "../src/tools";

const headers = [
  { name: "From", value: '"Sales Desk" <sales@example.test>' },
  { name: "To", value: '"Doe, Jo" <jo@example.test>, Bob Smith <bob@example.test>' },
  { name: "Cc", value: '"Carol \\"CJ\\" Jones" <carol@example.test>' },
  { name: "Bcc", value: "José <jose@example.test>" },
  { name: "Subject", value: "Plan" },
];

async function update(args: object = {}, stored = headers) {
  const updateDraft = vi.fn(async (_id: string, _raw: string, _threadId?: string) => ({ id: "d1" }));
  const gmail = { getDraft: async () => ({ message: { id: "m1", threadId: "t1", payload: { headers: stored } } }), updateDraft };
  const row = TOOL_BY_NAME.get("update_draft")!;
  const ctx = { alias: "a", email: "owner@example.test", provider: "google", gmail } as unknown as ToolCtx;
  await row.handler(ctx, row.input.parse({ account: "a", draft_id: "d1", body: "new body", ...args }));
  return atob(updateDraft.mock.calls[0][1].replace(/-/g, "+").replace(/_/g, "/"));
}

const line = (raw: string, name: string) => raw.split("\r\n").find((l) => l.startsWith(`${name}: `));

describe("#49 Gmail update_draft keeps omitted address headers", () => {
  it("keeps the send-as From and every display name", async () => {
    const raw = await update();
    expect(line(raw, "From")).toBe('From: "Sales Desk" <sales@example.test>');
    expect(line(raw, "To")).toBe('To: "Doe, Jo" <jo@example.test>, "Bob Smith" <bob@example.test>');
    expect(line(raw, "Cc")).toBe('Cc: "Carol \\"CJ\\" Jones" <carol@example.test>');
    expect(line(raw, "Bcc")).toMatch(/^Bcc: =\?UTF-8\?B\?[A-Za-z0-9+/=]+\?= <jose@example.test>$/);
  });

  it("still replaces the recipients that are given, keeping From", async () => {
    const raw = await update({ to: ["new@example.test"], cc: [] });
    expect(line(raw, "From")).toBe('From: "Sales Desk" <sales@example.test>');
    expect(line(raw, "To")).toBe("To: new@example.test");
    expect(line(raw, "Cc")).toBeUndefined();
  });

  it("reads a folded Subject, In-Reply-To and References", async () => {
    const raw = await update({}, [
      { name: "To", value: "Bob\r\n <bob@example.test>" },
      { name: "Subject", value: "Plan for\r\n\tthe week" },
      { name: "In-Reply-To", value: "\r\n <m2@example.test>" },
      { name: "References", value: "<m1@example.test>\r\n\t<m2@example.test>" },
    ]);
    expect(line(raw, "To")).toBe('To: "Bob" <bob@example.test>');
    expect(line(raw, "Subject")).toBe("Subject: Plan for the week");
    expect(line(raw, "In-Reply-To")).toBe("In-Reply-To: <m2@example.test>");
    expect(line(raw, "References")).toBe("References: <m1@example.test> <m2@example.test>");
  });

  it("keeps a quote inside a display name, at its start or end too", async () => {
    const raw = await update({}, [
      { name: "To", value: '"5\\" pipe, Inc" <a@example.test>' },
      { name: "Cc", value: 'Jo "CJ" <jo@example.test>' },
      { name: "Bcc", value: '"\\"Quoted\\"" <q@example.test>' },
    ]);
    expect(line(raw, "To")).toBe('To: "5\\" pipe, Inc" <a@example.test>');
    expect(line(raw, "Cc")).toBe('Cc: "Jo \\"CJ\\"" <jo@example.test>');
    expect(line(raw, "Bcc")).toBe('Bcc: "\\"Quoted\\"" <q@example.test>');
  });
});

describe("splitAddresses", () => {
  it.each([
    ['"5\\" pipe, Inc" <a@example.test>', ['"5\\" pipe, Inc" <a@example.test>']],
    ['"a\\\\" <a@example.test>, "b, c" <b@example.test>', ['"a\\\\" <a@example.test>', '"b, c" <b@example.test>']],
    ['a\\b <a@example.test>, "b, c" <b@example.test>', ["a\\b <a@example.test>", '"b, c" <b@example.test>']],
  ])("splits %s", (value, expected) => expect(splitAddresses(value)).toEqual(expected));
});
