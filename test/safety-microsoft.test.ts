import { abortAllDurableObjects, reset } from "cloudflare:test";
import { afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { fake, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "./fake-microsoft";
import { stub } from "./helpers";
import { MS_BASE_SCOPES, MS_SCOPES } from "../src/microsoft";

const MS = "ms@example.test";

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, { account: "ms", ...args }, "https://example.com");
  return { ok: r.ok, text: r.text, json: r.ok ? (JSON.parse(r.text) as any) : null };
};

let realFetch: typeof fetch;
beforeAll(installFake);
beforeEach(async () => {
  realFetch = globalThis.fetch;
  fake.reset();
  msFake.reset();
  await reset();
  await abortAllDurableObjects();
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  await stub().upsertAccount({ sub: `ms:id-${MS}`, email: MS, refreshToken: `msrt-${MS}`, scopes: [...MS_BASE_SCOPES, MS_SCOPES.settingsWrite], provider: "microsoft" });
});
afterEach(() => {
  globalThis.fetch = realFetch;
});

const mail = (id: string, from: string, folder: string, day: number) =>
  msMessage({ id, conv: "c1", from, to: MS, subject: "Plan", body: id, folder, date: `2026-11-${day}T09:00:00Z` });

describe("who reply_draft answers", () => {
  const reply = () => call("reply_draft", { thread_id: "c1", body: "ok" });

  it.each(["junkemail", "deleteditems"])("skips a message in %s and says so", async (folder) => {
    msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "inbox", 20), mail("om2", "bob@examp1e-pay.test", folder, 21)];
    const r = await reply();
    expect(r.json).toMatchObject({ to: ["bob@example.test"], note: "Messages in Junk or Deleted Items were skipped when choosing who to reply to." });
  });

  it("uses a thread that is all in Junk and says so", async () => {
    msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "junkemail", 20)];
    const r = await reply();
    expect(r.json.to).toEqual(["bob@example.test"]);
    expect(r.json.note).toContain("The whole thread is in Junk or Deleted Items");
  });

  it("adds no note when nothing was skipped", async () => {
    msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "inbox", 20)];
    expect((await reply()).json).not.toHaveProperty("note");
  });

  const own = (to: string, cc?: string) => msMessage({ id: "own", conv: "c1", from: MS, to, cc, subject: "RE: Plan", body: "own", folder: "sentitems", date: "2026-11-22T09:00:00Z" });
  // The addresses in the result, and those on the draft in the mailbox, which is what would be sent.
  const addressed = async (extra: Record<string, unknown> = {}) => {
    const r = await call("reply_draft", { thread_id: "c1", body: "ok", ...extra });
    expect(r.ok, r.text).toBe(true);
    const draft = msFake.mailboxes[MS].find((m) => m.id === r.json.draft_id)!;
    const on = (list?: { emailAddress: { address: string } }[]) => list!.map((x) => x.emailAddress.address);
    expect({ to: on(draft.toRecipients), cc: on(draft.ccRecipients) }).toEqual({ to: r.json.to, cc: r.json.cc });
    return r.json;
  };

  describe.each([{}, { reply_all: true }, { html_body: "<p>ok</p>" }, { reply_all: true, html_body: "<p>ok</p>" }])("with %j", (extra) => {
    it.each(["junkemail", "deleteditems"])("answers the people the owner wrote to when the other message is in %s", async (folder) => {
      msFake.mailboxes[MS] = [mail("om1", "eve@example.test", folder, 20), own("bob@example.test")];
      expect(await addressed(extra)).toMatchObject({ to: ["bob@example.test"], cc: [], note: expect.stringContaining("were skipped") });
    });

    it("answers the people of a sent mail that nobody has answered", async () => {
      msFake.mailboxes[MS] = [own("bob@example.test")];
      expect(await addressed(extra)).toMatchObject({ to: ["bob@example.test"], cc: [] });
    });

    it("does not go back to someone the owner dropped", async () => {
      msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "inbox", 20), own("carol@example.test", `dan@example.test, Carol@example.test, ${MS}`)];
      expect(await addressed(extra)).toMatchObject({ to: ["carol@example.test"], cc: "reply_all" in extra ? ["dan@example.test"] : [] });
    });

    it("keeps a note to self addressed to the owner", async () => {
      msFake.mailboxes[MS] = [own(MS)];
      expect(await addressed(extra)).toMatchObject({ to: [MS], cc: [] });
    });

    it("answers the other person when the owner's newest message has no To address", async () => {
      msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "inbox", 20), { ...own(MS), toRecipients: [] }];
      expect(await addressed(extra)).toMatchObject({ to: ["bob@example.test"], note: expect.stringMatching(/no To address.*Check the address/) });
    });
  });

  it("answers the Cc people when the owner's only message has no To address and reply_all is off", async () => {
    msFake.mailboxes[MS] = [{ ...own(MS, "dan@example.test"), toRecipients: [] }];
    expect(await addressed()).toMatchObject({ to: ["dan@example.test"], cc: [] });
  });
});

describe("a folder lookup that fails", () => {
  const UNCHECKED = /Could not check Junk and Deleted Items.*Check the address before sending/;
  // Answers the lookup of these folders with this status, or the whole request when no folder is named.
  const failLookup = (status: number, ...names: string[]) => {
    globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
      const req = new Request(input, init);
      const batch = req.url.endsWith("/$batch");
      if (batch && !names.length) return Response.json({ error: { message: "unavailable" } }, { status });
      const res = await realFetch(req);
      if (!batch) return res;
      const { responses } = (await res.json()) as { responses: { id: string }[] };
      return Response.json({ responses: responses.map((r) => (names.includes(r.id) ? { id: r.id, status, body: { error: { message: "failed" } } } : r)) });
    };
  };
  const reply = () => call("reply_draft", { thread_id: "c1", body: "ok" });
  const lookups = () => msFake.calls.filter((c) => c.kind === "batch").length;
  beforeEach(() => {
    msFake.mailboxes[MS] = [mail("om1", "bob@example.test", "inbox", 20), mail("om2", "bob@examp1e-pay.test", "junkemail", 21)];
  });

  it.each([
    ["Junk", 503, ["junkemail"]],
    ["Deleted Items", 429, ["deleteditems"]],
    ["the whole request", 503, []],
  ] as const)("still drafts, says so, and is tried again: %s", async (_what, status, names) => {
    failLookup(status, ...names);
    const first = await reply();
    expect(first.ok, first.text).toBe(true);
    expect(first.json.note).toMatch(UNCHECKED);
    globalThis.fetch = realFetch;
    expect((await reply()).json).toMatchObject({ to: ["bob@example.test"], note: "Messages in Junk or Deleted Items were skipped when choosing who to reply to." });
  });

  it("is not repeated for a mailbox that has no Archive folder", async () => {
    failLookup(404, "archive");
    expect((await reply()).json.to).toEqual(["bob@example.test"]);
    expect((await reply()).json.note).not.toMatch(UNCHECKED);
    expect(lookups()).toBe(1);
  });
});

describe("a send that gets no clear answer", () => {
  const failSend = async (answer: () => Response | Promise<Response>) => {
    await stub().setSwitch(`ms:id-${MS}`, { group: "send" }, true);
    msFake.mailboxes[MS] = [msMessage({ id: "d1", conv: "c9", from: MS, to: "bob@example.test", subject: "Hi", body: "x", folder: "drafts", isDraft: true })];
    const inner = globalThis.fetch;
    globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
      const req = new Request(input, init);
      return req.url.endsWith("/send") ? answer() : inner(req);
    };
    return call("send_draft", { draft_id: "d1" });
  };

  it.each([
    ["a lost connection", () => Promise.reject(new TypeError("Network connection lost."))],
    ["a timeout", () => Promise.reject(new DOMException("Provider request timed out", "TimeoutError"))],
    ["a 502", () => new Response("bad gateway", { status: 502 })],
    ["a 503", () => new Response("unavailable", { status: 503 })],
  ])("says the mail may have gone after %s", async (_what, answer) => {
    const r = await failSend(answer as () => Response);
    expect(r.ok).toBe(false);
    expect(r.text).toContain("The mail may have been sent. Check Sent before trying again.");
  });

  it("reports a refused send as it is", async () => {
    const r = await failSend(() => Response.json({ error: { message: "Invalid recipient" } }, { status: 400 }));
    expect(r.text).toBe("Microsoft Graph error 400: Invalid recipient");
  });
});

describe("forward_draft", () => {
  it("leaves the original's attachments on an Outlook draft, as its description says", async () => {
    msFake.mailboxes[MS] = [msMessage({ id: "om1", conv: "c1", from: "hr@example.test", to: MS, subject: "Review", body: "x", attachments: true })];
    expect((await call("forward_draft", { message_id: "om1", to: ["dan@example.test"] })).ok).toBe(true);
    expect(msFake.calls.some((c) => c.path === "messages/om1/createForward")).toBe(true);
  });
});
