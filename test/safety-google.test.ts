import { abortAllDurableObjects, reset } from "cloudflare:test";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { bodyText, TOOL_BY_NAME } from "../src/tools";
import { fake, gmailMessage, installFake, rawOf } from "./fake-google";
import { seed, stub } from "./helpers";

const ME = "owner@example.test";

const call = async (name: string, args: Record<string, unknown>) => {
  const r = await stub().callTool(name, { account: "owner", ...args }, "https://example.com");
  return { ok: r.ok, text: r.text, json: r.ok ? (JSON.parse(r.text) as any) : null };
};

let realFetch: typeof fetch;
beforeAll(installFake);
beforeEach(async () => {
  realFetch = globalThis.fetch;
  fake.reset();
  await reset();
  await abortAllDurableObjects();
  await seed(ME);
});
afterEach(() => {
  globalThis.fetch = realFetch;
});

const b64 = (text: string) => btoa(String.fromCharCode(...new TextEncoder().encode(text))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
type Part = { mimeType: string; filename?: string; headers?: { name: string; value: string }[]; body?: { data?: string; size?: number; attachmentId?: string }; parts?: Part[] };
const leaf = (mimeType: string, text: string): Part => ({ mimeType, filename: "", body: { data: b64(text), size: text.length } });
const multi = (subtype: string, ...parts: Part[]): Part => ({ mimeType: `multipart/${subtype}`, parts });
const file = (filename: string, mimeType = "application/pdf", parts?: Part[]): Part => ({ mimeType, filename, body: { attachmentId: "att1", size: 10 }, ...(parts ? { parts } : {}) });

type Spec = Partial<Parameters<typeof gmailMessage>[0]> & { id?: string };
const gm = (o: Spec = {}, payload?: Part) => {
  const id = o.id ?? "m1";
  const m = gmailMessage({ id, threadId: "t1", from: "Bob <bob@example.test>", to: ME, subject: "Plan", body: "body", messageId: `<${id}@example.test>`, ...o });
  if (payload) m.payload = { ...payload, headers: m.payload.headers } as typeof m.payload;
  return m;
};
const thread = (...messages: ReturnType<typeof gm>[]) => (fake.mailboxes[ME] = [messages]);

const writes = () => fake.calls.filter((c) => c.kind === "gmail" && c.method !== "GET");

describe("update_draft on a draft with files", () => {
  it.each([
    ["an attached file", multi("mixed", leaf("text/plain", "old"), file("contract.pdf"))],
    ["an inline image with no name", multi("related", leaf("text/html", "<img src=cid:logo>"), { mimeType: "image/png", filename: "", body: { attachmentId: "i1", size: 4 } })],
    ["a part with a Content-ID", multi("related", leaf("text/html", "x"), { ...leaf("text/plain", "y"), headers: [{ name: "Content-ID", value: "<c1>" }] })],
    ["an unnamed CSV part", multi("mixed", leaf("text/plain", "old"), leaf("text/csv", "a,b"))],
    ["an unnamed text file", multi("mixed", leaf("text/plain", "old"), { ...leaf("text/plain", "x"), headers: [{ name: "Content-Disposition", value: 'Attachment; size="3"' }] })],
    ["an unnamed invitation", multi("alternative", leaf("text/plain", "old"), leaf("text/calendar", "BEGIN:VCALENDAR"))],
  ])("is refused for %s, and nothing is written", async (_what, body) => {
    fake.draftBody = body;
    const r = await call("update_draft", { draft_id: "d1", body: "new text" });
    expect(r.ok, r.text).toBe(false);
    expect(r.text).toContain("Edit it in Gmail, or make a new draft");
    expect(writes()).toEqual([]);
  });

  it("still updates a draft of plain text and HTML", async () => {
    fake.draftBody = multi("alternative", leaf("text/plain", "old"), leaf("TEXT/HTML", "<p>old</p>"));
    const r = await call("update_draft", { draft_id: "d1", body: "new text" });
    expect(r.ok, r.text).toBe(true);
  });

  it("still updates a text draft whose large body came as an attachment id", async () => {
    fake.draftBody = multi("alternative", { mimeType: "text/plain", filename: "", body: { attachmentId: "big", size: 5_000_000 } }, leaf("text/html", "<p>old</p>"));
    const r = await call("update_draft", { draft_id: "d1", body: "new text" });
    expect(r.ok, r.text).toBe(true);
    expect(writes().map((c) => c.method)).toEqual(["PUT"]);
  });
});

describe("who reply_draft answers", () => {
  const reply = (reply_all = false) => call("reply_draft", { thread_id: "t1", body: "ok", reply_all });

  it.each(["SPAM", "TRASH"])("passes over a newer message in %s and says so", async (label) => {
    thread(gm(), gm({ id: "m2", from: "bob@examp1e-pay.test", labels: [label] }));
    const r = await reply();
    expect(r.json.to).toEqual(["bob@example.test"]);
    expect(r.json.note).toContain("A newer message in this thread is in Spam or Trash");
    expect(rawOf(writes()[0] as { body: unknown })).toContain("In-Reply-To: <m1@example.test>");
  });

  it("uses a thread that is all in Trash and says so", async () => {
    thread(gm({ labels: ["TRASH"] }));
    const r = await reply();
    expect(r.json.to).toEqual(["bob@example.test"]);
    expect(r.json.note).toContain("Every message in this thread is in Spam or Trash");
  });

  it("adds no note when nothing was passed over", async () => {
    thread(gm({ id: "m0", labels: ["TRASH"] }), gm());
    expect((await reply()).json).not.toHaveProperty("note");
  });
});

describe("a send that gets no clear answer", () => {
  const failSend = async (answer: () => Response | Promise<Response>) => {
    await stub().setSwitch(`sub-${ME}`, { group: "send" }, true);
    const inner = globalThis.fetch;
    globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
      const req = new Request(input, init);
      return req.url.endsWith("/drafts/send") ? answer() : inner(req);
    };
    return call("send_draft", { draft_id: "d1" });
  };

  it.each([
    ["a lost connection", () => Promise.reject(new TypeError("Network connection lost."))],
    ["a timeout", () => Promise.reject(new DOMException("Provider request timed out", "TimeoutError"))],
    ["a 502", () => new Response("bad gateway", { status: 502 })],
    ["a cut off answer", () => new Response('{"id":')],
  ])("says the mail may have gone after %s", async (_what, answer) => {
    const r = await failSend(answer as () => Response);
    expect(r.ok).toBe(false);
    expect(r.text).toContain("The mail may have been sent. Check Sent before trying again.");
  });

  it("reports a refused send as it is", async () => {
    const r = await failSend(() => Response.json({ error: { message: "Invalid To header" } }, { status: 400 }));
    expect(r.text).toBe("Gmail API error 400: Invalid To header");
  });

  it("does not say so when no send was made", async () => {
    await stub().setSwitch(`sub-${ME}`, { group: "send" }, true);
    fake.tokenFailures = 5;
    const r = await call("send_draft", { draft_id: "d1" });
    expect(r.ok).toBe(false);
    expect(r.text).not.toContain("may have been sent");
  });
});

describe("forward_draft", () => {
  it("does not promise that no provider carries attachments", () => {
    const { description } = TOOL_BY_NAME.get("forward_draft")!;
    expect(description).toContain("Gmail drafts leave the original's attachments off");
    expect(description).toContain("Outlook and Zoho Mail drafts carry them");
  });
});

describe("the text of a received message", () => {
  const body = async (payload: Part) => {
    thread(gm({}, payload));
    const r = await call("get_thread", { thread_id: "t1" });
    expect(r.ok, r.text).toBe(true);
    return (r.json.messages[0].body as string).split("\n").slice(2, -1).join("\n");
  };
  const html = (text: string) => leaf("text/html", text);
  const plain = (text: string) => leaf("text/plain", text);
  const both = multi("alternative", plain("Hello in text"), html("<p>Hello in HTML</p>"));
  const image: Part = { mimeType: "image/png", filename: "", body: { attachmentId: "i1", size: 4 } };
  const tooLarge: Part = { mimeType: "text/plain", filename: "", body: { attachmentId: "big", size: 5_000_000 } };

  it.each([
    ["an HTML message with a plain footer", multi("mixed", html("<p>Cancelled.</p>"), plain("-- list footer")), "Cancelled.\n\n-- list footer"],
    ["text split around an inline file", multi("mixed", plain("Quote below."), file("q.pdf"), plain("Price changes Friday.")), "Quote below.\n\nPrice changes Friday."],
    ["alternatives under mixed", multi("mixed", both, plain("footer")), "Hello in text\n\nfooter"],
    ["related under alternative", multi("alternative", plain("Hello in text"), multi("related", html("<p>Hello in HTML</p>"), image)), "Hello in text"],
    ["a signed message", multi("signed", both, file("signature.asc", "application/pgp-signature")), "Hello in text"],
    ["an empty plain alternative", multi("alternative", plain("\r\n"), html("<p>Hello in HTML</p>")), "Hello in HTML"],
    ["an attached email", multi("mixed", html("<p>I disagree.</p>"), file("c.eml", "message/rfc822", [plain("I authorise the charge.")])), "I disagree."],
    ["an attached email with no name", multi("mixed", plain("See below."), { mimeType: "message/rfc822", parts: [plain("I authorise the charge.")] }), "See below.\n\n[An attached email is not shown.]"],
    ["a mail that is only an attached email", multi("mixed", file("c.eml", "message/rfc822", [plain("I authorise the charge.")])), "[An attached email is not shown.]"],
    ["an attached email under an empty text", multi("mixed", plain("\r\n"), file("c.eml", "message/rfc822")), "[An attached email is not shown.]"],
    ["a mail whose whole body is an email", file("c.eml", "message/rfc822", [plain("I authorise the charge.")]), "[An attached email is not shown.]"],
    ["a mail that is only a PDF", multi("mixed", file("q.pdf")), ""],
    ["a body too large to return", tooLarge, "[Part of the message text was too large to return. Read it in Gmail.]"],
    ["a too large text part that has an HTML twin", multi("alternative", tooLarge, html("<p>Hello in HTML</p>")), "Hello in HTML"],
    ["a text part with an empty list of parts", { ...plain("Hello in text"), parts: [] }, "Hello in text"],
    ["a multipart that has a filename", multi("mixed", { ...multi("alternative", plain("Hello in text"), html("<p>Hello in HTML</p>")), filename: "message" }, plain("footer")), "Hello in text\n\nfooter"],
    ["an alternative with no text before an HTML one", multi("alternative", multi("related", image), multi("mixed", html("<p>Hello in HTML</p>"), file("q.pdf"))), "Hello in HTML"],
    ["HTML with a style and a script", html("<STYLE>p{}</style ><b>x</b></Style>A<script>if (a<b) '<style>'</script>B<br >C <a href=x>D</a><style>p{}</style>"), "xAB\nC D"],
  ])("reads %s", async (_what, payload, expected) => {
    expect(await body(payload)).toBe(expected);
  });

  const text = (payload: Part) => bodyText({ id: "m1", threadId: "t1", payload });

  it("decodes only the alternative it returns", () => {
    const decode = vi.spyOn(globalThis, "atob");
    try {
      expect(text(both)).toBe("Hello in text");
      expect(decode).toHaveBeenCalledTimes(1);
    } finally {
      decode.mockRestore();
    }
  });

  // Eight times the input may take about eight times as long. Work that grows with the square of the input takes 64 times as long.
  it.each(["<style", "<script", "<!--", "<a ", "<", "<br ", "<style></script>", "<script><style>"])("takes time in proportion to the size of HTML that repeats %s", async (piece) => {
    const seconds = async (size: number) => {
      const payload: Part = { mimeType: "text/html", filename: "", body: { data: btoa(piece.repeat(Math.ceil(size / piece.length))) } };
      let best = Infinity;
      for (let i = 0; i < 3; i++) {
        const start = performance.now();
        text(payload);
        best = Math.min(best, performance.now() - start);
      }
      return best;
    };
    const small = await seconds(60_000);
    expect(await seconds(480_000)).toBeLessThan(24 * Math.max(small, 2));
  });

  const forward = async (payload: Part) => {
    thread(gm({}, payload));
    const r = await call("forward_draft", { message_id: "m1", to: ["to@example.test"] });
    expect(r.ok, r.text).toBe(true);
    return r.json;
  };

  it("quotes the same text in a forward", async () => {
    const r = await forward(multi("mixed", html("<p>Cancelled.</p>"), plain("footer")));
    expect(atob(rawOf(writes()[0] as { body: unknown }).split("\r\n\r\n")[1])).toContain("Cancelled.\r\n\r\nfooter");
    expect(r).not.toHaveProperty("note");
  });

  it.each([
    ["is too large to return", tooLarge],
    ["is partly too large to return", multi("mixed", plain("See below."), tooLarge)],
    ["is only an attached email", multi("mixed", file("c.eml", "message/rfc822", [plain("x")]))],
    ["holds an attached email with no name", multi("mixed", plain("See below."), { mimeType: "message/rfc822", parts: [plain("x")] })],
  ])("says a forward's quoted text is incomplete when the original %s", async (_what, payload) => {
    expect((await forward(payload)).note).toContain("The quoted text is incomplete");
  });

  it("adds no forward note when another form of the text is complete", async () => {
    expect(await forward(multi("alternative", tooLarge, html("<p>Hello in HTML</p>")))).not.toHaveProperty("note");
  });
});

describe("labels that are really folders or states", () => {
  const how: Record<string, string> = { TRASH: "use trash or untrash", SPAM: "mark or clear spam in Gmail", SENT: "Gmail sets it itself", DRAFT: "Gmail sets it itself" };

  it.each(["TRASH", "SPAM", "SENT", "DRAFT", "trash", "Spam"])("modify_labels refuses %s to add or remove", async (name) => {
    for (const change of [{ add: [name] }, { remove: [name] }, { add: ["STARRED"], remove: [name] }]) {
      const r = await call("modify_labels", { thread_id: "t1", ...change });
      expect(r.text).toBe(`${name} cannot be set as a label on a Google account; ${how[name.toUpperCase()]}.`);
    }
    expect(writes()).toEqual([]);
  });

  it("refuses a name that only resolves to one of them", async () => {
    const inner = globalThis.fetch;
    globalThis.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
      const req = new Request(input, init);
      return new URL(req.url).pathname.endsWith("/users/me/labels") ? Response.json({ labels: [{ id: "TRASH", name: "Bin" }] }) : inner(req);
    };
    const r = await call("modify_labels", { thread_id: "t1", add: ["Bin"] });
    expect(r.text).toContain("Bin cannot be set as a label");
    expect(writes()).toEqual([]);
  });

  it.each(["TRASH", "trash", "SPAM"])("create_filter refuses to file future mail as %s", async (name) => {
    await stub().setSwitch(`sub-${ME}`, { group: "settings" }, true);
    const r = await call("create_filter", { from: "boss@example.test", add_label: name });
    expect(r.text).toContain("cannot be set as a label on a Google account");
    expect(writes()).toEqual([]);
  });

  it("keeps INBOX, UNREAD and STARRED", async () => {
    const r = await call("modify_labels", { thread_id: "t1", add: ["starred", "UNREAD"], remove: ["INBOX"] });
    expect(r.json).toMatchObject({ added: ["STARRED", "UNREAD"], removed: ["INBOX"] });
  });
});
