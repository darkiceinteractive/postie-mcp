import { describe, expect, it } from "vitest";
import { findPerson, personInput } from "../src/person-search";

const input = (v: Record<string, unknown> = {}) => personInput.parse({ name: "John Smith", ...v });
const contact = (email: string, id = "c1") => ({ id, name: "John Smith", emails: [email] });
const ok = (value: unknown) => ({ ok: true, text: JSON.stringify(value) });

describe("staged person search", () => {
  it("disambiguates namesakes before mail and calendar, keeping file candidates separate", async () => {
    const calls: string[] = [];
    const result = await findPerson(input(), async tool => {
      calls.push(tool);
      return ok(tool === "search_contacts" ? { contacts: [contact("one@example.test"), contact("two@example.test", "c2")] } : { files: [{ id: "f1", name: "John Smith notes", mime_type: "application/vnd.google-apps.document" }] });
    }, () => true, ["work"]) as any;
    expect(result.ambiguous).toBe(true);
    expect(calls).toEqual(["search_contacts", "search_files"]);
    expect(result.files[0].follow_up).toBe("read_document");
    expect(result.files[0].match).toContain("candidate");
  });

  it("selects exact email, filters calendar and returns references without unrelated snippets", async () => {
    const calls: Array<[string, Record<string, unknown>]> = [];
    const result = await findPerson(input({ email: "one@example.test" }), async (tool, args) => {
      calls.push([tool, args]);
      if (tool === "search_contacts") return ok({ contacts: [contact("one@example.test"), contact("two@example.test")] });
      if (tool === "search") return ok({ threads: [{ thread_id: "m1", snippet: "unrelated secret" }], more: true });
      if (tool === "list_events") return ok({ events: [{ id: "e1", calendar: "cal", attendees: [{ email: "one@example.test" }], title: "Match" }, { id: "e2", attendees: [{ email: "two@example.test" }], title: "Other" }] });
      return ok({ files: [{ id: "f1", name: "John Smith budget", mime_type: "application/vnd.google-apps.spreadsheet" }, { id: "f2", name: "Other", mime_type: "text/plain" }] });
    }, () => true, ["work"]) as any;
    expect(result.candidates).toHaveLength(1);
    expect(result.appointments.map((e: any) => e.event_id)).toEqual(["e1"]);
    expect(JSON.stringify(result)).not.toContain("unrelated secret");
    expect(result.files[0].follow_up).toContain("read_range");
    expect(calls.find(([tool]) => tool === "search")?.[1].query).toBe("one@example.test");
    expect(result.coverage.find((x: any) => x.area === "search").state).toBe("partial");
  });

  it("checks readiness, suppresses failures and caps accounts and calls", async () => {
    let calls = 0;
    const result = await findPerson(input({ email: "one@example.test" }), async () => { calls++; return { ok: false, text: "secret error" }; }, tool => tool !== "list_events", ["a", "b", "c", "d", "e", "f"]) as any;
    expect(calls).toBeLessThanOrEqual(20);
    expect(result.remaining_accounts).toEqual(["f"]);
    expect(result.coverage.some((x: any) => x.state.includes("postie_status"))).toBe(true);
    expect(JSON.stringify(result)).not.toContain("secret error");
  });

  it("tells a search it had no requests for from one that failed, and names the address", async () => {
    const result = await findPerson(input({ email: "one@example.test" }), async tool =>
      tool === "search" ? { ok: false, text: "", unsearched: true } : tool === "list_events" ? { ok: false, text: "" } : ok({}), () => true, ["work"]) as any;
    const of = (area: string) => result.coverage.find((x: any) => x.area === area);
    expect(of("search")).toEqual({ account: "work", area: "search", state: "not searched: request limit reached", note: "Mail with one@example.test was not searched. Search again with that email and area mail." });
    expect(of("list_events").state).toBe("failed");
  });

  it("rejects query syntax, limits dates and supports area continuation", async () => {
    expect(() => input({ name: 'John" OR from:other' })).toThrow();
    expect(() => input({ email: 'a@example.test OR other' })).toThrow();
    const calls: string[] = [];
    await findPerson(input({ area: "files", account: "b" }), async tool => { calls.push(tool); return ok({ contacts: [], files: [] }); }, () => true, ["a", "b"]);
    expect(calls).toEqual(["search_files"]);
    await expect(findPerson(input({ start: "2020-01-01T00:00:00Z", end: "2025-01-01T00:00:00Z" }), async () => ok({}), () => true, ["a"])).rejects.toThrow();
  });

  it("falls back to quoted name candidates without opening messages or files", async () => {
    const result = await findPerson(input({}), async (tool, args) => {
      if (tool === "search") {
        expect(args.query).toBe('"John Smith"');
        return ok({ threads: [{ thread_id: "t1", snippet: "private body" }] });
      }
      if (tool === "search_files") return ok({ files: [{ id: "f1", name: "Budget", mime_type: "application/vnd.google-apps.spreadsheet" }] });
      return ok({ contacts: [] });
    }, () => true, ["work"]) as any;
    expect(result.mail[0].match).toContain("name only");
    expect(result.files[0].match).toContain("index candidate");
    expect(JSON.stringify(result)).not.toContain("private body");
    expect(result.appointments).toHaveLength(0);
  });

  it("skips contact lookup for an explicit email and mail-only continuation, with at most three calls in flight", async () => {
    let active = 0, peak = 0;
    const tools: string[] = [];
    await findPerson(input({ email: "one@example.test", area: "mail" }), async tool => {
      tools.push(tool); active++; peak = Math.max(peak, active);
      await Promise.resolve(); active--;
      return ok({ threads: [] });
    }, () => true, ["a", "b", "c", "d", "e"]);
    expect(tools).toEqual(["search", "search", "search", "search", "search"]);
    expect(peak).toBeLessThanOrEqual(3);
  });
});

describe("one person, several addresses and spellings", () => {
  const run = async (name: string, contacts: unknown[], extra: Record<string, unknown> = {}) => {
    const calls: Array<[string, Record<string, unknown>]> = [];
    const result = await findPerson(input({ name, ...extra }), async (tool, args) => {
      calls.push([tool, args]);
      if (tool === "search_contacts") return ok({ contacts });
      if (tool === "search") return ok({ threads: [{ thread_id: "shared" }, { thread_id: String(args.query) }] });
      if (tool === "list_events") return ok({ events: [{ id: "e1", attendees: [{ email: "sam@home.test" }] }] });
      return ok({ files: [] });
    }, () => true, ["work"]) as any;
    return { result, calls, queries: calls.filter(([tool]) => tool === "search").map(([, args]) => args.query) };
  };

  it("searches each address of one contact, listing a thread once", async () => {
    const { result, queries } = await run("Sam Lee", [{ id: "c1", name: "Sam Lee", emails: ["sam@work.test", "sam@home.test"] }]);
    expect(result).toMatchObject({ ambiguous: false, person: { email: "sam@work.test" } });
    expect(queries).toEqual(["sam@work.test", "sam@home.test"]);
    expect(result.mail.map((m: any) => m.thread_id)).toEqual(["shared", "sam@work.test", "sam@home.test"]);
    expect(result.appointments).toHaveLength(1);
  });

  it("joins contacts that share an address, and keeps unrelated ones apart", async () => {
    const two = [{ id: "c1", name: "Sam Lee", emails: ["a@example.test"] }, { id: "c2", name: "Sam Lee", emails: ["b@example.test"] }];
    expect((await run("Sam Lee", two)).result.ambiguous).toBe(true);
    const joined = await run("Sam Lee", [...two, { id: "c3", name: "Sam Lee", emails: ["b@example.test", "a@example.test"] }]);
    expect(joined.result.ambiguous).toBe(false);
    expect([...joined.queries].sort()).toEqual(["a@example.test", "b@example.test"]);
  });

  it.each(["Siobhan O’Brien", "प्रिया शर्मा", "สมหญิง ใจดี", "José".normalize("NFD")])("accepts the name %s", (name) => {
    expect(input({ name }).name).toBe(name.normalize("NFC"));
  });

  it("uses an address with an apostrophe, given or found on the contact", async () => {
    const contacts = [{ id: "c1", name: "Pat Brien", emails: ["pat.o'brien@example.test"] }];
    for (const extra of [{}, { email: "pat.o'brien@example.test" }]) {
      const { result, queries } = await run("Pat Brien", contacts, extra);
      expect(result.ambiguous).toBe(false);
      expect(queries).toEqual(["pat.o'brien@example.test"]);
    }
  });

  it("matches a stored name in another Unicode form or apostrophe style", async () => {
    expect((await run("José O'Ruiz", [{ id: "c1", name: "José O’Ruiz".normalize("NFD"), emails: ["j@example.test"] }])).result.candidates).toHaveLength(1);
  });
});
