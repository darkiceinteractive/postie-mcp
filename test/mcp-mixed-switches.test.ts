import { beforeAll, expect, it } from "vitest";
import { fake, gmailMessage, installFake } from "./fake-google";
import { msFake, msMessage } from "./fake-microsoft";
import { zohoFake, zohoMessage } from "./fake-zoho";
import { connect, fresh, link } from "./e2e/connector";
import { rpc } from "./mcp-client";

beforeAll(installFake);

it("applies REST Read and Send group and tool switches to the same authenticated MCP connection across three providers", async () => {
  await fresh();
  const google = await link("mail", "google");
  await google.change({ group: "send" }, false);
  const microsoft = await link("mail", "microsoft");
  await microsoft.change({ group: "send" }, false);
  const zoho = await link("mail", "zoho");
  await zoho.change({ group: "send" }, false);
  const accounts = [google, microsoft, zoho];
  fake.mailboxes[google.email] = [[gmailMessage({ id: "gm1", threadId: "gt1", from: "sender@example.test", to: google.email, subject: "Quarterly", body: "g", messageId: "<gm1@example.test>" })]];
  msFake.mailboxes[microsoft.email] = [msMessage({ id: "mm1", conv: "mt1", from: "sender@example.test", to: microsoft.email, subject: "Quarterly", body: "m" })];
  zohoFake.mailbox(zoho.email).messages = [zohoMessage({ id: "201", thread: "7001", from: "sender@example.test", to: zoho.email, subject: "Quarterly", body: "z" })];
  const path = "/mcp/mail";
  const grant = await connect(path);
  const token = grant.access_token;
  const invoke = async (name: string, args: Record<string, unknown>) => {
    const { res, body } = await rpc(token, "tools/call", { name, arguments: args }, path);
    expect(res.status).toBe(200);
    expect(body.result).toBeDefined();
    const text = body.result.content[0].text as string;
    return { error: !!body.result.isError, text, value: body.result.isError ? null : JSON.parse(text) };
  };
  const requests = (alias: string) => alias === "google"
    ? fake.calls.filter(c => c.kind === "gmail" && c.auth === google.email).length
    : alias === "microsoft"
      ? msFake.calls.filter(c => c.kind === "graph" && c.mailbox === microsoft.email).length
      : zohoFake.mailCalls(zoho.email).length;
  const search = (account: string) => invoke("search", { account, query: "quarterly" });
  const baseline = await search("all");
  expect(baseline.error, baseline.text).toBe(false);
  expect(baseline.value.errors).toEqual([]);
  expect(Object.fromEntries(baseline.value.results.map((x: any) => [x.account, x.threads.map((t: any) => t.thread_id)]))).toEqual({ google: ["gt1"], microsoft: ["mt1"], zoho: ["7001"] });

  for (const account of accounts) for (const target of [{ group: "read" }, { tool: "search" }] as const) {
    await account.change(target, false);
    const before = requests(account.account);
    const denied = await search(account.account);
    expect(denied.error).toBe(true);
    expect(denied.text).toMatch(/switched off/);
    expect(requests(account.account)).toBe(before);
    const all = await search("all");
    expect(all.error, all.text).toBe(false);
    expect(all.value.results.map((x: any) => x.account).sort()).toEqual(accounts.filter(a => a !== account).map(a => a.account).sort());
    expect(all.value.errors).toHaveLength(1);
    expect(all.value.errors[0]).toMatchObject({ account: account.account, error: expect.stringMatching(/switched off/) });
    expect(requests(account.account)).toBe(before);
    await account.change(target, true);
    const allowed = await search(account.account);
    expect(allowed.error, allowed.text).toBe(false);
    expect(allowed.value.threads).toHaveLength(1);
    await account.change(target, false);
    const afterRead = requests(account.account);
    expect((await search(account.account)).text).toMatch(/switched off/);
    expect(requests(account.account)).toBe(afterRead);
    await account.change(target, true);
  }

  for (const account of accounts) await account.change({ group: "read" }, false);
  const beforeAllOff = accounts.map(a => requests(a.account));
  const allOff = await search("all");
  expect(allOff.error).toBe(true);
  expect(allOff.text).toContain("No account can run search");
  for (const account of accounts) expect(allOff.text).toMatch(new RegExp(`${account.account}:.*switched off`));
  expect(accounts.map(a => requests(a.account))).toEqual(beforeAllOff);
  for (const account of accounts) await account.change({ group: "read" }, true);
  const restored = await search("all");
  expect(restored.error, restored.text).toBe(false);
  expect(restored.value.errors).toEqual([]);
  expect(restored.value.results.map((x: any) => x.account).sort()).toEqual(accounts.map(a => a.account).sort());

  const draftCounts = () => [
    fake.calls.filter(c => c.kind === "gmail" && c.method === "POST" && c.path === "drafts").length,
    msFake.calls.filter(c => c.kind === "graph" && c.method === "POST" && c.path === "messages").length,
    zohoFake.mailCalls().filter(c => c.method === "POST" && c.path === "messages" && c.body?.mode === "draft").length,
  ];
  for (const [i, account] of accounts.entries()) for (const target of [{ group: "draft" }, { tool: "create_draft" }] as const) {
    const create = () => invoke("create_draft", { account: account.account, to: ["recipient@example.test"], subject: "Draft switch fixture", body: "fixture" });
    await account.change(target, false);
    const before = requests(account.account);
    const counts = draftCounts();
    const denied = await create();
    expect(denied.error).toBe(true);
    expect(denied.text).toMatch(/switched off/);
    expect(requests(account.account)).toBe(before);
    expect(draftCounts()).toEqual(counts);
    await account.change(target, true);
    const created = await create();
    expect(created.error, created.text).toBe(false);
    expect(created.value.draft_id).toBeTruthy();
    const expected = [...counts]; expected[i]++;
    expect(draftCounts()).toEqual(expected);
    await account.change(target, false);
    const after = requests(account.account);
    const deniedAgain = await create();
    expect(deniedAgain.error).toBe(true);
    expect(deniedAgain.text).toMatch(/switched off/);
    expect(requests(account.account)).toBe(after);
    expect(draftCounts()).toEqual(expected);
    await account.change(target, true);
  }

  const sendCounts = () => [fake.calls.filter(c => c.path === "drafts/send").length, msFake.calls.filter(c => c.kind === "graph" && c.path.endsWith("/send")).length, zohoFake.sent.length];
  for (const [i, account] of accounts.entries()) {
    const sendDraft = async (id: string) => invoke("send_draft", { account: account.account, draft_id: id });
    for (const target of [{ group: "send" }, { tool: "send_draft" }] as const) {
      const draft = await invoke("create_draft", { account: account.account, to: ["recipient@example.test"], subject: "Synthetic draft", body: "fixture" });
      expect(draft.error, draft.text).toBe(false);
      if ("tool" in target) await account.change({ group: "send" }, true);
      await account.change(target, false);
      const before = requests(account.account);
      const count = sendCounts();
      const denied = await sendDraft(draft.value.draft_id);
      expect(denied.error).toBe(true);
      expect(denied.text).toMatch(/switched off/);
      expect(requests(account.account)).toBe(before);
      expect(sendCounts()).toEqual(count);
      for (const other of accounts.slice(i + 1)) {
        const otherDenied = await invoke("send_draft", { account: other.account, draft_id: "1" });
        expect(otherDenied.error).toBe(true);
        expect(otherDenied.text).toMatch(/switched off/);
      }
      expect(sendCounts()).toEqual(count);
      await account.change(target, true);
      const sent = await sendDraft(draft.value.draft_id);
      expect(sent.error, sent.text).toBe(false);
      expect(sent.value).toMatchObject({ account: account.account, sent: true });
      const expected = [...count]; expected[i]++;
      expect(sendCounts()).toEqual(expected);
      await account.change(target, false);
      const afterSend = requests(account.account);
      const again = await sendDraft(draft.value.draft_id);
      expect(again.error).toBe(true);
      expect(again.text).toMatch(/switched off/);
      expect(requests(account.account)).toBe(afterSend);
      expect(sendCounts()).toEqual(expected);
      if ("tool" in target) await account.change({ group: "send" }, false);
    }
  }
}, 30000);
