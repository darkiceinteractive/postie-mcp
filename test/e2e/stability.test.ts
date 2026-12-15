import { abortAllDurableObjects } from "cloudflare:test";
import { beforeAll, expect, it } from "vitest";
import { fake, installFake } from "../fake-google";
import { msEvent, msFake } from "../fake-microsoft";
import { rpc } from "../mcp-client";
import { connect, fresh, link, renew } from "./connector";

beforeAll(installFake);

it("keeps concurrent reads isolated and recovers a failed provider without relinking", async () => {
  await fresh();
  const google = await link("calendar", "google");
  const microsoft = await link("calendar", "microsoft");
  fake.calendars[google.email] = [{ id: google.email, summary: "Google calendar", primary: true, accessRole: "owner", timeZone: "Australia/Brisbane", events: [{
    id: "google-event", status: "confirmed", summary: "Google appointment", start: { dateTime: "2026-12-16T09:00:00+10:00" }, end: { dateTime: "2026-12-16T10:00:00+10:00" },
  }] }];
  msFake.events[microsoft.email] = [msEvent({ id: "microsoft-event", subject: "Microsoft appointment", start: "2026-12-16T11:00:00+10:00", end: "2026-12-16T12:00:00+10:00", zone: "Australia/Brisbane", isOrganizer: true, organizer: microsoft.email })];
  const path = "/mcp/calendar";
  const grant = await connect(path);
  let token = grant.access_token;
  const period = { start: "2026-12-15T00:00:00+10:00", end: "2026-12-18T00:00:00+10:00" };
  async function invoke(account: string) {
    const { res, body } = await rpc(token, "tools/call", { name: "list_events", arguments: { account, ...period } }, path);
    expect(res.status).toBe(200);
    expect(body.result).toBeDefined();
    return { failed: body.result.isError === true, text: body.result.content[0].text };
  }
  async function read(account: string) {
    const result = await invoke(account);
    expect(result.failed, result.text).toBe(false);
    return JSON.parse(result.text);
  }
  const initialGoogle = await read(google.account);
  const initialMicrosoft = await read(microsoft.account);
  expect(initialGoogle.events.map((e: { id: string }) => e.id)).toEqual(["google-event"]);
  expect(initialMicrosoft.events.map((e: { id: string }) => e.id)).toEqual(["microsoft-event"]);
  const repeated = await Promise.all(Array.from({ length: 12 }, (_, i) => read(i % 2 ? microsoft.account : google.account)));
  repeated.forEach((result, i) => expect(result).toEqual(i % 2 ? initialMicrosoft : initialGoogle));

  fake.calendarDown.add(google.email);
  const failed = await invoke(google.account);
  expect(failed.failed).toBe(true);
  expect(failed.text).toMatch(/500|backend/i);
  expect(await read(microsoft.account)).toEqual(initialMicrosoft);
  const partial = await read("all");
  expect(partial.results).toEqual([expect.objectContaining({ account: microsoft.account, events: initialMicrosoft.events })]);
  expect(partial.errors).toEqual([expect.objectContaining({ account: google.account })]);

  fake.calendarDown.delete(google.email);
  expect(await read(google.account)).toEqual(initialGoogle);
  const recovered = await read("all");
  expect(recovered.errors).toEqual([]);
  expect(recovered.results.map((r: { account: string }) => r.account).sort()).toEqual([google.account, microsoft.account].sort());
  await abortAllDurableObjects();
  token = await renew(path, grant);
  expect(await read(google.account)).toEqual(initialGoogle);
  expect(await read(microsoft.account)).toEqual(initialMicrosoft);
}, 30_000);
