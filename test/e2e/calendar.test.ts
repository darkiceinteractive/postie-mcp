import { expect } from "vitest";
import { fake } from "../fake-google";
import { journey } from "./connector";

journey("calendar", async ({ call, account, email }) => {
  fake.calendars[email] = [{ id: email, summary: "Main", primary: true, accessRole: "owner", timeZone: "Australia/Brisbane", events: [{
    id: "invite", status: "confirmed", summary: "Invitation", start: { dateTime: "2026-12-17T09:00:00+10:00" }, end: { dateTime: "2026-12-17T10:00:00+10:00" },
    organizer: { email: "host@example.test" }, attendees: [{ email, self: true, responseStatus: "needsAction" }],
  }] }];
  const period = { start: "2026-12-15T08:00:00+10:00", end: "2026-12-19T12:00:00+10:00" };
  expect((await call("list_calendars", { account })).calendars).toEqual([expect.objectContaining({ id: email })]);
  expect((await call("list_events", { account, ...period })).events).toEqual(expect.arrayContaining([expect.objectContaining({ id: "invite" })]));
  expect((await call("get_event", { account, event_id: "invite" })).event.title).toBe("Invitation");
  expect((await call("find_free_time", { account, ...period, duration_minutes: 30 })).free.length).toBeGreaterThan(0);
  const made = await call("create_event", { account, title: "Focus", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T10:00:00+10:00" });
  const event_id = made.event.id;
  expect((await call("update_event", { account, event_id, title: "Deep focus" })).event.title).toBe("Deep focus");
  expect((await call("get_event", { account, event_id })).event.title).toBe("Deep focus");
  await call("respond_event", { account, event_id: "invite", response: "accept" });
  expect(fake.calendars[email][0].events.find((e) => e.id === "invite")?.attendees?.find((a) => a.self)?.responseStatus).toBe("accepted");
  expect((await call("delete_event", { account, event_id })).deleted).toBe(true);
  expect(fake.calendars[email][0].events.some((e) => e.id === event_id)).toBe(false);
});
