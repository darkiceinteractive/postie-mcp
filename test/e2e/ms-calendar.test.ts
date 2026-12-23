import { expect } from "vitest";
import { msEvent, msFake } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("calendar", async ({ call, account, email }) => {
  msFake.events[email] = [msEvent({ id: "invite", subject: "Invitation", start: "2026-12-17T09:00:00+10:00", end: "2026-12-17T10:00:00+10:00", zone: "Australia/Brisbane", organizer: "host@example.test", attendees: [{ email }] })];
  const period = { start: "2026-12-15T08:00:00+10:00", end: "2026-12-19T12:00:00+10:00" };
  expect((await call("list_calendars", { account })).calendars).toEqual(expect.arrayContaining([expect.objectContaining({ primary: true })]));
  expect((await call("list_events", { account, ...period })).events).toEqual(expect.arrayContaining([expect.objectContaining({ id: "invite" })]));
  expect((await call("get_event", { account, event_id: "invite" })).event.title).toBe("Invitation");
  expect((await call("find_free_time", { account, ...period, duration_minutes: 30 })).free.length).toBeGreaterThan(0);
  const event_id = (await call("create_event", { account, title: "Focus", start: "2026-12-18T09:00:00+10:00", end: "2026-12-18T10:00:00+10:00", timezone: "Australia/Brisbane" })).event.id;
  await call("update_event", { account, event_id, title: "Deep focus" });
  expect((await call("get_event", { account, event_id })).event.title).toBe("Deep focus");
  await call("respond_event", { account, event_id: "invite", response: "accept" });
  expect(msFake.events[email].find((e) => e.id === "invite")?.responseStatus?.response).toBe("accepted");
  expect((await call("delete_event", { account, event_id })).deleted).toBe(true);
  expect(msFake.events[email].some((e) => e.id === event_id)).toBe(false);
});
