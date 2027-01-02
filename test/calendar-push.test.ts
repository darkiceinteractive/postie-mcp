import { describe, expect, it, vi } from "vitest";
import { calendarPush, googleCalendarWatch, microsoftCalendarRenewal, microsoftCalendarSubscription } from "../src/calendar-push";

describe("calendar push", () => {
  it("returns the decoded Graph validation challenge as plain text", async () => {
    const notify = vi.fn();
    const result = await calendarPush(new Request("https://example.test/hooks/calendar/microsoft?validationToken=a%2Bb%3D", { method: "POST" }), notify);
    expect(result.status).toBe(200);
    expect(result.headers.get("content-type")).toContain("text/plain");
    expect(await result.text()).toBe("a+b=");
    expect(notify).not.toHaveBeenCalled();
  });
  it("passes Google identity to the subscription validator and fails closed", async () => {
    const headers = { "x-goog-channel-id": "channel", "x-goog-channel-token": "token", "x-goog-resource-id": "resource", "x-goog-resource-state": "sync", "x-goog-message-number": "1" };
    const notify = vi.fn().mockResolvedValue(false);
    expect((await calendarPush(new Request("https://example.test/hook", { method: "POST", headers }), notify)).status).toBe(403);
    expect(notify).toHaveBeenCalledWith({ provider: "google", subscription_id: "channel", token: "token", resource_id: "resource" });
    const missing = { ...headers, "x-goog-channel-token": "" };
    expect((await calendarPush(new Request("https://example.test/hook", { method: "POST", headers: missing }), notify)).status).toBe(400);
  });
  it("validates all Graph items before notifying and bounds the payload", async () => {
    const notify = vi.fn().mockResolvedValue(true);
    const post = (body: string) => new Request("https://example.test/hook", { method: "POST", body });
    expect((await calendarPush(post(JSON.stringify({ value: [{ subscriptionId: "s", clientState: "t" }, {}] })), notify)).status).toBe(400);
    expect(notify).not.toHaveBeenCalled();
    expect((await calendarPush(post(JSON.stringify({ value: [{ subscriptionId: "s", clientState: "t" }] })), notify)).status).toBe(202);
    expect(notify).toHaveBeenCalledWith({ provider: "microsoft", subscription_id: "s", token: "t", resource_id: null });
    expect((await calendarPush(post("x".repeat(65537)), notify)).status).toBe(413);
  });
  it("builds explicit provider requests and refuses non-HTTPS callbacks", () => {
    const callbackUrl = "https://example.test/hooks/calendar/google", expiration = "2026-12-15T00:00:00Z";
    expect(googleCalendarWatch({ calendarId: "cal@example.test", callbackUrl, channelId: "id", token: "token", expiration })).toMatchObject({ method: "POST", path: "/calendar/v3/calendars/cal%40example.test/events/watch", body: { id: "id", type: "web_hook" } });
    expect(microsoftCalendarSubscription({ callbackUrl, clientState: "token", expiration })).toMatchObject({ path: "/subscriptions", body: { resource: "/me/events" } });
    expect(microsoftCalendarRenewal({ subscriptionId: "id", expiration })).toMatchObject({ method: "PATCH", path: "/subscriptions/id" });
    expect(() => googleCalendarWatch({ calendarId: "x", callbackUrl: "http://example.test", channelId: "id", token: "token", expiration })).toThrow();
  });
});
