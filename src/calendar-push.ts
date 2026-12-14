export type CalendarHint = { provider: "google" | "microsoft"; subscription_id: string; token: string; resource_id: string | null };

const valid = (v: unknown, max: number): v is string => typeof v === "string" && v.length > 0 && v.length <= max && !/[\x00-\x1f\x7f]/.test(v);
const required = (value: unknown, max: number): string => {
  if (!valid(value, max)) throw new Error("Invalid calendar subscription parameter");
  return value;
};
const callback = (value: string): string => {
  required(value, 2048);
  const url = new URL(value);
  if (url.protocol !== "https:" || url.username || url.password || url.hash) throw new Error("Invalid calendar callback URL");
  return url.toString();
};
const expiration = (value: string): string => {
  if (!valid(value, 40) || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?Z$/.test(value) || !Number.isFinite(Date.parse(value))) throw new Error("Invalid calendar subscription expiration");
  return value;
};

export function googleCalendarWatch(a: { calendarId: string; callbackUrl: string; channelId: string; token: string; expiration: string }) {
  const id = required(a.calendarId, 512);
  if (id === "." || id === "..") throw new Error("Invalid calendar ID");
  return { method: "POST" as const, path: `/calendar/v3/calendars/${encodeURIComponent(id)}/events/watch`, body: { id: required(a.channelId, 64), type: "web_hook", address: callback(a.callbackUrl), token: required(a.token, 256), expiration: String(Date.parse(expiration(a.expiration))) } };
}

export function microsoftCalendarSubscription(a: { callbackUrl: string; clientState: string; expiration: string }) {
  return { method: "POST" as const, path: "/subscriptions", body: { changeType: "created,updated,deleted", notificationUrl: callback(a.callbackUrl), resource: "/me/events", expirationDateTime: expiration(a.expiration), clientState: required(a.clientState, 128) } };
}

export function microsoftCalendarRenewal(a: { subscriptionId: string; expiration: string }) {
  const id = required(a.subscriptionId, 256);
  if (id === "." || id === "..") throw new Error("Invalid subscription ID");
  return { method: "PATCH" as const, path: `/subscriptions/${encodeURIComponent(id)}`, body: { expirationDateTime: expiration(a.expiration) } };
}

async function boundedBody(request: Request): Promise<string | null> {
  if (!request.body) return "";
  const reader = request.body.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const part = await reader.read();
      if (part.done) break;
      size += part.value.byteLength;
      if (size > 65536) { await reader.cancel(); return null; }
      chunks.push(part.value);
    }
    const bytes = new Uint8Array(size);
    let offset = 0;
    for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.length; }
    return new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(bytes);
  } catch { return null; }
}

export async function calendarPush(request: Request, notify: (hint: CalendarHint) => Promise<boolean>): Promise<Response> {
  if (request.method !== "POST") return new Response(null, { status: 405 });
  const url = new URL(request.url);
  const challenge = url.searchParams.getAll("validationToken");
  if (challenge.length) {
    if (challenge.length !== 1 || !valid(challenge[0], 2048)) return new Response(null, { status: 400 });
    return new Response(challenge[0], { headers: { "content-type": "text/plain; charset=utf-8", "x-content-type-options": "nosniff" } });
  }
  let hints: CalendarHint[];
  if (request.headers.has("x-goog-channel-id")) {
    const id = request.headers.get("x-goog-channel-id"), token = request.headers.get("x-goog-channel-token"), resource = request.headers.get("x-goog-resource-id"), state = request.headers.get("x-goog-resource-state"), number = request.headers.get("x-goog-message-number");
    if (!valid(id, 64) || !valid(token, 256) || !valid(resource, 1024) || !["sync", "exists", "not_exists"].includes(state ?? "") || !number || !/^[1-9]\d{0,19}$/.test(number)) return new Response(null, { status: 400 });
    hints = [{ provider: "google", subscription_id: id, token, resource_id: resource }];
  } else {
    const body = await boundedBody(request);
    if (body === null) return new Response(null, { status: 413 });
    let parsed: unknown;
    try { parsed = JSON.parse(body); } catch { return new Response(null, { status: 400 }); }
    const values = (parsed as { value?: unknown })?.value;
    if (!Array.isArray(values) || values.length === 0 || values.length > 100) return new Response(null, { status: 400 });
    hints = [];
    for (const value of values) {
      if (!value || typeof value !== "object" || !valid(value.subscriptionId, 256) || !valid(value.clientState, 128) || value.encryptedContent !== undefined) return new Response(null, { status: 400 });
      hints.push({ provider: "microsoft", subscription_id: value.subscriptionId, token: value.clientState, resource_id: null });
    }
  }
  try {
    for (const hint of hints) if (!await notify(hint)) return new Response(null, { status: 403 });
  } catch { return new Response(null, { status: 503 }); }
  return new Response(null, { status: 202 });
}
