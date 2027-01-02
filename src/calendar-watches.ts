import { toB64Url } from "./crypto";
import { googleCalendarWatch, microsoftCalendarRenewal, microsoftCalendarSubscription, type CalendarHint } from "./calendar-push";
import type { GoogleApiClient } from "./google-api";
import type { GraphClient } from "./graph";
import type { Provider } from "./tools";

const LIFETIME = 24 * 60 * 60_000;
const RENEW_BEFORE = 60 * 60_000;
const RETRY = 5 * 60_000;
type Control = { binding: string; generation: string; retry_at: number };
type Watch = { remote_id: string; local_id: string; provider: string; token_hash: string; resource_id: string | null; expires: number };
type WatchInput = { id: string; accountKey?: string; provider: Provider; calendarId: string; publicUrl: string; google?: GoogleApiClient; graph?: GraphClient; active: () => boolean };
type Listener = { local_id: string; shared_id: string; generation: string };

const random = () => toB64Url(crypto.getRandomValues(new Uint8Array(32)));
async function hash(token: string): Promise<string> {
  const result = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(token));
  return [...new Uint8Array(result)].map(b => b.toString(16).padStart(2, "0")).join("");
}
function equal(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let different = 0;
  for (let i = 0; i < a.length; i++) different |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return different === 0;
}

export class CalendarWatches {
  private sql: DurableObjectStorage["sql"];
  constructor(storage: DurableObjectStorage) {
    this.sql = storage.sql;
    this.sql.exec("CREATE TABLE IF NOT EXISTS calendar_watch_controls (local_id TEXT PRIMARY KEY, binding TEXT NOT NULL, generation TEXT NOT NULL, retry_at INTEGER NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS calendar_watches (remote_id TEXT PRIMARY KEY, local_id TEXT NOT NULL, provider TEXT NOT NULL, token_hash TEXT NOT NULL, resource_id TEXT, expires INTEGER NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS calendar_watch_groups (group_key TEXT PRIMARY KEY, shared_id TEXT NOT NULL UNIQUE)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS calendar_watch_listeners (local_id TEXT PRIMARY KEY, shared_id TEXT NOT NULL, generation TEXT NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS calendar_watch_retired (remote_id TEXT PRIMARY KEY, provider TEXT NOT NULL, resource_id TEXT, expires INTEGER NOT NULL)");
  }

  remove(id: string): void {
    const listener = this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE local_id = ?", id).toArray()[0];
    if (listener) {
      this.sql.exec("DELETE FROM calendar_watch_listeners WHERE local_id = ?", id);
      if (!this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE shared_id = ?", listener.shared_id).toArray().length) {
        const rows = this.sql.exec<Watch>("SELECT * FROM calendar_watches WHERE local_id = ?", listener.shared_id).toArray();
        for (const row of rows) this.retire(row.remote_id, row.provider, row.resource_id, row.expires);
        this.sql.exec("DELETE FROM calendar_watches WHERE local_id = ?", listener.shared_id);
        this.sql.exec("DELETE FROM calendar_watch_controls WHERE local_id = ?", listener.shared_id);
        this.sql.exec("DELETE FROM calendar_watch_groups WHERE shared_id = ?", listener.shared_id);
      }
      return;
    }
    this.sql.exec("DELETE FROM calendar_watch_controls WHERE local_id = ?", id);
    this.sql.exec("DELETE FROM calendar_watches WHERE local_id = ?", id);
  }

  async accept(hint: CalendarHint): Promise<string | null> {
    return (await this.acceptAll(hint))[0] ?? null;
  }

  private retire(remote: string, provider: string, resource: string | null, expires: number): void {
    this.sql.exec("INSERT OR REPLACE INTO calendar_watch_retired (remote_id, provider, resource_id, expires) VALUES (?, ?, ?, ?)", remote, provider, resource, expires);
  }

  async acceptAll(hint: CalendarHint): Promise<string[]> {
    const row = this.sql.exec<Watch>("SELECT * FROM calendar_watches WHERE remote_id = ? AND provider = ? AND expires > ?", hint.subscription_id, hint.provider, Date.now()).toArray()[0];
    if (!row || (hint.provider === "google" && (!row.resource_id || row.resource_id !== hint.resource_id))) return [];
    const group = this.sql.exec<{ shared_id: string }>("SELECT shared_id FROM calendar_watch_groups WHERE shared_id = ?", row.local_id).toArray()[0];
    const before = group ? this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE shared_id = ?", row.local_id).toArray() : [];
    const digest = await hash(hint.token);
    if (!equal(row.token_hash, digest)) return [];
    // Removal or replacement can happen while digesting the token.
    const current = this.sql.exec<Watch>("SELECT * FROM calendar_watches WHERE remote_id = ? AND provider = ? AND expires > ?", hint.subscription_id, hint.provider, Date.now()).toArray()[0];
    if (!current || current.local_id !== row.local_id || current.token_hash !== row.token_hash || current.resource_id !== row.resource_id) return [];
    if (!group) return [current.local_id];
    const after = this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE shared_id = ?", row.local_id).toArray();
    return before.filter(x => after.some(y => y.local_id === x.local_id && y.generation === x.generation)).map(x => x.local_id);
  }

  async maintain(a: WatchInput): Promise<void> {
    if (!a.active() || (a.provider !== "google" && a.provider !== "microsoft")) return;
    if (!a.id || !a.calendarId || (a.provider === "google" ? !a.google : !a.graph)) return;
    let callbackUrl: string;
    try {
      const base = new URL(a.publicUrl);
      if (base.protocol !== "https:" || base.username || base.password || base.hash || base.search) return;
      callbackUrl = new URL(`/hooks/calendar/${a.provider}`, base).toString();
    } catch { return; }
    const now = Date.now();
    if (a.accountKey !== undefined && !a.accountKey) return;
    const binding = a.accountKey === undefined ? JSON.stringify([a.provider, a.calendarId, callbackUrl]) : JSON.stringify([a.provider, a.provider === "google" ? a.calendarId : "all-events", callbackUrl, a.accountKey]);
    let id = a.id;
    const attached = this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE local_id = ?", a.id).toArray()[0];
    if (a.accountKey !== undefined) {
      const groupKey = JSON.stringify([a.provider, a.accountKey, a.provider === "google" ? a.calendarId : "all-events"]);
      const existing = this.sql.exec<{ shared_id: string }>("SELECT shared_id FROM calendar_watch_groups WHERE group_key = ?", groupKey).toArray()[0];
      const existingControl = existing && this.sql.exec<Control>("SELECT binding, generation, retry_at FROM calendar_watch_controls WHERE local_id = ?", existing.shared_id).toArray()[0];
      if (existingControl && existingControl.binding !== binding) { if (attached) this.remove(a.id); return; }
      if (attached && attached.shared_id !== existing?.shared_id) this.remove(a.id);
      if (!attached) {
        // A legacy registration with this local ID must not survive conversion to a shared binding.
        const legacy = this.sql.exec<Watch>("SELECT * FROM calendar_watches WHERE local_id = ?", a.id).toArray();
        for (const row of legacy) this.retire(row.remote_id, row.provider, row.resource_id, row.expires);
        this.sql.exec("DELETE FROM calendar_watch_controls WHERE local_id = ?", a.id);
        this.sql.exec("DELETE FROM calendar_watches WHERE local_id = ?", a.id);
      }
      let group = this.sql.exec<{ shared_id: string }>("SELECT shared_id FROM calendar_watch_groups WHERE group_key = ?", groupKey).toArray()[0];
      if (!group) {
        group = { shared_id: `shared:${random()}` };
        this.sql.exec("INSERT INTO calendar_watch_groups (group_key, shared_id) VALUES (?, ?)", groupKey, group.shared_id);
      }
      id = group.shared_id;
      if (!this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE local_id = ?", a.id).toArray().length) this.sql.exec("INSERT INTO calendar_watch_listeners (local_id, shared_id, generation) VALUES (?, ?, ?)", a.id, id, random());
    } else if (attached) this.remove(a.id);
    let control: Control | undefined = this.sql.exec<Control>("SELECT binding, generation, retry_at FROM calendar_watch_controls WHERE local_id = ?", id).toArray()[0];
    if (control && control.binding !== binding) { this.remove(a.id); control = undefined; }
    if (!control) {
      control = { binding, generation: random(), retry_at: 0 };
      this.sql.exec("INSERT INTO calendar_watch_controls (local_id, binding, generation, retry_at) VALUES (?, ?, ?, ?)", id, binding, control.generation, 0);
    }
    this.sql.exec("DELETE FROM calendar_watches WHERE expires <= ?", now);
    this.sql.exec("DELETE FROM calendar_watch_retired WHERE expires <= ?", now);
    if (control.retry_at > now) return;
    const current = this.sql.exec<Watch>("SELECT * FROM calendar_watches WHERE local_id = ? AND provider = ? AND expires > ? ORDER BY expires DESC LIMIT 1", id, a.provider, now).toArray()[0];
    if (current && current.expires > now + RENEW_BEFORE) return;
    const generation = control.generation;
    const stillActive = () => a.active() && this.sql.exec<Control>("SELECT binding, generation, retry_at FROM calendar_watch_controls WHERE local_id = ?", id).toArray().some(x => x.generation === generation && x.binding === binding) && (a.accountKey === undefined || this.sql.exec<Listener>("SELECT * FROM calendar_watch_listeners WHERE local_id = ? AND shared_id = ?", a.id, id).toArray().length > 0);
    const target = now + LIFETIME;
    const targetIso = new Date(target).toISOString();
    // Creating a subscription may have succeeded even if its response is lost. Do not create another until its requested expiry.
    this.sql.exec("UPDATE calendar_watch_controls SET retry_at = ? WHERE local_id = ? AND generation = ?", current && a.provider === "microsoft" ? now + RETRY : target, id, generation);
    try {
      if (!stillActive()) return;
      if (a.provider === "microsoft" && current) {
        const request = microsoftCalendarRenewal({ subscriptionId: current.remote_id, expiration: targetIso });
        const response = await a.graph!.request<{ id?: unknown; expirationDateTime?: unknown }>(request.method, request.path, { body: request.body, noRetry: true });
        const expires = typeof response.expirationDateTime === "string" ? Date.parse(response.expirationDateTime) : NaN;
        if (!stillActive() || response.id !== current.remote_id || !Number.isFinite(expires) || expires <= Date.now() + RENEW_BEFORE) return;
        this.sql.exec("UPDATE calendar_watches SET expires = ? WHERE remote_id = ? AND local_id = ?", expires, current.remote_id, id);
        this.sql.exec("UPDATE calendar_watch_controls SET retry_at = 0 WHERE local_id = ? AND generation = ?", id, generation);
        return;
      }
      const token = random();
      const tokenHash = await hash(token);
      if (!stillActive()) return;
      if (a.provider === "google") {
        const channelId = crypto.randomUUID();
        const request = googleCalendarWatch({ calendarId: a.calendarId, callbackUrl, channelId, token, expiration: targetIso });
        const response = await a.google!.request<{ id?: unknown; resourceId?: unknown; expiration?: unknown }>(request.method, request.path, { body: request.body });
        const expires = Number(response.expiration);
        if (response.id !== channelId || typeof response.resourceId !== "string" || !response.resourceId || response.resourceId.length > 1024 || !Number.isSafeInteger(expires) || expires <= Date.now() + RENEW_BEFORE || expires > target) return;
        if (!stillActive()) { this.retire(channelId, a.provider, response.resourceId, expires); return; }
        this.sql.exec("INSERT INTO calendar_watches (remote_id, local_id, provider, token_hash, resource_id, expires) VALUES (?, ?, ?, ?, ?, ?)", channelId, id, a.provider, tokenHash, response.resourceId, expires);
      } else {
        const request = microsoftCalendarSubscription({ callbackUrl, clientState: token, expiration: targetIso });
        const response = await a.graph!.request<{ id?: unknown; expirationDateTime?: unknown }>(request.method, request.path, { body: request.body, noRetry: true });
        const expires = typeof response.expirationDateTime === "string" ? Date.parse(response.expirationDateTime) : NaN;
        if (typeof response.id !== "string" || !response.id || response.id.length > 256 || !Number.isFinite(expires) || expires <= Date.now() + RENEW_BEFORE || expires > target) return;
        if (!stillActive()) { this.retire(response.id, a.provider, null, expires); return; }
        this.sql.exec("INSERT INTO calendar_watches (remote_id, local_id, provider, token_hash, resource_id, expires) VALUES (?, ?, ?, ?, NULL, ?)", response.id, id, a.provider, tokenHash, expires);
      }
      this.sql.exec("UPDATE calendar_watch_controls SET retry_at = 0 WHERE local_id = ? AND generation = ?", id, generation);
    } catch {
      // Polling continues while the provider subscription is unavailable or its outcome is uncertain.
    }
  }
}
