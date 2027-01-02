// The Hub: one Durable Object (see hubStub in env.ts) that holds Postie's own state in SQLite (MCP client sign-ins are in OAUTH_KV): linked accounts, sealed refresh tokens,
// switches, the stored setup config and event subscriptions. mcp.ts and api.ts call it over RPC; tool handlers from tools.ts run inside it.
// Rule: whether a tool may run is decided only here, in gate(), from the grant AND the switches. Never move that decision to a client or the page.
import { errorClass, failRun, logToolCall, startRun, type Run, type ToolCall } from "./call-log";
import { clientsWithGrants } from "./grants";
import { installedTool, hasArea, hasService, previewBlocked } from "./features";
import { connectionReport, setupStep, statusInput } from "./discovery";
import { findPerson, personInput } from "./person-search";
import { extraSearchFolders, sendFailure } from "./outlook-tools";
import { budgetedEnv, providerFetch, PROVIDER_MAX_BYTES, type ProviderBudget, type Refusal } from "./provider-fetch";
import { DurableObject } from "cloudflare:workers";
import { decryptToken, encryptToken, fromB64, randomToken, toB64 } from "./crypto";
import { missingSecrets, ownerEmails, subrequestBudget, type Env } from "./env";
import { GoogleSlidesClient } from "./google-slides";
import {
  DROP_AFTER_FAILING_MS,
  ERR,
  EventError,
  MAX_ATTEMPTS,
  MAX_BODY_CURSOR,
  MAX_REPLAY_MS,
  REPLAY_GRACE_MS,
  MAX_SUBSCRIPTIONS,
  OVERLAP_MS,
  POLL_MS,
  MAX_SEEN,
  MAX_CARRIED,
  ROTATION_GRACE_MS,
  canonical,
  decodeCursor,
  deliver,
  encodeCursor,
  grantTtl,
  matches,
  parseArgs,
  parseCallbackUrl,
  parseName,
  parseSecret,
  subscriptionId,
  timingSafeEqual,
  webhookId,
  type AccountPos,
  type Cursor,
  type EventArgs,
  type EventName,
  type MailEvent,
} from "./events";
import { GmailClient, GmailError, gmailSearchBatchSize, ReauthRequired, TokenCache, UNREADABLE_TEXT, UnreadableToken, type Tokens } from "./gmail";
import { GoogleAuthError, revokeToken, tokenErrorText, type TokenResponse } from "./google";
import { GoogleApiClient, GoogleApiError } from "./google-api";
import { type Folders, GraphClient, GraphError } from "./graph";
import {
  MS_BASE_SCOPES,
  MS_SIGN_IN_SCOPES,
  MicrosoftAuthError,
  exchangeMicrosoftCode,
  microsoftIdentity,
  normaliseScopes,
  refreshMicrosoftToken,
  secretWarning,
  type MicrosoftClient,
  type SecretWarning,
} from "./microsoft";
import { MimeError } from "./mime";
import { PROVIDERS, mergeScopes, serviceScopes, servicesGranted, unknownProvider, type ServiceId } from "./providers";
import { googleChatRequest } from "./google-chat";
import { microsoftWorkAccount } from "./outlook-chat";
import {
  decryptConfig,
  encryptConfig,
  resolveFromRow,
  sameSecret,
  setupCodeUsable,
  validateSetup,
  type ConfigCache,
  type SetupInput,
  type SetupResult,
  type StoredRow,
} from "./setup";
import {
  AREA_BY_TOOL_NAME,
  GROUPS,
  MAX_FAN_OUT,
  TOOL_BY_NAME,
  TOOLS,
  ToolError,
  untrusted,
  type AccountSummary,
  type Group,
  type Provider,
  type ToolCtx,
  type ToolDef,
} from "./tools";
import {
  ZOHO_SCOPES,
  ZohoAuthError,
  exchangeZohoCode,
  normaliseZohoScopes,
  refreshZohoToken,
  revokeZohoToken,
  zohoDc,
  zohoFolders,
  zohoIdentity,
  type ZohoClientCredentials,
  type ZohoMeta,
} from "./zoho";
import { ZohoClient, ZohoError, zohoServiceAvailable } from "./zoho-client";
import { WORKDRIVE_ROOT_READS } from "./zoho-workdrive";
import { recentMail } from "./zoho-tools";
import { CONTACT_SCOPES } from "./contacts-tools";
import { AREAS } from "./areas";
import { WrongDestination } from "./files-tools";
import { CalendarWatches } from "./calendar-watches";
import type { CalendarHint } from "./calendar-push";
import { calendarBinding, calendarPollArgs, calendarSnapshot, decodeCalendarCursor, digest, encodeCalendarCursor } from "./calendar-events";

/**
 * Account health: usable, missing a required permission (needs_scopes), its grant is dead and it must be linked again (reauth_needed),
 * or its saved sign-in does not open with the current TOKEN_KEY (unreadable). The last is worked out and never stored, so restoring the key is enough.
 */
export type Status = StoredStatus | "unreadable";
type StoredStatus = "ok" | "needs_scopes" | "reauth_needed";

/** An account as the page and tools see it: no tokens, with its group and tool switches filled in. */
export interface AccountView {
  sub: string;
  email: string;
  provider: Provider;
  alias: string;
  chatEligible: boolean;
  isDefault: boolean;
  status: Status;
  scopes: string[];
  // True for each service (SERVICES in providers.ts) whose scopes this account has granted.
  services: Record<ServiceId, boolean>;
  groups: Record<Group, boolean>;
  tools: Record<string, boolean>;
}

/** Outcome of a live check. `error` is set when the check could not finish; the status is then unchanged. */
export interface CheckResult {
  status: Status;
  error?: string;
}

/** What callTool hands back to mcp.ts: JSON text on success, a plain message on failure. */
export interface CallResult {
  ok: boolean;
  text: string;
}

type Row = {
  sub: string;
  email: string;
  provider: Provider;
  alias: string;
  is_default: number;
  refresh_token: string;
  iv: string;
  key_version: number;
  scopes: string;
  status: StoredStatus;
  group_switches: string;
  tool_switches: string;
  created_at: number;
  photo_url: string | null;
  // JSON, Zoho only: ZohoMeta, filled when the account is linked.
  meta: string | null;
  chat_eligible: number;
};

const ALIAS_RE = /^[a-z0-9][a-z0-9._-]{0,31}$/i;
const RESERVED_ALIASES = new Set(["all", "default"]);

const baseScopesOk = (provider: Provider, scopes: string[]) => {
  const p = PROVIDERS[provider];
  return p.baseScopes.every((s) => p.hasScope(scopes, s));
};

/** Whether a Microsoft app is set up and where it came from. Carries the client id only, never the secret. */
export interface MicrosoftState {
  configured: boolean;
  // Set from MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET, so the page cannot change it.
  fromEnv: boolean;
  clientId: string;
  // Only for a saved secret with an expiry date that is near or past.
  secretWarning?: SecretWarning;
}

const MS_CLIENT_ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const MS_CLIENT_SECRET_RE = /^[\x21-\x7e]{10,200}$/;
// Date.parse alone takes 30 February and moves it to March.
const isDate = (s: string) => /^\d{4}-\d{2}-\d{2}$/.test(s) && !Number.isNaN(Date.parse(s)) && new Date(s).toISOString().startsWith(s);
// Additional data bound into the sealed client secret, so it cannot be swapped with a refresh token.
const MS_SECRET_AAD = "provider-config:microsoft";

/** Whether a Zoho app is set up and where it came from (ZOHO_CLIENT_ID and ZOHO_CLIENT_SECRET, or the page). Carries the client id only, never the secret. */
export interface ZohoState {
  configured: boolean;
  fromEnv: boolean;
  clientId: string;
}

// Zoho API console client ids are "1000." and an upper-case code.
const ZOHO_CLIENT_ID_RE = /^1000\.[A-Z0-9]{20,64}$/i;
const ZOHO_CLIENT_SECRET_RE = /^[\x21-\x7e]{10,200}$/;
const ZOHO_SECRET_AAD = "provider-config:zoho";
// A stored Zoho access token is bound to its account, as the refresh token is.
const accessTokenAad = (sub: string) => `access-token:${sub}`;

// Sign-ins that ended without a request here are looked for this often, and one that seems gone is looked at again after the shorter time.
const GRANT_CHECK_MS = 86_400_000;
const GRANT_RECHECK_MS = 10 * 60_000;
// How long KV may go on showing a grant that is gone, or not yet show a new one, with room to spare.
const KV_LAG_MS = 10 * 60_000;
const CLIENT_ENDED = "This client no longer has access. Sign in and subscribe again.";
const CALL_ENDED = "This client no longer has access. Sign in again.";
const NO_LINK = "The link was not added because reading mail is off for this account.";
// Starts the last error of a subscription that waits for something and carries on by itself.
const PAUSED = "Paused: ";
// Starts the last error of a mail subscription whose last look failed for the accounts named after it.
const UNCHECKED = "Could not check mail for: ";
const REJECTED = "The receiver rejected a message (410 or 413), which was dropped.";

const defaultGroups = (): Record<Group, boolean> =>
  Object.fromEntries(Object.entries(GROUPS).map(([g, v]) => [g, v.defaultOn])) as Record<Group, boolean>;

const fail = (text: string): CallResult => ({ ok: false, text });
const UNEXPECTED = "Unexpected error";

// Provider calls a handler may make out of `share` subrequests. One goes to a token refresh; a 401 retry costs a second
// refresh and the repeated call. The minimum budget over MAX_FAN_OUT accounts, with no retry, still leaves 2.
const callBudget = (share: number, retryOn401: boolean) => Math.max(2, share - (retryOn401 ? 3 : 1));

const SETUP_WINDOW_MS = 3600_000;
const SETUP_MAX_FAILURES = 10;
// Wrong codes are counted per caller address. The total across all addresses is capped as well, against guessing
// spread over many addresses; the cost is that a flood of wrong guesses can block setup for everyone for up to an hour.
const SETUP_MAX_FAILURES_TOTAL = 100;

/** The single Durable Object. The constructor creates missing tables and adds columns that older databases lack. */
export class Hub extends DurableObject<Env> {
  private tokens = new Map<string, TokenCache>();
  private folders = new Map<string, { value?: Folders }>();
  private checks = new Map<string, Promise<CheckResult>>();
  // Drafts being sent right now, by account and draft id.
  private sending = new Set<string>();
  private config: ConfigCache | null = null;
  // Accounts whose refresh token does not open with the current TOKEN_KEY.
  private unreadable = new Set<string>();
  // How often each client's access has ended, so that a subscribe that waits for its receiver sees it. Such a call ends with this object, so memory is enough.
  private endings = new Map<string, number>();

  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    ctx.storage.sql.exec(`
      CREATE TABLE IF NOT EXISTS accounts (
        sub TEXT PRIMARY KEY,
        email TEXT NOT NULL,
        alias TEXT NOT NULL UNIQUE COLLATE NOCASE,
        is_default INTEGER NOT NULL DEFAULT 0,
        refresh_token TEXT NOT NULL,
        iv TEXT NOT NULL,
        key_version INTEGER NOT NULL,
        scopes TEXT NOT NULL,
        status TEXT NOT NULL CHECK (status IN ('ok','needs_scopes','reauth_needed')),
        group_switches TEXT NOT NULL,
        tool_switches TEXT NOT NULL,
        created_at INTEGER NOT NULL
      )`);
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS setup_config (id INTEGER PRIMARY KEY CHECK (id = 1), salt TEXT NOT NULL, iv TEXT NOT NULL, ciphertext TEXT NOT NULL)");
    // setup_failures is the old table; setup_attempts replaced it and also records the caller address.
    ctx.storage.sql.exec("DROP TABLE IF EXISTS setup_failures");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS setup_attempts (at INTEGER NOT NULL, ip TEXT NOT NULL)");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS setup_meta (k TEXT PRIMARY KEY, v TEXT NOT NULL)");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS provider_config (provider TEXT PRIMARY KEY, client_id TEXT NOT NULL, secret TEXT NOT NULL, iv TEXT NOT NULL, key_version INTEGER NOT NULL)");
    // Columns added after the first release, applied to databases created before them.
    const providerCols = ctx.storage.sql.exec<{ name: string }>("PRAGMA table_info(provider_config)").toArray();
    if (!providerCols.some((c) => c.name === "secret_expires")) ctx.storage.sql.exec("ALTER TABLE provider_config ADD COLUMN secret_expires TEXT");
    const cols = ctx.storage.sql.exec<{ name: string }>("PRAGMA table_info(accounts)").toArray();
    if (!cols.some((c) => c.name === "provider")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN provider TEXT NOT NULL DEFAULT 'google'");
    if (!cols.some((c) => c.name === "photo_url")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN photo_url TEXT");
    if (!cols.some((c) => c.name === "meta")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN meta TEXT");
    // Zoho access tokens, sealed, kept until they expire: Zoho mints only 10 in 10 minutes, and this object's memory is lost when it is evicted.
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS access_tokens (sub TEXT PRIMARY KEY, token TEXT, iv TEXT, key_version INTEGER, expires INTEGER)");
    if (!cols.some((c) => c.name === "chat_eligible")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN chat_eligible INTEGER NOT NULL DEFAULT 0");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS photos (sub TEXT PRIMARY KEY, type TEXT NOT NULL, data BLOB, fetched_at INTEGER NOT NULL)");
    ctx.storage.sql.exec(
      "CREATE TABLE IF NOT EXISTS event_subs (id TEXT PRIMARY KEY, principal TEXT NOT NULL, url TEXT NOT NULL, name TEXT NOT NULL, args TEXT NOT NULL, secret TEXT NOT NULL, iv TEXT NOT NULL, key_version INTEGER NOT NULL, prev_secret TEXT, prev_iv TEXT, prev_key_version INTEGER, prev_until INTEGER, refresh_before INTEGER, cursor TEXT NOT NULL, next_cursor TEXT, pending TEXT NOT NULL, active INTEGER NOT NULL, last_delivery_at INTEGER, last_error TEXT, failed_since INTEGER, created_at INTEGER NOT NULL)",
    );
    const subCols = ctx.storage.sql.exec<{ name: string }>("PRAGMA table_info(event_subs)").toArray();
    if (!subCols.some(c => c.name === "mail_binding")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN mail_binding TEXT");
    // The MCP client that set the subscription up, null on rows from before it was kept, and whether that client's access has ended.
    if (!subCols.some(c => c.name === "client_id")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN client_id TEXT");
    if (!subCols.some(c => c.name === "revoked")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN revoked INTEGER NOT NULL DEFAULT 0");
    // Since when there has been nothing to deliver, for DROP_AFTER_FAILING_MS, and the accounts whose mail could not be looked at.
    if (!subCols.some(c => c.name === "stopped_at")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN stopped_at INTEGER");
    if (!subCols.some(c => c.name === "unchecked")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN unchecked TEXT");
    if (!subCols.some(c => c.name === "paused")) ctx.storage.sql.exec("ALTER TABLE event_subs ADD COLUMN paused TEXT");
    // Grants that were given up. A request that was under way, or KV that has not caught up, may still carry one of their tokens.
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS ended_grants (id TEXT PRIMARY KEY, at INTEGER NOT NULL)");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS event_verified (principal TEXT NOT NULL, url TEXT NOT NULL, at INTEGER NOT NULL, PRIMARY KEY (principal, url))");
    // Drafts that were sent but could not be deleted, so they are not sent again.
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS sent_drafts (sub TEXT NOT NULL, draft_id TEXT NOT NULL, PRIMARY KEY (sub, draft_id))");
    // A new TOKEN_KEY always comes with a restart, so one look at start is enough, and every status is right from the first call.
    void ctx.blockConcurrencyWhile(async () => {
      const { TOKEN_KEY } = await this.live();
      await Promise.all(this.rows().map((r) => this.refreshTokenOf(r, TOKEN_KEY).catch(() => {})));
    });
  }

  // Opens an account's stored refresh token, and notes whether it could be opened.
  private async refreshTokenOf(r: Row, tokenKey: string | undefined): Promise<string> {
    try {
      const token = await decryptToken(tokenKey, { ciphertext: r.refresh_token, iv: r.iv, keyVersion: r.key_version }, r.sub);
      this.unreadable.delete(r.sub);
      return token;
    } catch {
      // A link that landed meanwhile stored a token that can be opened.
      if (this.row(r.sub)?.iv === r.iv) this.unreadable.add(r.sub);
      throw new UnreadableToken();
    }
  }

  /** The sealed setup config row, or null. The Worker reads it too (setup.ts resolveEnv). */
  setupRow(): StoredRow | null {
    return this.ctx.storage.sql.exec<{ salt: string; iv: string; ciphertext: string }>("SELECT salt, iv, ciphertext FROM setup_config WHERE id = 1").toArray()[0] ?? null;
  }

  // The four secrets from env, filled in from the stored setup where env lacks them.
  private async live(): Promise<Env> {
    if (!missingSecrets(this.env).length || !this.env.SETUP_CODE) return this.env;
    const resolved = await resolveFromRow(this.env, this.setupRow(), this.config);
    this.config = resolved.cache;
    return resolved.env;
  }

  /** Records that an owner has signed in. From then on the setup code alone cannot change a working setup (see saveSetup). */
  markClaimed(): void {
    this.ctx.storage.sql.exec("INSERT OR IGNORE INTO setup_meta (k, v) VALUES ('claimed', '1')");
  }

  private claimed(): boolean {
    return this.ctx.storage.sql.exec("SELECT 1 FROM setup_meta WHERE k = 'claimed'").toArray().length > 0;
  }

  // `signedIn` is the Worker's verdict on the request's owner session, and `sessionEmail` the address in it.
  async saveSetup(input: SetupInput, signedIn: boolean, ip = "", sessionEmail?: string): Promise<SetupResult> {
    const code = this.env.SETUP_CODE;
    if (!code || !setupCodeUsable(this.env) || !missingSecrets(this.env).length) return { error: "setup_unavailable", status: 404 };
    const now = Date.now();
    const sql = this.ctx.storage.sql;
    sql.exec("DELETE FROM setup_attempts WHERE at <= ?", now - SETUP_WINDOW_MS);
    const counts = sql.exec<{ total: number; mine: number }>("SELECT COUNT(*) AS total, COALESCE(SUM(ip = ?), 0) AS mine FROM setup_attempts", ip).one();
    if (counts.mine >= SETUP_MAX_FAILURES || counts.total >= SETUP_MAX_FAILURES_TOTAL) return { error: "too_many_attempts", status: 429 };
    // Counted before the first await, so a burst of parallel guesses cannot all pass the check above.
    const attempt = sql.exec<{ id: number }>("INSERT INTO setup_attempts (at, ip) VALUES (?, ?) RETURNING rowid AS id", now, ip).one().id;
    if (!(await sameSecret(input.code, code))) return { error: "bad_code", status: 403 };
    // A correct code removes its own attempt, so only wrong guesses count towards the limits.
    sql.exec("DELETE FROM setup_attempts WHERE rowid = ?", attempt);
    // Once an owner has signed in, the code alone may not change a working setup. A setup nobody
    // can sign in to (for example after SETUP_CODE changed) is open to the code holder again.
    const working = this.claimed() && !missingSecrets(await this.live()).length;
    if (working && !signedIn) return { error: "sign_in_required", status: 401 };
    const checked = validateSetup(input);
    if ("error" in checked) return { error: checked.error, status: 400 };
    // A mistyped list would end this session, and the setup code alone could not put it right.
    if (working && sessionEmail && !this.env.OWNER_EMAILS && !checked.cfg.ownerEmails.split(",").includes(sessionEmail)) return { error: "owner_not_listed", status: 400 };
    const row = this.setupRow();
    const stored = row ? await decryptConfig(code, row) : null;
    // With no TOKEN_KEY in env, one is generated once and kept inside the sealed config. If the stored row cannot be
    // opened (for example SETUP_CODE changed), a new key is made and everything sealed with the old one is lost.
    let tokenKey: string | undefined;
    let rekeyed = false;
    if (!this.env.TOKEN_KEY) {
      tokenKey = stored?.tokenKey;
      if (!tokenKey) {
        tokenKey = toB64(crypto.getRandomValues(new Uint8Array(32)));
        rekeyed = true;
      }
    }
    const sealed = await encryptConfig(code, { ...checked.cfg, ...(tokenKey ? { tokenKey } : {}) });
    this.ctx.storage.sql.exec("INSERT OR REPLACE INTO setup_config (id, salt, iv, ciphertext) VALUES (1, ?, ?, ?)", sealed.salt, sealed.iv, sealed.ciphertext);
    // Stored refresh tokens and the Microsoft client secret were sealed with a key that is gone.
    if (rekeyed) {
      this.ctx.storage.sql.exec("UPDATE accounts SET status = 'reauth_needed'");
      this.ctx.storage.sql.exec("DELETE FROM provider_config");
      this.ctx.storage.sql.exec("DELETE FROM access_tokens");
      // Webhook signing secrets were sealed with the old key too, so those subscriptions cannot sign; clients subscribe again.
      this.ctx.storage.sql.exec("DELETE FROM event_subs");
    }
    this.config = null;
    this.tokens.clear();
    return { ok: true };
  }

  private rows(): Row[] {
    return this.ctx.storage.sql.exec<Row>("SELECT * FROM accounts ORDER BY is_default DESC, alias").toArray();
  }

  private row(sub: string): Row | undefined {
    return this.ctx.storage.sql.exec<Row>("SELECT * FROM accounts WHERE sub = ?", sub).toArray()[0];
  }

  private view(r: Row): AccountView {
    const scopes = r.scopes.split(" ").filter(Boolean);
    return {
      sub: r.sub,
      email: r.email,
      provider: r.provider,
      alias: r.alias,
      chatEligible: r.chat_eligible === 1,
      isDefault: r.is_default === 1,
      status: r.status !== "reauth_needed" && this.unreadable.has(r.sub) ? "unreadable" : r.status,
      scopes,
      services: servicesGranted(r.provider, scopes),
      groups: { ...defaultGroups(), ...JSON.parse(r.group_switches) },
      tools: JSON.parse(r.tool_switches),
    };
  }

  private toolOn(a: AccountView, def: ToolDef): boolean {
    return a.groups[def.group] && (a.tools[def.name] ?? true);
  }

  private gate(a: AccountView, def: ToolDef, args?: unknown, baseUrl?: string): string | null {
    if (!installedTool(this.env, def)) return "This feature is not installed.";
    if (previewBlocked(this.env, def)) return "Delivery, sharing and calendar changes are disabled in the local preview.";
    if (a.status === "reauth_needed") return "the account must be linked again (reauth_needed)";
    if (a.status === "unreadable") return UNREADABLE_TEXT;
    const p = PROVIDERS[a.provider];
    const area = AREA_BY_TOOL_NAME.get(def.name);
    if (!area?.scopes[a.provider]?.length || !p.handlerFor(def)) return `${def.name} is not available for ${p.label} accounts`;
    if (def.chat && a.provider !== "zoho" && !a.chatEligible) return "Chat is unavailable until a supported work or school account is linked again";
    if (area.eligible && !area.eligible(a)) return `${area.label} is unavailable for this account's data centre`;
    if (!this.toolOn(a, def)) {
      const reason = a.groups[def.group] ? `its ${def.name} checkbox is unticked` : `the ${GROUPS[def.group].label} switch is off`;
      return `${def.name} is switched off for this account (${reason}). Check the switches for ${a.alias} on the Postie accounts page${baseUrl ? ` at ${baseUrl}/` : ""}. Changes apply on the next call without reconnecting.`;
    }
    const scope = p.scopeFor(def);
    for (const need of [scope, def.additionalScope]) {
      if (need && !p.hasScope(a.scopes, need)) return `${p.label} has not granted ${need} for this account (needs_scopes); link it again and allow it`;
    }
    // A scope granted for a sibling area must not enable tools the accounts page marks as ungranted.
    if (!area.included && !a.services[area.id] && scope &&
        AREAS.some(other => other !== area && p.hasScope(other.scopes[a.provider], scope))) {
      return `${p.label} has not granted the full ${area.label} area for this account (needs_scopes). Request ${area.label} on the Postie accounts page.`;
    }
    if (def.requiredScopes) {
      const variants = args === undefined ? [{ kind: "chat", space_id: "chat:x" }, { kind: "channel", space_id: "channel:x:y" }] : [args];
      const requirements = variants.map((v) => def.requiredScopes!(a.provider, v));
      if (!requirements.some((scopes) => scopes.every((scope) => p.hasScope(a.scopes, scope)))) {
        const missing = requirements[0].find((scope) => !p.hasScope(a.scopes, scope));
        return `${p.label} has not granted ${missing} for this account (needs_scopes); link it again and allow it`;
      }
    }
    return null;
  }

  // The Microsoft app's client id and secret: env wins, else the values the owner saved on the page.
  private async microsoftClient(env: Env): Promise<MicrosoftClient | null> {
    if (env.MICROSOFT_CLIENT_ID && env.MICROSOFT_CLIENT_SECRET) return { clientId: env.MICROSOFT_CLIENT_ID, clientSecret: env.MICROSOFT_CLIENT_SECRET, fromEnv: true };
    const row = this.ctx.storage.sql.exec<{ client_id: string; secret: string; iv: string; key_version: number }>("SELECT * FROM provider_config WHERE provider = 'microsoft'").toArray()[0];
    if (!row) return null;
    try {
      return { clientId: row.client_id, clientSecret: await decryptToken(env.TOKEN_KEY, { ciphertext: row.secret, iv: row.iv, keyVersion: row.key_version }, MS_SECRET_AAD) };
    } catch {
      return null;
    }
  }

  async microsoftState(): Promise<MicrosoftState> {
    const env = await this.live();
    const fromEnv = !!(env.MICROSOFT_CLIENT_ID && env.MICROSOFT_CLIENT_SECRET);
    const client = await this.microsoftClient(env);
    const row = client && !fromEnv ? this.ctx.storage.sql.exec<{ secret_expires: string | null }>("SELECT secret_expires FROM provider_config WHERE provider = 'microsoft'").toArray()[0] : undefined;
    const warning = secretWarning(row?.secret_expires ?? null, Date.now());
    return { configured: !!client, fromEnv, clientId: client?.clientId ?? "", ...(warning ? { secretWarning: warning } : {}) };
  }

  /** `secretExpires` is the secret's last day as YYYY-MM-DD, or empty when the owner gave none. */
  async saveMicrosoftClient(clientId: string, clientSecret: string, secretExpires = ""): Promise<{ ok: true } | { error: string }> {
    const env = await this.live();
    if (env.MICROSOFT_CLIENT_ID && env.MICROSOFT_CLIENT_SECRET) return { error: "set_in_env" };
    const id = clientId.trim();
    const secret = clientSecret.trim();
    if (!MS_CLIENT_ID_RE.test(id)) return { error: "bad_client_id" };
    if (!MS_CLIENT_SECRET_RE.test(secret)) return { error: "bad_client_secret" };
    const expires = secretExpires.trim() || null;
    if (expires && (!isDate(expires) || secretWarning(expires, Date.now())?.state === "expired")) return { error: "bad_secret_expires" };
    const sealed = await encryptToken(env.TOKEN_KEY, secret, MS_SECRET_AAD);
    this.ctx.storage.sql.exec("INSERT OR REPLACE INTO provider_config (provider, client_id, secret, iv, key_version, secret_expires) VALUES ('microsoft', ?, ?, ?, ?, ?)", id, sealed.ciphertext, sealed.iv, sealed.keyVersion, expires);
    // Cached access tokens were issued to the old client; refresh with the new one.
    for (const r of this.rows()) if (r.provider === "microsoft") this.tokens.delete(r.sub);
    // A picture that could not be fetched with the old secret was stored as "no photo" for a day.
    this.ctx.storage.sql.exec("DELETE FROM photos WHERE data IS NULL AND sub IN (SELECT sub FROM accounts WHERE provider = 'microsoft')");
    return { ok: true };
  }

  // The code is exchanged here so the client secret never leaves the Durable Object.
  // `expectSub` is set when the link adds services to an existing account: a different mailbox is then refused and nothing is stored.
  async linkMicrosoft(code: string, redirectUri: string, scopes: string[], expectSub?: string): Promise<{ account: AccountView } | { error: string }> {
    const env = await this.live();
    const client = await this.microsoftClient(env);
    if (!client) return { error: "microsoft_not_set_up" };
    try {
      const tokens = await exchangeMicrosoftCode(env, client, code, redirectUri, scopes);
      const identity = await microsoftIdentity(env, tokens.access_token);
      if (expectSub && identity.sub !== expectSub) return { error: "wrong_account" };
      const account = await this.storeAccount({
        sub: identity.sub,
        email: identity.email,
        refreshToken: tokens.refresh_token,
        scopes: normaliseScopes(tokens.scope),
        provider: "microsoft",
        chatEligible: microsoftWorkAccount(tokens.id_token),
      }, !!expectSub);
      if (!account) return { error: "account_not_found" };
      this.folders.delete(identity.sub);
      return { account };
    } catch (e) {
      if (e instanceof MicrosoftAuthError) return { error: e.code };
      console.error("microsoft link failure", errorClass(e));
      return { error: "failed" };
    }
  }

  // The Zoho app's client id and secret: env wins, else the values the owner saved on the page.
  private async zohoClient(env: Env): Promise<ZohoClientCredentials | null> {
    if (env.ZOHO_CLIENT_ID && env.ZOHO_CLIENT_SECRET) return { clientId: env.ZOHO_CLIENT_ID, clientSecret: env.ZOHO_CLIENT_SECRET };
    const row = this.ctx.storage.sql.exec<{ client_id: string; secret: string; iv: string; key_version: number }>("SELECT * FROM provider_config WHERE provider = 'zoho'").toArray()[0];
    if (!row) return null;
    try {
      return { clientId: row.client_id, clientSecret: await decryptToken(env.TOKEN_KEY, { ciphertext: row.secret, iv: row.iv, keyVersion: row.key_version }, ZOHO_SECRET_AAD) };
    } catch {
      return null;
    }
  }

  async zohoState(): Promise<ZohoState> {
    const env = await this.live();
    const fromEnv = !!(env.ZOHO_CLIENT_ID && env.ZOHO_CLIENT_SECRET);
    const client = await this.zohoClient(env);
    return { configured: !!client, fromEnv, clientId: client?.clientId ?? "" };
  }

  async saveZohoClient(clientId: string, clientSecret: string): Promise<{ ok: true } | { error: string }> {
    const env = await this.live();
    if (env.ZOHO_CLIENT_ID && env.ZOHO_CLIENT_SECRET) return { error: "set_in_env" };
    const id = clientId.trim();
    const secret = clientSecret.trim();
    if (!ZOHO_CLIENT_ID_RE.test(id)) return { error: "bad_client_id" };
    if (!ZOHO_CLIENT_SECRET_RE.test(secret)) return { error: "bad_client_secret" };
    const sealed = await encryptToken(env.TOKEN_KEY, secret, ZOHO_SECRET_AAD);
    this.ctx.storage.sql.exec("INSERT OR REPLACE INTO provider_config (provider, client_id, secret, iv, key_version) VALUES ('zoho', ?, ?, ?, ?)", id, sealed.ciphertext, sealed.iv, sealed.keyVersion);
    // Access tokens, cached or stored, were issued to the old client; refresh with the new one.
    this.ctx.storage.sql.exec("DELETE FROM access_tokens WHERE sub IN (SELECT sub FROM accounts WHERE provider = 'zoho')");
    for (const r of this.rows()) if (r.provider === "zoho") this.tokens.delete(r.sub);
    return { ok: true };
  }

  // As linkMicrosoft. `location` is the callback's data centre; the callback's accounts-server is never used, so no host comes from the query.
  // `scopes` are those asked for, used only when Zoho's token answer does not list the granted ones.
  async linkZoho(code: string, redirectUri: string, scopes: string[], location: string, expectSub?: string): Promise<{ account: AccountView } | { error: string }> {
    const dc = zohoDc(location);
    if (!dc) return { error: "zoho_dc_unsupported" };
    const env = await this.live();
    const client = await this.zohoClient(env);
    if (!client) return { error: "zoho_not_set_up" };
    try {
      const tokens = await exchangeZohoCode(env, client, dc, code, redirectUri);
      const identity = await zohoIdentity(env, dc, tokens.access_token);
      if (expectSub && identity.sub !== expectSub) return { error: "wrong_account" };
      const folders = await zohoFolders(env, dc, tokens.access_token, identity.accountId);
      const account = await this.storeAccount({
        sub: identity.sub,
        email: identity.email,
        refreshToken: tokens.refresh_token,
        scopes: tokens.scope ? normaliseZohoScopes(tokens.scope) : scopes,
        provider: "zoho",
        chatEligible: zohoServiceAvailable(dc, "cliq"),
        meta: { dc, accountId: identity.accountId, folders },
      }, !!expectSub);
      if (!account) return { error: "account_not_found" };
      // The token from the exchange is kept, so the first tool call does not spend one of Zoho's token mints.
      await this.saveAccessToken(env, identity.sub, tokens, () => !!this.row(identity.sub));
      return { account };
    } catch (e) {
      if (e instanceof ZohoAuthError) return { error: e.code };
      console.error("zoho link failure", errorClass(e));
      return { error: "failed" };
    }
  }

  // The stored Zoho mailbox details. A row without them cannot be used until it is linked again.
  private zohoMeta(r: Row): ZohoMeta {
    let meta: Partial<ZohoMeta> | null = null;
    try {
      meta = r.meta ? (JSON.parse(r.meta) as Partial<ZohoMeta>) : null;
    } catch {
      meta = null;
    }
    const dc = zohoDc(meta?.dc);
    const f = meta?.folders;
    if (!dc || !meta?.accountId || !f?.inbox || !f.drafts || !f.sent || !f.spam || !f.trash) throw new ToolError("This Zoho account has no stored mailbox details; link it again");
    return { dc, accountId: meta.accountId, folders: f };
  }

  // Seals and stores a Zoho access token until it expires, if it is still wanted by then. A failed save only costs a token mint later, so it never throws.
  private async saveAccessToken(env: Env, sub: string, t: TokenResponse, wanted: () => boolean): Promise<void> {
    try {
      const sealed = await encryptToken(env.TOKEN_KEY, t.access_token, accessTokenAad(sub));
      if (!wanted()) return;
      this.ctx.storage.sql.exec(
        "INSERT OR REPLACE INTO access_tokens (sub, token, iv, key_version, expires) VALUES (?,?,?,?,?)",
        sub, sealed.ciphertext, sealed.iv, sealed.keyVersion, Date.now() + t.expires_in * 1000,
      );
    } catch (e) {
      console.error("could not store an access token", errorClass(e));
    }
  }

  // The stored access token while it has over two minutes left (TokenCache treats the last minute as expired), else null.
  private async storedAccessToken(env: Env, sub: string): Promise<TokenResponse | null> {
    const row = this.ctx.storage.sql.exec<{ token: string; iv: string; key_version: number; expires: number }>("SELECT token, iv, key_version, expires FROM access_tokens WHERE sub = ?", sub).toArray()[0];
    const left = row ? row.expires - Date.now() : 0;
    if (!row || left <= 120_000) return null;
    try {
      return { access_token: await decryptToken(env.TOKEN_KEY, { ciphertext: row.token, iv: row.iv, keyVersion: row.key_version }, accessTokenAad(sub)), expires_in: Math.floor(left / 1000) };
    } catch {
      return null;
    }
  }

  listAccounts(): AccountView[] {
    return this.rows().map((r) => this.view(r));
  }

  /**
   * For a link that adds services to an existing account: its address (the login hint) and the scopes to ask for,
   * which are every scope it already holds plus the services' scopes, so the new grant drops none.
   * Null when there is no such account for this provider.
   */
  linkScopes(sub: string, provider: Provider, services: ServiceId[]): { sub: string; email: string; scopes: string[] } | null {
    const r = this.row(sub);
    if (!r || r.provider !== provider) return null;
    const account = this.view(r);
    // A relink can establish Chat eligibility. Only the Zoho region is fixed for an existing account.
    const eligible = services.filter(id => hasService(this.env, id) && (provider !== "zoho" || AREAS.find(area => area.id === id)?.eligible?.(account) !== false));
    return { sub: r.sub, email: r.email, scopes: mergeScopes(account.scopes, serviceScopes(provider, eligible)) };
  }

  /** Creates or updates an account by its provider `sub`. A new account needs a refresh token (throws without one); an existing one keeps its stored token if none is given. */
  async upsertAccount(input: AccountInput): Promise<AccountView> {
    return (await this.storeAccount(input))!;
  }

  /** As upsertAccount, but for a link that adds permissions to an existing account: null, with nothing stored, when that account is gone. */
  async updateAccount(input: AccountInput): Promise<AccountView | null> {
    return this.storeAccount(input, true);
  }

  private async storeAccount(input: AccountInput, mustExist = false): Promise<AccountView | null> {
    const provider: Provider = input.provider ?? "google";
    const { TOKEN_KEY } = await this.live();
    const sealed = input.refreshToken ? await encryptToken(TOKEN_KEY, input.refreshToken, input.sub) : null;
    // Nothing below awaits, so no removal, other link or tool call can land between these reads and writes.
    const existing = this.row(input.sub);
    if (!existing && mustExist) return null;
    const scopesOk = !hasArea(this.env, "mail") || baseScopesOk(provider, input.scopes);
    // Without a new refresh token the stored one is unchanged, so a dead one stays dead.
    const status: StoredStatus = existing?.status === "reauth_needed" && !input.refreshToken ? "reauth_needed" : scopesOk ? "ok" : "needs_scopes";
    const scopes = input.scopes.join(" ");
    if (!existing && !sealed) throw new Error(`${PROVIDERS[provider].label} returned no refresh token`);
    this.tokens.delete(input.sub);
    if (sealed) this.unreadable.delete(input.sub);
    this.ctx.storage.sql.exec("DELETE FROM photos WHERE sub = ?", input.sub);
    this.ctx.storage.sql.exec("DELETE FROM access_tokens WHERE sub = ?", input.sub);
    if (existing) {
      this.ctx.storage.sql.exec(
        `UPDATE accounts SET email = ?, scopes = ?, status = ?${sealed ? ", refresh_token = ?, iv = ?, key_version = ?" : ""} WHERE sub = ?`,
        ...[input.email, scopes, status, ...(sealed ? [sealed.ciphertext, sealed.iv, sealed.keyVersion] : []), input.sub],
      );
    } else if (sealed) {
      const first = this.rows().length === 0;
      this.ctx.storage.sql.exec(
        "INSERT INTO accounts (sub,email,alias,is_default,refresh_token,iv,key_version,scopes,status,group_switches,tool_switches,created_at,provider) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
        input.sub, input.email, this.freeAlias(input.email), first ? 1 : 0, sealed.ciphertext, sealed.iv, sealed.keyVersion,
        scopes, status, JSON.stringify(defaultGroups()), "{}", Date.now(), provider,
      );
    }
    if (input.photoUrl) this.ctx.storage.sql.exec("UPDATE accounts SET photo_url = ? WHERE sub = ?", input.photoUrl, input.sub);
    if (input.meta) this.ctx.storage.sql.exec("UPDATE accounts SET meta = ? WHERE sub = ?", JSON.stringify(input.meta), input.sub);
    if (input.chatEligible !== undefined) this.ctx.storage.sql.exec("UPDATE accounts SET chat_eligible = ? WHERE sub = ?", input.chatEligible ? 1 : 0, input.sub);
    return this.view(this.row(input.sub)!);
  }

  private freeAlias(email: string): string {
    const base = (email.split("@")[0].toLowerCase().replace(/[^a-z0-9._-]/g, "").slice(0, 28) || "account").replace(/^[^a-z0-9]+/, "") || "account";
    let alias = RESERVED_ALIASES.has(base) ? `${base}-1` : base;
    for (let n = 2; this.ctx.storage.sql.exec("SELECT 1 FROM accounts WHERE alias = ?", alias).toArray().length; n++) alias = `${base}-${n}`;
    return alias;
  }

  // Expected user errors are returned, not thrown: an exception crossing the Durable Object RPC
  // boundary is logged by the runtime as uncaught even when the caller handles it.
  setAlias(sub: string, alias: string): { account: AccountView } | { error: string } {
    if (!ALIAS_RE.test(alias) || RESERVED_ALIASES.has(alias.toLowerCase())) return { error: "Alias must be 1-32 letters, digits, dots, dashes or underscores, and not 'all' or 'default'" };
    if (!this.row(sub)) return { error: "No such account" };
    const clash = this.ctx.storage.sql.exec<{ sub: string }>("SELECT sub FROM accounts WHERE alias = ? AND sub != ?", alias, sub).toArray();
    if (clash.length) return { error: "Alias already in use" };
    this.ctx.storage.sql.exec("UPDATE accounts SET alias = ? WHERE sub = ?", alias, sub);
    return { account: this.view(this.row(sub)!) };
  }

  setDefault(sub: string): { ok: true } | { error: string } {
    if (!this.row(sub)) return { error: "No such account" };
    this.ctx.storage.sql.exec("UPDATE accounts SET is_default = (sub = ?)", sub);
    return { ok: true };
  }

  /** Turns a whole group or one tool on or off for an account. An unknown account, group or tool is an error, returned as in setAlias. Takes effect through gate(). */
  setSwitch(sub: string, target: { group: Group } | { tool: string }, on: boolean): AccountView | { error: string } {
    const r = this.row(sub);
    if (!r) return { error: "No such account" };
    if ("group" in target) {
      if (!Object.hasOwn(GROUPS, target.group)) return { error: "Unknown group" };
      const groups = { ...JSON.parse(r.group_switches), [target.group]: on };
      this.ctx.storage.sql.exec("UPDATE accounts SET group_switches = ? WHERE sub = ?", JSON.stringify(groups), sub);
    } else {
      if (!TOOL_BY_NAME.has(target.tool)) return { error: "Unknown tool" };
      const tools = { ...JSON.parse(r.tool_switches), [target.tool]: on };
      this.ctx.storage.sql.exec("UPDATE accounts SET tool_switches = ? WHERE sub = ?", JSON.stringify(tools), sub);
    }
    return this.view(this.row(sub)!);
  }

  /**
   * Deletes an account and its cached photo, then revokes its token. `revoked` is whether Google or Zoho accepted the revocation; it is always
   * false for Microsoft. If no default is left, the first alias takes over. The provider can take 30 seconds to answer, so everything here is
   * done before asking it: tools stop at once, and a default chosen or an account linked meanwhile stands.
   */
  async removeAccount(sub: string): Promise<{ revoked: boolean } | { error: string }> {
    const r = this.row(sub);
    if (!r) return { error: "No such account" };
    this.tokens.delete(sub);
    this.folders.delete(sub);
    this.unreadable.delete(sub);
    this.ctx.storage.sql.exec("DELETE FROM accounts WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("DELETE FROM access_tokens WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("DELETE FROM photos WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("DELETE FROM sent_drafts WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("UPDATE accounts SET is_default = 1 WHERE sub = (SELECT sub FROM accounts ORDER BY alias LIMIT 1) AND NOT EXISTS (SELECT 1 FROM accounts WHERE is_default = 1)");
    let revoked = false;
    switch (r.provider) {
      case "google":
        try {
          const env = await this.live();
          revoked = await revokeToken(env, await decryptToken(env.TOKEN_KEY, { ciphertext: r.refresh_token, iv: r.iv, keyVersion: r.key_version }, r.sub));
        } catch {
          revoked = false;
        }
        break;
      case "microsoft":
        // Microsoft has no endpoint for an app to revoke one refresh token; the owner removes the app's access in their account.
        break;
      case "zoho":
        try {
          const env = await this.live();
          revoked = await revokeZohoToken(env, this.zohoMeta(r).dc, await decryptToken(env.TOKEN_KEY, { ciphertext: r.refresh_token, iv: r.iv, keyVersion: r.key_version }, r.sub));
        } catch {
          revoked = false;
        }
        break;
      default:
        unknownProvider(r.provider);
    }
    return { revoked };
  }

  /** Tools at least one account can use right now. Discovery is independent of this snapshot. */
  listEnabledTools(): string[] {
    return this.enabledFor(this.listAccounts());
  }

  accountState() {
    const accounts = this.listAccounts();
    return { accounts, enabled: this.enabledFor(accounts) };
  }

  private enabledFor(accounts: AccountView[]): string[] {
    return TOOLS.filter(t => installedTool(this.env, t)).filter((t) => (t.noAccount ? accounts.length === 0 || accounts.some((a) => this.toolOn(a, t)) : accounts.some((a) => this.gate(a, t) === null))).map((t) => t.name);
  }

  private markReauth(sub: string) {
    this.ctx.storage.sql.exec("UPDATE accounts SET status = 'reauth_needed' WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("DELETE FROM access_tokens WHERE sub = ?", sub);
    this.tokens.delete(sub);
  }

  // After a refused call: takes the permission the provider says is missing off the account, so its area asks for that
  // permission and the rest keeps working. Returns true when it did. `needs` are the scopes the call relied on.
  // The token's own scope list decides, as Graph also answers 403 for one refused item. Without a list, only an
  // answer that names the permission as the cause counts, and it does not say which one: `needs` starts with the tool's own
  // scope, which other tools share, so it is taken off only when the call relied on nothing more.
  // Throws ReauthRequired when the grant turns out to be dead.
  private async dropRefusedScopes(r: Row, refusal: Refusal, needs: (string | null | undefined)[]): Promise<boolean> {
    if (!refusal.scope && !(refusal.forbidden && r.provider === "microsoft")) return false;
    // A link that landed meanwhile has a token cache of its own, and this refusal says nothing about its permissions.
    const relinked = () => this.tokens.get(r.sub) !== refusal.grant;
    if (relinked()) return false;
    const p = PROVIDERS[r.provider];
    const wanted = needs.filter((n): n is string => !!n);
    let carried: string[] = [];
    try {
      await refusal.permitted?.();
      carried = normaliseScopes((await this.tokenCache(r, await this.live()).get()).scope);
    } catch (e) {
      if (e instanceof ReauthRequired) throw e;
      // No token, so no list.
    }
    const cur = this.row(r.sub);
    // Another refused call may have changed the list already.
    if (!cur || relinked() || cur.scopes !== r.scopes) return false;
    const held = cur.scopes.split(" ").filter(Boolean);
    let refused: string[] = [];
    if (carried.length) refused = wanted.filter((n) => !p.hasScope(carried, n));
    else if (refusal.scope) {
      const base = held.filter((s) => p.hasScope([s], wanted[0]));
      const extra = wanted.filter((n) => !p.hasScope(base, n));
      refused = extra.length ? extra : wanted.slice(0, 1);
    }
    const kept = held.filter((s) => !refused.some((n) => p.hasScope([s], n)));
    if (kept.length === held.length) return false;
    const status: StoredStatus = cur.status === "ok" && hasArea(this.env, "mail") && !baseScopesOk(r.provider, kept) ? "needs_scopes" : cur.status;
    this.ctx.storage.sql.exec("UPDATE accounts SET scopes = ?, status = ? WHERE sub = ?", kept.join(" "), status, r.sub);
    return true;
  }

  // What a failed call says about the account: the error when the grant is dead, which its token cache has already marked, else whether a permission was taken off.
  private async afterRefusal(r: Row, error: unknown, refusal: Refusal, needs: (string | null | undefined)[]): Promise<ReauthRequired | boolean> {
    try {
      if (error instanceof ReauthRequired) throw error;
      return await this.dropRefusedScopes(r, refusal, needs);
    } catch (e) {
      if (!(e instanceof ReauthRequired)) throw e;
      return e;
    }
  }

  private tokenCache(r: Row, env: Env): TokenCache {
    let cache = this.tokens.get(r.sub);
    if (!cache) {
      const stored = async () => {
        const cur = this.row(r.sub);
        if (!cur) throw new ToolError("Account was removed");
        return this.refreshTokenOf(cur, env.TOKEN_KEY);
      };
      // Linking again or removing the account drops its cache, so an answer for the old grant that arrives later must not be stored.
      const current = () => this.tokens.get(r.sub) === cache;
      // A failed save must not throw away the access token just issued; the old refresh token stays usable for a while.
      const onRotate = async (refreshToken: string) => {
        try {
          const sealed = await encryptToken(env.TOKEN_KEY, refreshToken, r.sub);
          if (!current()) return;
          this.ctx.storage.sql.exec("UPDATE accounts SET refresh_token = ?, iv = ?, key_version = ? WHERE sub = ?", sealed.ciphertext, sealed.iv, sealed.keyVersion, r.sub);
        } catch (e) {
          console.error("could not store a rotated refresh token", errorClass(e));
        }
      };
      cache = new TokenCache(env, stored, {
        issue: this.issuer(r, current),
        onRotate,
        onReject: () => { if (current()) this.ctx.storage.sql.exec("DELETE FROM access_tokens WHERE sub = ?", r.sub); },
        onDead: () => { if (current()) this.markReauth(r.sub); },
      });
      this.tokens.set(r.sub, cache);
    }
    return cache;
  }

  // How an access token is issued from the stored refresh token. Undefined means Google's token endpoint, TokenCache's default.
  private issuer(r: Row, current: () => boolean): ((refreshToken: string, env: Env) => Promise<TokenResponse>) | undefined {
    switch (r.provider) {
      case "google":
        return undefined;
      case "microsoft":
        return async (refreshToken: string, env: Env) => {
          const client = await this.microsoftClient(env);
          if (!client) throw new ToolError("The Microsoft app is not set up on this server");
          const cur = this.row(r.sub);
          const granted = normaliseScopes(cur?.scopes).filter((s) => !MS_SIGN_IN_SCOPES.includes(s.toLowerCase()) && s.toLowerCase() !== "profile");
          return refreshMicrosoftToken(env, client, refreshToken, granted.length ? granted : MS_BASE_SCOPES);
        };
      case "zoho": {
        // The first token a new cache asks for may be the stored one. Any later ask is a real refresh: the cached token
        // expired or was refused, and the stored one is the same token.
        let fromStore = true;
        return async (refreshToken: string, env: Env) => {
          const cur = this.row(r.sub);
          if (!cur) throw new ToolError("Account was removed");
          const meta = this.zohoMeta(cur);
          if (fromStore) {
            fromStore = false;
            const kept = await this.storedAccessToken(env, r.sub);
            if (kept) return kept;
          }
          const client = await this.zohoClient(env);
          if (!client) throw new ToolError("The Zoho app is not set up on this server");
          const issued = await refreshZohoToken(env, client, meta.dc, refreshToken);
          await this.saveAccessToken(env, r.sub, issued, current);
          return issued;
        };
      }
      default:
        return unknownProvider(r.provider);
    }
  }

  // The environment and token cache for one account's requests. A token refused with 401 is dropped even when the caller does not retry.
  // The cache makes its own requests and is shared by all calls, so whether this call may still ask for a token is checked here.
  private access(r: Row, env: Env, bytes?: ProviderBudget, refusal?: Refusal): [Env, Tokens] {
    const cache = this.tokenCache(r, env);
    if (refusal) refusal.grant ??= cache;
    const tokens: Tokens = {
      get: async (rejected) => {
        await refusal?.permitted?.();
        return cache.get(rejected, refusal?.run && budgetedEnv(env, undefined, { forbidden: false, scope: false, run: refusal.run }));
      },
      reject: (token) => cache.reject(token),
    };
    return [budgetedEnv(env, bytes, refusal, tokens.reject), tokens];
  }

  private clientFor(r: Row, env: Env, retryOn401 = true, bytes?: ProviderBudget, refusal?: Refusal): GmailClient {
    return new GmailClient(...this.access(r, env, bytes, refusal), retryOn401);
  }

  private graphFor(r: Row, env: Env, retryOn401 = true, bytes?: ProviderBudget, refusal?: Refusal): GraphClient {
    let folders = this.folders.get(r.sub);
    if (!folders) this.folders.set(r.sub, (folders = {}));
    return new GraphClient(...this.access(r, env, bytes, refusal), folders, retryOn401);
  }

  private zohoFor(r: Row, env: Env, retryOn401 = true, bytes?: ProviderBudget, refusal?: Refusal): ZohoClient {
    return new ZohoClient(...this.access(r, env, bytes, refusal), this.zohoMeta(r), retryOn401, r.sub);
  }

  // The API clients a handler gets for one account.
  private apiClients(r: Row, env: Env, retryOn401: boolean, bytes?: ProviderBudget, refusal?: Refusal): Pick<ToolCtx, "gmail" | "google" | "graph" | "zoho" | "slides"> {
    switch (r.provider) {
      case "google":
        return { gmail: this.clientFor(r, env, retryOn401, bytes, refusal), google: new GoogleApiClient(...this.access(r, env, bytes, refusal), retryOn401), graph: undefined, slides: new GoogleSlidesClient(...this.access(r, env, bytes, refusal)) };
      case "microsoft": {
        // A Microsoft account gets a Gmail client that throws if a handler touches it.
        const none = new Proxy({}, { get: () => { throw new ToolError("This tool needs a Google account"); } }) as GmailClient;
        return { gmail: none, google: undefined, graph: this.graphFor(r, env, retryOn401, bytes, refusal) };
      }
      case "zoho": {
        const none = new Proxy({}, { get: () => { throw new ToolError("This tool needs a Google account"); } }) as GmailClient;
        return { gmail: none, graph: undefined, zoho: this.zohoFor(r, env, retryOn401, bytes, refusal) };
      }
      default:
        return unknownProvider(r.provider);
    }
  }

  private resolve(ref: string): Row | undefined {
    const all = this.rows();
    const q = ref.toLowerCase();
    if (q === "default") return all.find((r) => r.is_default === 1);
    const alias = all.find((r) => r.alias.toLowerCase() === q);
    if (alias) return alias;
    // Two providers can share an address. Changing the default must never break a tie.
    const matches = all.filter((r) => r.email.toLowerCase() === q);
    return matches.length === 1 ? matches[0] : undefined;
  }

  // Why a call that began with this account may no longer use it, or null. An account that was removed and linked again is a new one,
  // though its address is the same. Its created_at tells, as a new refresh token, a new permission and a rename all leave that alone.
  private withdrawn(r: Row, def: ToolDef, args?: unknown, baseUrl?: string, signedIn = () => true): string | null {
    if (!signedIn()) return CALL_ENDED;
    const cur = this.row(r.sub);
    if (cur?.created_at !== r.created_at) return "Account was removed";
    const now = this.view(cur);
    const closed = this.gate(now, def, args, baseUrl);
    return closed && `Refused for ${now.alias}: ${closed}`;
  }

  // Runs a tool on one account, and notes for the log how that went.
  private async runOn(call: ToolCall, r: Row, def: ToolDef, args: unknown, baseUrl: string, retryOn401?: boolean, share?: number, bytes?: ProviderBudget, signedIn?: () => boolean): Promise<unknown> {
    const run = startRun(call, r.provider);
    try {
      return await this.runHandler(run, r, def, args, baseUrl, retryOn401, share, bytes, signedIn);
    } catch (e) {
      failRun(run, e);
      throw e;
    }
  }

  // `share` is the subrequests this account may use: the whole budget for one account, an equal part of it in a fan-out.
  private async runHandler(run: Run, r: Row, def: ToolDef, args: unknown, baseUrl: string, retryOn401 = true, share = subrequestBudget(this.env), bytes?: ProviderBudget, signedIn = () => true): Promise<unknown> {
    // Checked on every call, so a switch or grant change applies even to a tool the client already has registered.
    const view = this.view(r);
    const reason = this.gate(view, def, args, baseUrl);
    if (reason) throw new ToolError(`Refused for ${r.alias}: ${reason}`);
    if (r.provider === "zoho" && def.readOnly && AREA_BY_TOOL_NAME.get(def.name)?.id !== "mail") {
      bytes ??= { remaining: PROVIDER_MAX_BYTES };
    }
    const env = await this.live();
    const asked = args;
    let withdrawn: ToolError | undefined;
    // Whether the change reaches other people, and whether it goes into a folder they can see. Undefined until it has been looked up.
    let people: boolean | undefined;
    let shared: boolean | undefined;
    const needsInvite = `${def.name} needs the ${GROUPS.invite.label} switch, which is off for this account`;
    const needsShare = `that folder is shared with other people or owned by someone else, so ${def.name} needs the ${GROUPS.share.label} switch, which is off for this account`;
    const mailOff = (a: AccountView) => this.gate(a, TOOL_BY_NAME.get("get_thread")!) !== null;
    const refusal: Refusal = {
      forbidden: false,
      scope: false,
      run,
      permitted: (change, url) => {
        const stop = (why: string) => { throw (withdrawn ??= new ToolError(why)); };
        const why = this.withdrawn(r, def, asked, baseUrl, signedIn);
        if (why) return stop(why);
        const now = this.view(this.row(r.sub)!);
        const closed = (change && people && !now.groups.invite ? needsInvite : null)
          ?? (change && shared && !now.groups.share ? needsShare : null);
        if (closed) return stop(`Refused for ${now.alias}: ${closed}`);
        // Only this read is refused: the task is made without the link, and the handler passes the reason on.
        if (def.name === "create_task" && url && /\/me\/messages\//.test(url.pathname) && mailOff(now)) throw new ToolError(NO_LINK);
        if (change && def.withAttendees && people === undefined && !now.groups.invite) return def.withAttendees(ctx, asked).then((yes) => { people = yes; });
      },
    };
    const ctx: ToolCtx = {
      ...this.apiClients(r, env, retryOn401, bytes, refusal),
      provider: r.provider,
      alias: r.alias,
      email: r.email,
      accounts: [],
      baseUrl,
      callBudget: callBudget(share, retryOn401),
      capabilities: Object.fromEntries((def.optionalMsScopes ?? []).map((scope) => [scope, PROVIDERS[r.provider].hasScope(view.scopes, scope)])),
      chatRequest: r.provider === "google" && def.chat ? googleChatRequest(...this.access(r, env, undefined, refusal)) : undefined,
    };
    try {
      // A change that would notify other people also needs the Invites group. The row only reports whether people are involved
      // (it may read the stored event to find out); the decision is made here. The read is skipped when Invites is on.
      if (def.withAttendees && !view.groups.invite && (people = await def.withAttendees(ctx, args))) throw new ToolError(`Refused for ${r.alias}: ${needsInvite}`);
      // Filing into a folder other people can see gives them the file, so it also needs the Share group. The folder is read
      // even when Share is on, because the same read refuses a trashed one. Then a folder that cannot be read is left to the provider to judge.
      if (def.intoShared) {
        shared = await def.intoShared(ctx, args).catch((e) => {
          if (!view.groups.share || e instanceof WrongDestination || withdrawn) throw e;
          return true;
        });
        if (shared && !view.groups.share) throw new ToolError(`Refused for ${r.alias}: ${needsShare}`);
      }
      // Optional reads can be refused independently of the main operation. Never change shared fan-out input.
      let note: string | undefined;
      const input = args as Record<string, unknown>;
      if (def.name === "create_task" && (r.provider === "microsoft" || r.provider === "zoho") && input.link_message_id && mailOff(view)) {
        args = { ...input, link_message_id: undefined };
        note = NO_LINK;
      }
      if (def.name === "search_contacts" && input.include_suggested) {
        let scope: string | undefined;
        switch (r.provider) {
          case "google": scope = CONTACT_SCOPES.google.other; break;
          case "microsoft": scope = CONTACT_SCOPES.microsoft.people; break;
          case "zoho": break; // The saved contacts handler explains its search limits.
          default: unknownProvider(r.provider);
        }
        if (scope && !PROVIDERS[r.provider].hasScope(view.scopes, scope)) {
          args = { ...input, include_suggested: false };
          note = `Suggested contacts were skipped: this account has not granted ${scope}. Add the account again with Contacts ticked`;
        }
      }
      const run = () => PROVIDERS[r.provider].handlerFor(def)!(ctx, args);
      let result: unknown;
      if (def.name === "send_draft") {
        switch (r.provider) {
          case "google":
            // Google's send is one call, so with the token in hand a failure below is about the send itself.
            await this.access(r, env, undefined, refusal)[1].get();
            result = await run().catch((e) => {
              throw sendFailure(e);
            });
            break;
          // These read the draft first, so their handlers mark a failure of the send call themselves.
          case "microsoft":
          case "zoho":
            result = await run();
            break;
          default:
            unknownProvider(r.provider);
        }
      } else result = await run();
      // A read that carried on with what it had is not answered either. A change that was made is still reported.
      if (withdrawn && def.readOnly) throw withdrawn;
      if (!note || !result || typeof result !== "object") return result;
      return { ...result, note: ["note" in result && result.note, note].filter(Boolean).join(" ") };
    } catch (e) {
      if (withdrawn) throw refusal.changes ? this.stoppedPartWay(withdrawn, e) : withdrawn;
      const needs = [PROVIDERS[r.provider].scopeFor(def), def.additionalScope, ...(def.requiredScopes?.(r.provider, asked) ?? [])];
      const outcome = await this.afterRefusal(r, e, refusal, needs);
      if (outcome instanceof ReauthRequired) {
        if (this.row(r.sub)?.status !== "reauth_needed") throw new ToolError(`${r.alias}: the account's sign-in changed during this call. Try again.`);
        throw new ToolError(`${r.alias}: ${outcome.message} (status reauth_needed)`, { cause: outcome });
      }
      if (outcome) throw new ToolError(`${this.describe(e)} (needs_scopes). Allow this permission on the Postie accounts page.`, { cause: e });
      throw e;
    }
  }

  // For a call that was stopped after a change had gone out. The handler's own error may say how far it got, and often ends with the refusal.
  private stoppedPartWay(withdrawn: ToolError, e: unknown): ToolError {
    const known = e === withdrawn ? "" : this.describe(e).replace(withdrawn.message, "").replace(/[\s:.]*$/, ". ");
    return new ToolError(`${known}The change may have been made in part.${known ? "" : " Check it before trying again."} The rest was stopped: ${withdrawn.message}`, { cause: e });
  }

  /**
   * One send of a draft at a time, for every provider: a repeated call must not send a second mail. The draft is marked
   * before the first await. Zoho has no send for a draft, so one that was sent and left in Drafts is remembered as well.
   */
  private async sendOnce(sub: string, draftId: string, send: () => Promise<unknown>): Promise<unknown> {
    const key = `${sub}\n${draftId}`;
    if (this.sending.has(key)) throw new ToolError("This draft is already being sent. Wait, then check Sent before trying again.");
    if (this.ctx.storage.sql.exec("SELECT 1 FROM sent_drafts WHERE sub = ? AND draft_id = ?", sub, draftId).toArray().length)
      throw new ToolError("This draft was already sent but could not be deleted. Check Sent, then delete the draft.");
    this.sending.add(key);
    try {
      const result = (await send()) as { draft_deleted?: boolean };
      if (result.draft_deleted === false) this.ctx.storage.sql.exec("INSERT OR IGNORE INTO sent_drafts (sub, draft_id) VALUES (?, ?)", sub, draftId);
      return result;
    } finally {
      this.sending.delete(key);
    }
  }

  private async discover(name: string, args: unknown, baseUrl: string, signedIn: () => boolean, call: ToolCall): Promise<CallResult> {
    const invalid = (text: string) => {
      call.error = "invalid_arguments";
      return fail(text);
    };
    const listing = TOOL_BY_NAME.get("list_accounts")!;
    const visible = this.listAccounts().filter(a => this.toolOn(a, listing));
    if (name === "postie_status") {
      const input = statusInput.safeParse(args ?? {});
      if (!input.success) return invalid("Invalid status filter.");
      const env = await this.live();
      const [microsoft, zoho] = await Promise.all([this.microsoftState(), this.zohoState()]);
      const current = this.listAccounts().filter(a => this.toolOn(a, listing));
      const report = connectionReport(env, baseUrl, input.data, current, (a, def) => this.gate(a, def), {
        google: !!(env.GOOGLE_CLIENT_ID && env.GOOGLE_CLIENT_SECRET), microsoft: microsoft.configured, zoho: zoho.configured,
      }, { microsoft: microsoft.secretWarning?.text });
      return { ok: true, text: JSON.stringify(report) };
    }
    const parsed = personInput.safeParse(args);
    if (!parsed.success) return invalid("Use a plain name and, optionally, an exact email, account alias, area and calendar window.");
    const allowedTools = new Set(["search_contacts", "search", "list_events", "search_files"]);
    const lookup = (tool: string, alias: string) => {
      const def = TOOL_BY_NAME.get(tool);
      const saved = visible.find(a => a.alias === alias);
      const row = saved && this.row(saved.sub);
      if (!allowedTools.has(tool) || !def?.readOnly || !row || !saved || row.alias !== alias ||
          row.email !== saved.email || row.provider !== saved.provider) return;
      const current = this.view(row);
      if (this.toolOn(current, listing) && !this.gate(current, def)) return { row, def };
    };
    const used = new Map<string, () => boolean>();
    const current = () => signedIn() && [...used.values()].every(valid => valid());
    // All stages share one request and decoded-byte budget. Reserve a token refresh per account.
    const budget: ProviderBudget = { remaining: PROVIDER_MAX_BYTES, calls: Math.max(0, subrequestBudget(this.env) - 7), allowed: current };
    // Contact search reads further folders while it has calls, so all accounts together get about a third when other areas follow.
    // Under 3 calls an account could list its folders but read none, so only the main folder is read.
    const searched = parsed.data.account === "all" ? Math.max(1, Math.min(visible.length, 5)) : 1;
    const contactCalls = Math.floor(budget.calls! / (searched * (parsed.data.area === "contacts" ? 1 : 3)));
    const contactShare = Math.min(10, Math.max(3, contactCalls + 1));
    const contactLimits = { budgeted: true, mainFolderOnly: contactCalls < 3 };
    try {
      const result = await findPerson(parsed.data, async (tool, input) => {
        const alias = String(input.account);
        const target = lookup(tool, alias);
        if (!target || !current()) return fail("Unavailable");
        const checked = target.def.input.safeParse(input);
        if (!checked.success) return fail("Invalid search");
        used.set(tool + ":" + alias, () => !!lookup(tool, alias));
        const contacts = tool === "search_contacts";
        const full = contacts ? contactShare : 10;
        const share = Math.min(full, budget.calls ?? 0);
        try {
          const value = await this.runOn(call, target.row, target.def, contacts ? { ...(checked.data as object), ...contactLimits } : checked.data, baseUrl, false, share, budget, signedIn);
          return { ok: true, text: JSON.stringify(value) };
        } catch (e) {
          // A search given less than its share stops itself, and one that runs dry on the way is stopped by the shared budget.
          if (e instanceof ToolError && (share < full || budget.calls! <= 0 || budget.remaining <= 0)) return { ...fail(e.message), unsearched: true };
          throw e;
        }
      }, (tool, alias) => !!lookup(tool, alias), visible.map(a => a.alias), (tool, alias) => {
        const saved = visible.find(a => a.alias === alias);
        const row = saved && this.row(saved.sub);
        const def = TOOL_BY_NAME.get(tool);
        if (!row || row.alias !== alias || !def || !this.toolOn(this.view(row), listing)) return;
        return setupStep(this.env, baseUrl, AREA_BY_TOOL_NAME.get(tool)!.id, this.gate(this.view(row), def));
      });
      if (!current()) return fail("Access changed during this read. Check postie_status and retry.");
      return { ok: true, text: JSON.stringify(result) };
    } catch (e) {
      call.error = errorClass(e);
      return fail("Could not complete this search. Use a calendar window of at most 31 days.");
    }
  }

  // Whether the client of a call that starts now still has access, to ask at any later moment of that call.
  private signedInFromHere(principal?: string, clientId?: string | null): () => boolean {
    const client = principal && clientId && canonical([principal.toLowerCase(), clientId]);
    const endings = client && this.endings.get(client);
    return () => !client || this.endings.get(client) === endings;
  }

  /** Entry point for every tool call from mcp.ts, and the place where each is logged. Failures come back as { ok: false } with a message, not as exceptions. */
  async callTool(name: string, args: unknown, baseUrl: string, principal?: string, clientId?: string): Promise<CallResult> {
    const started = Date.now();
    const call: ToolCall = { runs: [] };
    const result = await this.runTool(name, args, baseUrl, this.signedInFromHere(principal, clientId), call).catch((e) => {
      call.error = errorClass(e);
      return fail(this.describe(e));
    });
    logToolCall(name, started, result.ok, call);
    return result;
  }

  private async runTool(name: string, args: unknown, baseUrl: string, signedIn: () => boolean, call: ToolCall): Promise<CallResult> {
    if (name === "postie_status" || name === "find_person") return this.discover(name, args, baseUrl, signedIn, call);
    const def = TOOL_BY_NAME.get(name);
    if (!def || !installedTool(this.env, def)) {
      call.error = "unknown_tool";
      return fail(`Unknown tool: ${name}`);
    }
    const parsed = def.input.safeParse(args ?? {});
    if (!parsed.success) {
      call.error = "invalid_arguments";
      return fail(`Invalid arguments: ${parsed.error.issues.map((i) => `${i.path.join(".") || "input"}: ${i.message}`).join("; ")}`);
    }
    const input = parsed.data as { account?: string | string[] };
    if (def.name === "check_new_mail") {
      const found = await this.checkNewMail(def, parsed.data as unknown as NewMailInput, baseUrl, signedIn, call);
      return signedIn() ? found : fail(CALL_ENDED);
    }
    if (def.noAccount) {
      const accounts = this.listAccounts();
      const enabled = accounts.filter((a) => this.toolOn(a, def));
      if (accounts.length > 0 && !enabled.length) return fail(`${name} is switched off for every account. Check the Postie accounts page at ${baseUrl}/. Changes apply on the next call without reconnecting.`);
      const summaries: AccountSummary[] = name === "list_accounts" ? enabled.map(({ alias, email, provider, isDefault, status }) => ({ alias, email, provider, isDefault, status, ...(status === "unreadable" ? { problem: UNREADABLE_TEXT } : {}) })) : [];
      const none = new Proxy({}, { get: () => { throw new ToolError("This tool has no account"); } }) as GmailClient;
      return { ok: true, text: JSON.stringify(await def.handler({ gmail: none, provider: "google", alias: "", email: "", accounts: summaries, baseUrl }, input)) };
    }
    const noMatch = (account?: string) => fail(`No account matches "${account}" uniquely. Call list_accounts and use an alias.`);
    if (Array.isArray(input.account)) {
      const named = new Map<string, Row>();
      for (const account of input.account) {
        const r = this.resolve(account);
        if (!r) return noMatch(account);
        named.set(r.sub, r);
      }
      return { ok: true, text: JSON.stringify(await this.fanOut(def, input, baseUrl, signedIn, call, [...named.values()])) };
    }
    if (input.account?.toLowerCase() === "all") {
      if (!def.allowAll) return fail(`${name} does not accept account "all"`);
      return { ok: true, text: JSON.stringify(await this.fanOut(def, input, baseUrl, signedIn, call)) };
    }
    const r = this.resolve(input.account ?? "");
    if (!r) return noMatch(input.account);
    const run = () => this.runOn(call, r, def, input, baseUrl, !def.chat, undefined, undefined, signedIn);
    const result = def.name === "send_draft" ? this.sendOnce(r.sub, (input as { draft_id: string }).draft_id, run) : run();
    return { ok: true, text: JSON.stringify(await result) };
  }

  private describe(e: unknown): string {
    if (e instanceof DOMException && e.name === "TimeoutError") return "Provider timed out. Check the outcome of any change before retrying.";
    if (e instanceof ToolError || e instanceof MimeError) return e.message;
    if (e instanceof GmailError) return `Gmail API error ${e.status}: ${e.message}`;
    if (e instanceof GoogleApiError) return `Google API error ${e.status}: ${e.message}`;
    if (e instanceof GraphError) return `Microsoft Graph error ${e.status}: ${e.message}`;
    if (e instanceof GoogleAuthError) return tokenErrorText(e);
    if (e instanceof MicrosoftAuthError) return e.message;
    // ZohoError text already reads "Zoho Mail <status>: ...".
    if (e instanceof ZohoError || e instanceof ZohoAuthError) return e.message;
    return UNEXPECTED;
  }

  // The account's own picture, fetched once and kept: a week when there is one, a day when there is none.
  async accountPhoto(sub: string): Promise<{ type: string; bytes: ArrayBuffer } | null> {
    if (this.env.DEMO_MODE === "1") return null;
    const r = this.row(sub);
    if (!r) return null;
    const cached = this.ctx.storage.sql.exec<{ type: string; data: ArrayBuffer | null; fetched_at: number }>("SELECT type, data, fetched_at FROM photos WHERE sub = ?", sub).toArray()[0];
    if (cached && Date.now() - cached.fetched_at < (cached.data ? 7 : 1) * 86_400_000) return cached.data ? { type: cached.type, bytes: cached.data } : null;
    let photo: { type: string; bytes: ArrayBuffer } | null = null;
    try {
      switch (r.provider) {
        case "microsoft": {
          const g = this.graphFor(r, await this.live(), false);
          // Personal accounts may not offer sized photos, so fall back to the stored one.
          photo = await g
            .request<{ type: string; bytes: ArrayBuffer }>("GET", "photos/96x96/$value", { binary: true })
            .catch((e) => (e instanceof GraphError && e.status !== 401 ? g.request<{ type: string; bytes: ArrayBuffer }>("GET", "photo/$value", { binary: true }) : Promise.reject(e)));
          break;
        }
        case "google":
          if (r.photo_url) {
            // Google picture URLs end in a size suffix; swap it for 96 pixels square.
            const res = await providerFetch(this.env, r.photo_url.replace(/=s\d+(-c)?$/, "") + "=s96-c", { redirect: "manual" });
            if (res.ok) photo = { type: res.headers.get("content-type") ?? "", bytes: await res.arrayBuffer() };
            else await res.body?.cancel();
          }
          break;
        case "zoho":
          // No picture is fetched for Zoho accounts.
          break;
        default:
          unknownProvider(r.provider);
      }
    } catch (e) {
      if (e instanceof ReauthRequired) return null;
      photo = null;
    }
    // The account may have been removed during the fetch, and nothing of it is kept.
    if (!this.row(sub)) return null;
    // Only small raster images are kept; anything else is stored as "no photo".
    if (photo && (!/^image\/(jpeg|png|gif|webp)$/.test(photo.type) || photo.bytes.byteLength > 256_000)) photo = null;
    this.ctx.storage.sql.exec(
      "INSERT INTO photos (sub, type, data, fetched_at) VALUES (?,?,?,?) ON CONFLICT(sub) DO UPDATE SET type = excluded.type, data = excluded.data, fetched_at = excluded.fetched_at",
      sub, photo?.type ?? "", photo?.bytes ?? null, Date.now(),
    );
    return photo;
  }

  /** Asks the provider whether the stored grant still works. Concurrent checks of one account share a single request. Returns null for an unknown account, and never returns mailbox data. */
  async checkAccount(sub: string): Promise<CheckResult | null> {
    if (!this.row(sub)) return null;
    const running = this.checks.get(sub);
    if (running) return running;
    const check = this.runCheck(sub).finally(() => this.checks.delete(sub));
    this.checks.set(sub, check);
    return check;
  }

  private async runCheck(sub: string): Promise<CheckResult> {
    const r = this.row(sub)!;
    const refusal: Refusal = { forbidden: false, scope: false };
    const status = () => this.view(this.row(sub) ?? r).status;
    try {
      const env = await this.live();
      switch (r.provider) {
        case "microsoft":
          await this.graphFor(r, env, true, undefined, refusal).request("GET", "mailFolders/inbox", { query: { $select: "id" } });
          break;
        case "google":
          await this.clientFor(r, env, true, undefined, refusal).request("GET", "profile");
          break;
        case "zoho":
          await this.zohoFor(r, env, true, undefined, refusal).request("mail", "GET", "/accounts");
          break;
        default:
          unknownProvider(r.provider);
      }
    } catch (e) {
      const need = r.provider === "zoho" ? ZOHO_SCOPES.accounts : PROVIDERS[r.provider].scopeFor(TOOL_BY_NAME.get("search")!);
      const outcome = await this.afterRefusal(r, e, refusal, [need]);
      if (outcome) return { status: status() };
      const error =
        e instanceof GmailError ? `Gmail answered ${e.status}`
        : e instanceof GraphError && e.status === 404 ? "This Microsoft account has no mailbox"
        : e instanceof GraphError ? `Microsoft Graph answered ${e.status}`
        : e instanceof ZohoError ? `Zoho Mail answered ${e.status}`
        : e instanceof GoogleAuthError ? tokenErrorText(e)
        : e instanceof MicrosoftAuthError || e instanceof ZohoAuthError ? e.message
        : e instanceof ToolError ? e.message
        : `Could not reach ${PROVIDERS[r.provider].label}`;
      return { status: status(), error };
    }
    // The request worked, so a reauth_needed account is usable again; its status is recomputed from the granted scopes.
    const cur = this.row(sub) ?? r;
    if (cur.status === "reauth_needed") {
      const usable: StoredStatus = !hasArea(this.env, "mail") || baseScopesOk(cur.provider, cur.scopes.split(" ")) ? "ok" : "needs_scopes";
      this.ctx.storage.sql.exec("UPDATE accounts SET status = ? WHERE sub = ?", usable, sub);
      return { status: usable };
    }
    return { status: cur.status };
  }

  // Runs a tool on every allowed account for account "all", or on the accounts in a list. Accounts that fail gate() or exceed MAX_FAN_OUT
  // are listed in `errors`, not hidden. A tool with `combine` lists them in `not_checked`, apart from the accounts that failed.
  private async fanOut(def: ToolDef, input: unknown, baseUrl: string, signedIn: () => boolean, call: ToolCall, rows = this.rows()) {
    const results: unknown[] = [];
    const errors: { account: string; error: string }[] = [];
    const notChecked: typeof errors = def.combine ? [] : errors;
    const eligible: Row[] = [];
    for (const r of rows) {
      const reason = this.gate(this.view(r), def, input, baseUrl);
      if (reason) notChecked.push({ account: r.alias, error: reason });
      else if (eligible.length < MAX_FAN_OUT) eligible.push(r);
      else notChecked.push({ account: r.alias, error: `skipped: fan-out is capped at ${MAX_FAN_OUT} accounts` });
    }
    if (!eligible.length) throw new ToolError(this.noEligibleAccount(def, notChecked, baseUrl));
    let args = input;
    let limit: number | undefined;
    let fitNote: string | undefined;
    const asked = (input as { max_results?: number }).max_results;
    // Reserve a refresh and the provider requests needed for one cold read.
    const shares = new Map<string, number>();
    let available = subrequestBudget(this.env);
    if (def.name === "list_folder" && !(input as { folder_id?: string }).folder_id && eligible.some((r) => r.provider === "zoho")) {
      // Drive and OneDrive read one page. Divide the rest among roots that can finish WorkDrive discovery.
      const roots = eligible.filter((r) => r.provider === "zoho");
      for (const row of eligible) {
        if (row.provider === "zoho") continue;
        shares.set(row.sub, 2);
        available -= 2;
      }
      const fit = Math.floor(available / (1 + WORKDRIVE_ROOT_READS));
      for (const row of roots.slice(fit)) {
        eligible.splice(eligible.indexOf(row), 1);
        errors.push({ account: row.alias, error: "Skipped to stay within the request budget. List this account by name." });
      }
    }
    if (def.name === "search" && eligible.some((r) => r.provider === "microsoft")) {
      const search = input as { query: string; include_spam_trash: boolean };
      let extra = false;
      try { extra = extraSearchFolders(search.query, search.include_spam_trash); }
      catch (e) { if (!(e instanceof ToolError)) throw e; } // Let the handler report an invalid Outlook query per account.
      if (extra) {
        const outlook = eligible.filter((r) => r.provider === "microsoft");
        const reserve = 3 * (eligible.length - outlook.length);
        for (const row of outlook) {
          if (available - reserve >= 5) {
            shares.set(row.sub, 5);
            available -= 5;
          } else {
            eligible.splice(eligible.indexOf(row), 1);
            errors.push({ account: row.alias, error: "Skipped to stay within the request budget. Search this account by name." });
          }
        }
      }
    }
    if (def.budgeted && typeof asked === "number" && eligible.length > 0) {
      // Search reserves one token and one list request, then one request per batch of Gmail summaries.
      const batchSize = def.name === "search" ? gmailSearchBatchSize(this.env) : 1;
      const cap = eligible.some((r) => r.provider === "google")
        ? Math.max(1, Math.floor(available / (eligible.length - shares.size)) - 2) * batchSize : asked;
      if (cap < asked) {
        limit = cap;
        args = { ...(input as object), max_results: cap };
      }
    }
    // A 401 retry costs subrequests the account's share does not cover, so fan-out never retries.
    const share = Math.floor(available / Math.max(1, eligible.length - shares.size));
    if (def.fitBudget && eligible.length > 0) {
      const fit = def.fitBudget(args, share);
      args = fit.args;
      fitNote = fit.note;
    }
    const bytes = { remaining: PROVIDER_MAX_BYTES };
    const settled = await Promise.allSettled(eligible.map((r) => this.runOn(call, r, def, args, baseUrl, false, shares.get(r.sub) ?? share, bytes, signedIn)));
    settled.forEach((s, i) => {
      if (s.status === "fulfilled") results.push(s.value);
      else errors.push({ account: eligible[i].alias, error: this.describe(s.reason) });
    });
    if (def.combine) {
      // With nothing read there is nothing to combine, and an empty set of busy times would look like a free day.
      if (!results.length) throw new ToolError(`No account could be read.\n${[...errors, ...notChecked].map((e) => `${e.account}: ${e.error}`).join("\n")}`);
      return {
        checked: eligible.filter((_, i) => settled[i].status === "fulfilled").map((r) => r.alias),
        ...def.combine(results, args),
        complete: !errors.length && !notChecked.length,
        not_checked: notChecked,
        errors,
      };
    }
    if (limit === undefined) return fitNote ? { results, errors, note: fitNote } : { results, errors };
    return {
      results,
      errors,
      limited_to: limit,
      note: `Results are limited to ${limit} per account to stay within request limits. Search one account by name for more.`,
    };
  }

  private noEligibleAccount(def: ToolDef, errors: { account: string; error: string }[], baseUrl: string): string {
    if (!errors.length) return `No accounts are linked. Add an account at ${baseUrl}/.`;
    return `No account can run ${def.name}. ${errors.map(e => `${e.account}: ${e.error}`).join("\n")}`;
  }

  // --- MCP Events (see events.ts) ---

  // Accounts an event subscription covers: the ones whose search tool is allowed (check_new_mail
  // passes its own row as `def`, so it answers to its own switch). With `strict`
  // off, a named account that is switched off or needs signing in again gives no accounts (the
  // subscription waits for it) rather than an error.
  private eventAccounts(args: EventArgs, strict = true, def = TOOL_BY_NAME.get("search")!): Row[] {
    const all = this.rows().filter((r) => r.status !== "reauth_needed" && this.gate(this.view(r), def) === null);
    if (args.account.toLowerCase() === "all") return all;
    const r = this.resolve(args.account);
    if (!r) throw new EventError(ERR.InvalidParams, `No account matches "${args.account}" uniquely. Use an alias.`);
    const ok = all.filter((x) => x.sub === r.sub);
    if (!ok.length && strict) throw new EventError(ERR.Forbidden, `Reading mail is off or needs signing in again for ${r.alias}`);
    return ok;
  }

  // A saved selector must never silently start following a different mailbox.
  private mailBinding(args: EventArgs): string | null {
    if (args.account.toLowerCase() === "all") return null;
    const row = this.resolve(args.account);
    if (!row) throw new EventError(ERR.NotFound, "Mail account no longer available");
    return canonical([row.provider, row.sub]);
  }

  // 0.2.2 kept no binding. Its cursor gives every linked account a position two seconds after its start and moves only the account it reads,
  // so the subscription is tied to the account the selector means now, unless the cursor lacks it or shows that another one was being read.
  private adoptBinding(s: SubRow): void {
    const args = JSON.parse(s.args) as EventArgs;
    if (s.mail_binding !== null || args.account.toLowerCase() === "all") return;
    const row = this.resolve(args.account);
    const known = decodeCursor(s.next_cursor ?? s.cursor, s.name as EventName)?.a ?? {};
    const wasRead = (p: AccountPos) => p.s.length > 0 || p.f === undefined || p.w !== p.f + 2000;
    if (!row || !known[row.sub] || (!wasRead(known[row.sub]) && Object.values(known).some(wasRead))) return;
    s.mail_binding = this.mailBinding(args);
    this.ctx.storage.sql.exec("UPDATE event_subs SET mail_binding = ? WHERE id = ? AND mail_binding IS NULL", s.mail_binding, s.id);
  }

  // Brings a cursor up to date with the account list and the replay limits. Costs no provider calls.
  // Accounts that still exist but are left out for now keep their position, so their mail is
  // caught up when they come back.
  private normaliseCursor(name: EventName, account: string, rows: Row[], cursor: Cursor | null, maxAgeMs?: number): { cursor: Cursor; truncated: boolean } {
    const now = Date.now();
    const out: Cursor = { v: 1, n: name, a: {} };
    let truncated = false;
    const floor = typeof maxAgeMs === "number" && maxAgeMs >= 0 ? now - maxAgeMs : -Infinity;
    const eligible = new Set(rows.map((r) => r.sub));
    for (const r of account.toLowerCase() === "all" ? this.rows() : rows) {
      const p = cursor?.a[r.sub];
      const looked = p ? Math.max(p.w, p.l ?? 0) : now;
      const turn = { ...(p?.c !== undefined ? { c: p.c } : {}), ...(p?.m ? { m: p.m } : {}) };
      if (!eligible.has(r.sub)) {
        out.a[r.sub] = p ?? { w: now, s: [], f: now - 2000 };
        continue;
      }
      // The floor sits a little before now, as the provider's clock and this one can differ by a second or two.
      if (!p) out.a[r.sub] = { w: now, s: [], f: now - 2000 };
      else if (looked < now - MAX_REPLAY_MS - REPLAY_GRACE_MS || looked < floor) {
        const w = Math.max(floor, now - MAX_REPLAY_MS, Math.min(p.w, now));
        out.a[r.sub] = { w, s: [], f: w, ...turn };
        truncated = true;
      } else out.a[r.sub] = { w: Math.min(p.w, now), s: p.s.slice(-MAX_SEEN), ...(typeof p.f === "number" ? { f: p.f } : {}), ...(p.l !== undefined ? { l: p.l } : {}), ...turn };
    }
    return { cursor: out, truncated };
  }

  // New mail for one account since its position, oldest first, at most `cap` new messages.
  // `gap` means mail was skipped: more sat in the Gmail window than could be listed, or a Microsoft tie of
  // one received time was bigger than a listing. Otherwise a Microsoft backlog is worked through over several
  // looks, and `more` says there is still some. `start` is a new start point `f` for the account.
  private async newMailFor(r: Row, name: EventName, pos: AccountPos, cap: number, pages: number, budget: Budget, bytes: ProviderBudget, refusal: Refusal): Promise<{ items: Item[]; more: boolean; gap: boolean; start?: number }> {
    const env = await this.live();
    // Mail from before the start (`f`) is never reported, so the window does not reach back past it.
    const since = Math.max(pos.w - OVERLAP_MS, pos.f ?? 0);
    const seen = new Set(pos.s);
    const items: Item[] = [];
    let more = false;
    let gap = false;
    let start: number | undefined;
    budget.left -= 1; // token refresh, when one is needed
    switch (r.provider) {
      case "microsoft": {
        const g = this.graphFor(r, env, false, bytes, refusal);
        const folder = name === "email.sent" ? "sentitems" : "inbox";
        // Oldest first, so a long backlog is worked through in order. Pages go on past mail already
        // seen until there is new mail to take, so a burst of seen mail cannot hold the position still.
        type GMsg = { id: string; conversationId?: string; subject?: string; from?: Address; toRecipients?: Address[]; receivedDateTime?: string };
        const listed: GMsg[] = [];
        let complete = false;
        for (let page = 0; page < pages; page++) {
          budget.left -= 1;
          const list = await g.request<{ value?: GMsg[] }>("GET", `mailFolders/${folder}/messages`, {
            query: { $filter: `receivedDateTime ge ${new Date(since).toISOString()}`, $orderby: "receivedDateTime asc", $select: "id,conversationId,subject,from,toRecipients,receivedDateTime", $top: 100, $skip: page * 100 },
          });
          const value = list.value ?? [];
          listed.push(...value);
          if (value.length < 100) {
            complete = true;
            break;
          }
          if (listed.filter((m) => !seen.has(m.id)).length > cap) break;
          if (page === pages - 1) more = true;
        }
        const addr = (a?: Address) => (a?.emailAddress?.name ? `${a.emailAddress.name} <${a.emailAddress.address ?? ""}>` : a?.emailAddress?.address ?? "");
        const timeOf = (m: GMsg) => Date.parse(m.receivedDateTime ?? "");
        // A full listing of mail already seen leaves nothing to take, and the next look would list the same
        // mail again, so move the start to its last mail, which is how a burst of more than a listing is
        // passed. If the whole listing shares one time, moving to that time would list it again, so the start
        // goes just past it and the rest of that tie is skipped, which is reported as a gap. Moving the start
        // gives up the overlap guard for the mail before it: one indexed late with a time in there is not seen.
        const last = listed.length ? timeOf(listed[listed.length - 1]) : NaN;
        if (!complete && Number.isFinite(last) && listed.every((m) => seen.has(m.id))) {
          const tie = timeOf(listed[0]) === last;
          start = tie ? last + 1 : last;
          if (tie) {
            // The listing may be the whole tie. One row past its end says so; with no budget to look, assume mail was skipped.
            if (budget.left > 0) {
              budget.left -= 1;
              const probe = await g.request<{ value?: GMsg[] }>("GET", `mailFolders/${folder}/messages`, {
                query: { $filter: `receivedDateTime ge ${new Date(since).toISOString()}`, $orderby: "receivedDateTime asc", $select: "id,receivedDateTime", $top: 1, $skip: listed.length },
              });
              const past = probe.value?.[0];
              more = !!past;
              gap = !!past && timeOf(past) === last;
            } else gap = true;
          }
        }
        let fresh = 0;
        for (const m of listed) {
          const t = timeOf(m);
          if (!Number.isFinite(t)) continue;
          // Past the cap, unseen mail waits for the next look; seen ids are still carried over.
          if (!seen.has(m.id) && ++fresh > cap) {
            more = true;
            continue;
          }
          items.push({ id: m.id, t, account: r.alias, accountEmail: r.email, messageId: m.id, threadId: m.conversationId ?? "", from: addr(m.from), to: (m.toRecipients ?? []).map(addr).join(", "), subject: m.subject ?? "", date: new Date(t).toISOString() });
        }
        // A listing cut short can leave out seen mail: a late mail listed ahead of it pushes it past the end,
        // and it would come back as new. Keep the latest ids from before, sorted last so the next look keeps them too.
        if (!complete) {
          const listedIds = new Set(listed.map((m) => m.id));
          for (const id of pos.s.slice(-MAX_CARRIED)) if (!listedIds.has(id)) items.push({ id, t: Number.MAX_SAFE_INTEGER, account: "", accountEmail: "", messageId: id, threadId: "", from: "", to: "", subject: "", date: "" });
        }
        break;
      }
      case "google": {
        const gm = this.clientFor(r, env, false, bytes, refusal);
        const q = `${name === "email.sent" ? "in:sent" : "in:inbox"} after:${Math.floor(since / 1000)}`;
        // Gmail lists newest first, so read the window's pages (4, or 1 when the share of the budget is
        // small) to find the oldest unseen mail. Past that, 400 messages at 4 pages, the oldest are
        // skipped, and the result says so (truncated).
        const ids: { id: string; threadId: string }[] = [];
        let pageToken: string | undefined;
        for (let page = 0; page < pages; page++) {
          budget.left -= 1;
          const list = await gm.request<{ messages?: { id: string; threadId: string }[]; nextPageToken?: string }>("GET", "messages", { query: { q, maxResults: 100, pageToken } });
          ids.push(...(list.messages ?? []));
          pageToken = list.nextPageToken;
          if (!pageToken) break;
        }
        if (pageToken) gap = true;
        const fresh = ids.filter((m) => !seen.has(m.id));
        const take = fresh.slice(-cap);
        more = fresh.length > take.length;
        budget.left -= take.length;
        const got = await Promise.all(
          take.map((m) => gm.request<{ id: string; threadId: string; internalDate?: string; payload?: { headers?: { name: string; value: string }[] } }>("GET", `messages/${encodeURIComponent(m.id)}`, { query: { format: "metadata", metadataHeaders: ["From", "To", "Subject"] } })),
        );
        for (const m of got) {
          const h = (n: string) => m.payload?.headers?.find((x) => x.name.toLowerCase() === n.toLowerCase())?.value ?? "";
          const t = Number(m.internalDate);
          if (!Number.isFinite(t)) continue;
          items.push({ id: m.id, t, account: r.alias, accountEmail: r.email, messageId: m.id, threadId: m.threadId, from: h("From"), to: h("To"), subject: h("Subject"), date: new Date(t).toISOString() });
        }
        // Ids already seen are still in the window, so carry them over.
        for (const m of ids) if (seen.has(m.id)) items.push({ id: m.id, t: pos.w, account: "", accountEmail: "", messageId: m.id, threadId: "", from: "", to: "", subject: "", date: "" });
        break;
      }
      case "zoho": {
        // As Gmail: listed newest first, so the window's pages are read to find the oldest unseen mail. Mail past
        // the pages read is skipped and reported as a gap. Seen ids are Zoho's own message ids, which do not change
        // when a message moves folder.
        const got = await recentMail(this.zohoFor(r, env, false, bytes, refusal), name === "email.sent" ? "sent" : "received", since, pages, () => { budget.left--; });
        if (!got.complete) gap = true;
        const fresh = got.items.filter((m) => !seen.has(m.id) && Number.isFinite(m.t) && m.t > 0);
        const take = fresh.slice(-cap);
        more = fresh.length > take.length;
        for (const m of take) items.push({ id: m.id, t: m.t, account: r.alias, accountEmail: r.email, messageId: m.messageId, threadId: m.threadId, from: m.from, to: m.to, subject: m.subject, date: new Date(m.t).toISOString() });
        for (const m of got.items) if (seen.has(m.id)) items.push({ id: m.id, t: pos.w, account: "", accountEmail: "", messageId: m.id, threadId: "", from: "", to: "", subject: "", date: "" });
        break;
      }
      default:
        unknownProvider(r.provider);
    }
    items.sort((a, b) => a.t - b.t);
    return { items, more, gap, start };
  }

  // One look for new mail across the covered accounts. Returns events oldest first and the cursor to continue from.
  // `hasMore` means more mail is waiting than maxEvents or the per-account cap allowed; `gap` means too much mail sat in the window to list it all.
  // When the budget cannot cover every account, each look takes the next ones in turn. A pass is one turn for each of them, and
  // its number is kept per account in the cursor. `hasMore` then also covers the rest of the pass, and is false at its end, so a client waits as usual.
  // `withdrawn` is asked before every request and once all have been answered. An account that is gone is reported as failed, so its position stays.
  private async collectEvents(name: EventName, args: EventArgs, start: Cursor, maxEvents: number, budget: Budget, def = TOOL_BY_NAME.get("search")!, withdrawn = (r: Row) => this.withdrawn(r, def), call?: ToolCall) {
    const lookedAt = Date.now();
    const covered = this.eventAccounts(args, false, def).filter((r) => start.a[r.sub]);
    const next: Cursor = { v: 1, n: name, a: { ...start.a } };
    const failed: { account: string; sub: string; reason: unknown }[] = [];
    const rotating = covered.length > 0 && !eventShare(budget.left, covered.length);
    let pass = 0;
    let rows = covered;
    if (rotating) {
      const turn = (r: Row) => start.a[r.sub].c ?? 0;
      pass = Math.max(...covered.map(turn));
      let due = covered.filter((r) => turn(r) < pass);
      if (!due.length) {
        pass++;
        due = covered;
      }
      rows = [...due].sort((a, b) => turn(a) - turn(b)).slice(0, Math.max(0, Math.floor(budget.left / MIN_EVENT_SHARE)));
    }
    const fit = eventShare(budget.left, rows.length);
    const notReached = covered.filter((r) => !rows.includes(r)).map((r) => r.sub);
    if (covered.length && !(rows.length && fit)) return { events: [] as MailEvent[], eventOwners: [] as string[], cursor: next, hasMore: true, gap: false, failed, notReached };
    const { cap, pages } = fit ?? { cap: 0, pages: 0 };
    const bytes = { remaining: PROVIDER_MAX_BYTES };
    const stopIfGone = (r: Row) => {
      const why = withdrawn(r);
      if (why) throw new ToolError(why);
    };
    const runs = call && rows.map((r) => startRun(call, r.provider));
    const looks = await Promise.allSettled(rows.map(async (r, i) => {
      const refusal: Refusal = { forbidden: false, scope: false, run: runs?.[i], permitted: () => stopIfGone(r) };
      try {
        return await this.newMailFor(r, name, start.a[r.sub], cap, pages, budget, bytes, refusal);
      } catch (e) {
        if (!(e instanceof ReauthRequired)) await this.dropRefusedScopes(r, refusal, [PROVIDERS[r.provider].scopeFor(def)]);
        throw e;
      }
    }));
    const settled = await Promise.allSettled(looks.map(async (s, i) => {
      if (s.status === "rejected") throw s.reason;
      stopIfGone(rows[i]);
      return s.value;
    }));
    const fresh: { r: Row; item: Item }[] = [];
    let hasMore = false;
    let gap = false;
    // Provider message IDs are scoped to the mailbox, including while trimming the overlap window.
    const times = new Map<string, Map<string, number>>();
    settled.forEach((s, i) => {
      const r = rows[i];
      if (s.status === "rejected") {
        failed.push({ account: r.alias, sub: r.sub, reason: s.reason });
        if (runs) failRun(runs[i], s.reason);
        return;
      }
      const seen = new Set(start.a[r.sub].s);
      const accountTimes = new Map<string, number>();
      times.set(r.sub, accountTimes);
      const from = start.a[r.sub].f ?? 0;
      for (const item of s.value.items) {
        if (item.account) accountTimes.set(item.id, item.t);
        if (!seen.has(item.id) && item.t >= from) fresh.push({ r, item });
      }
      if (s.value.more) hasMore = true;
      if (s.value.gap) gap = true;
      // Mail listed from before the start is kept as seen. Left unseen it would take the cap on every look.
      next.a[r.sub] = { ...start.a[r.sub], ...(s.value.start !== undefined ? { f: Math.max(from, s.value.start) } : {}), s: s.value.items.filter((x) => seen.has(x.id) || x.t < from).map((x) => x.id) };
    });
    fresh.sort((a, b) => a.item.t - b.item.t);
    const taken = fresh.slice(0, maxEvents);
    if (taken.length < fresh.length) hasMore = true;
    const waiting = new Set(fresh.slice(maxEvents).map(({ r }) => r.sub));
    settled.forEach((s, i) => {
      const { c: _c, m: _m, ...pos } = next.a[rows[i].sub];
      const more = (s.status === "fulfilled" && s.value.more) || waiting.has(rows[i].sub);
      if (s.status === "fulfilled" && !more && !s.value.gap) pos.l = lookedAt;
      next.a[rows[i].sub] = rotating ? { ...pos, c: pass, ...(more ? { m: 1 as const } : {}) } : pos;
    });
    if (rotating) hasMore = covered.some((r) => next.a[r.sub].c !== pass || next.a[r.sub].m);
    const events: MailEvent[] = [];
    const eventOwners: string[] = [];
    for (const { r, item } of taken) {
      const p = next.a[r.sub];
      // The position moves past every message taken, matched by the filters or not, so a filter does not bring the same mail back.
      p.w = Math.max(p.w, item.t);
      p.s.push(item.id);
      const { t, id, ...data } = item;
      if (matches(args, data)) {
        events.push({ eventId: `${r.email}/${id}`, name, timestamp: data.date, data });
        eventOwners.push(r.sub);
      }
    }
    // Keep only ids still inside the overlap window of the new position.
    for (const r of rows) {
      if (failed.some((f) => f.account === r.alias)) continue;
      const p = next.a[r.sub], before = start.a[r.sub];
      // While the window stands still, mail that left the folder can come back inside it, so its id is kept. These go first, to be cut first.
      const held = new Set(p.s);
      const away = p.w === before.w && p.f === before.f ? before.s.filter((id) => !held.has(id)) : [];
      p.s = [...new Set([...away, ...p.s])].filter((id) => (times.get(r.sub)?.get(id) ?? p.w) >= p.w - OVERLAP_MS).slice(-MAX_SEEN);
    }
    return { events, eventOwners, cursor: next, hasMore, gap, failed, notReached };
  }

  /** Handles events/poll. With no cursor it returns only a starting cursor and no events; later calls return what arrived since. */
  async pollEvents(params: Record<string, unknown>, principal?: string, clientId?: string): Promise<RpcOut> {
    const signedIn = this.signedInFromHere(principal, clientId);
    const out = await this.pollOnce(params, signedIn);
    return signedIn() ? out : rpcError(new EventError(ERR.Forbidden, CLIENT_ENDED));
  }

  private async pollOnce(params: Record<string, unknown>, signedIn: () => boolean): Promise<RpcOut> {
    try {
      if (params.name === "calendar.changed") return await this.pollCalendarEvents(params, undefined, signedIn);
      const name = parseName(params.name);
      const args = parseArgs(params.arguments);
      const rows = this.eventAccounts(args);
      const { cursor, truncated } = this.normaliseCursor(name, args.account, rows, decodeCursor(params.cursor, name), params.maxAgeMs as number | undefined);
      const base = { resultType: "complete", nextPollMs: POLL_MS };
      if (params.cursor === null || params.cursor === undefined) return { result: { ...base, truncated, events: [], cursor: encodeCursor(cursor), hasMore: false } };
      const maxEvents = Math.max(1, Math.min(50, typeof params.maxEvents === "number" ? Math.floor(params.maxEvents) : 25));
      const search = TOOL_BY_NAME.get("search")!;
      const got = await this.collectEvents(name, args, cursor, maxEvents, { left: subrequestBudget(this.env) - 2 }, search, (r) => this.withdrawn(r, search, undefined, undefined, signedIn));
      const errors = got.failed.map((f) => {
        const error = f.reason instanceof ReauthRequired ? `${f.reason.message} (status reauth_needed)` : this.describe(f.reason);
        if (error === UNEXPECTED) console.error("events failure", errorClass(f.reason));
        return { account: f.account, error };
      });
      return { result: { ...base, truncated: truncated || got.gap, events: got.events, cursor: encodeCursor(got.cursor), hasMore: got.hasMore, ...(errors.length ? { errors } : {}) } };
    } catch (e) {
      return rpcError(e);
    }
  }

  private async pollCalendarEvents(params: Record<string, unknown>, bytes?: ProviderBudget, signedIn = () => true): Promise<RpcOut> {
    if (Object.keys(params).some(key => !["name", "arguments", "cursor", "maxEvents"].includes(key)) ||
        (params.maxEvents !== undefined && (!Number.isSafeInteger(params.maxEvents) || Number(params.maxEvents) < 1))) throw new EventError(ERR.InvalidParams, "Invalid calendar poll parameters");
    const args = calendarPollArgs(params.arguments);
    const row = this.resolve(args.account);
    if (!row) throw new EventError(ERR.InvalidParams, "No unique calendar account found. Use an alias.");
    const def = TOOL_BY_NAME.get("list_events")!;
    const input = def.input.safeParse({ ...args, max_results: 250 });
    if (!input.success) throw new EventError(ERR.InvalidParams, "Invalid calendar poll arguments");
    const allowed = (current: Row | undefined) => current && this.resolve(args.account)?.sub === row.sub && current.provider === row.provider && current.sub === row.sub && current.status !== "reauth_needed" && this.gate(this.view(current), def, input.data) === null;
    if (!allowed(this.row(row.sub))) throw new EventError(ERR.Forbidden, "Calendar reading is off or unavailable for this account");
    const binding = await calendarBinding(row.provider, row.sub, args);
    const prior = await decodeCalendarCursor(params.cursor, binding);
    let result: unknown;
    try { result = await this.runOn({ runs: [] }, row, def, input.data, "", true, subrequestBudget(this.env), bytes ?? { remaining: PROVIDER_MAX_BYTES, allowed: () => signedIn() && !!allowed(this.row(row.sub)) }); }
    catch (error) {
      if (error instanceof ReauthRequired || !allowed(this.row(row.sub))) throw new EventError(ERR.Forbidden, "Calendar reading is off or unavailable for this account");
      throw new EventError(ERR.ResourceExhausted, "Calendar snapshot could not be completed. Keep the previous cursor and retry, or start with a smaller window.");
    }
    if (!allowed(this.row(row.sub))) throw new EventError(ERR.Forbidden, "Calendar reading is off or unavailable for this account");
    const snapshot = await calendarSnapshot(result);
    const changed = prior !== null && prior.s !== snapshot;
    const sequence = (prior?.q ?? 0) + (changed ? 1 : 0);
    if (!Number.isSafeInteger(sequence)) throw new EventError(ERR.InvalidParams, "Calendar cursor sequence exhausted");
    const cursor = await encodeCalendarCursor(binding, snapshot, sequence);
    const eventId = changed ? `cal_${await digest([binding, prior!.s, snapshot, sequence])}` : "";
    return { result: { resultType: "complete", nextPollMs: POLL_MS, truncated: false, events: changed ? [{ eventId, name: "calendar.changed", timestamp: new Date().toISOString(), data: { message: "Calendar changed; read it again with list_events." } }] : [], cursor, hasMore: false } };
  }

  // check_new_mail: the event poll as an ordinary tool, for clients that are not sent events.
  // It runs here and not in a handler per account because one cursor and one request budget cover
  // every account, and the Gmail, Graph and Zoho code is the poll's (newMailFor). The row's handlers
  // are never called; the `outlook` and `zoho` ones are there so the gate lets those accounts through.
  private async checkNewMail(def: ToolDef, a: NewMailInput, baseUrl: string, signedIn: () => boolean, call: ToolCall): Promise<CallResult> {
    const name: EventName = a.kind === "sent" ? "email.sent" : "email.received";
    const args: EventArgs = { account: a.account };
    const errors: { account: string; error: string }[] = [];
    if (a.account.toLowerCase() === "all") {
      // An account left out is named, so "no new mail" is not read as covering it.
      for (const r of this.rows()) {
        const reason = this.gate(this.view(r), def, a, baseUrl);
        if (reason) errors.push({ account: r.alias, error: reason });
      }
    } else {
      const r = this.resolve(a.account);
      if (!r) return fail(`No account matches "${a.account}" uniquely. Call list_accounts and use an alias.`);
      const reason = this.gate(this.view(r), def, a, baseUrl);
      if (reason) {
        startRun(call, r.provider).error = "refused";
        return fail(`Refused for ${r.alias}: ${reason}`);
      }
    }
    const rows = this.eventAccounts(args, true, def);
    if (!rows.length) return fail(this.noEligibleAccount(def, errors, baseUrl));
    let start: Cursor | null;
    try {
      start = decodeCursor(a.cursor || null, name);
    } catch {
      return fail("Invalid cursor. Pass the cursor from the last check_new_mail call of the same kind, or leave it out to start from now.");
    }
    const norm = this.normaliseCursor(name, a.account, rows, start);
    const done = (out: Record<string, unknown>): CallResult => ({ ok: true, text: JSON.stringify({ ...out, ...(errors.length ? { errors } : {}) }) });
    if (!start) {
      if (a.since_minutes === undefined) {
        return done({ messages: [], cursor: encodeCursor(norm.cursor), has_more: false, note: "Started from now. Call again with this cursor to get mail that arrives after this." });
      }
      const from = Date.now() - a.since_minutes * 60_000;
      for (const r of rows) norm.cursor.a[r.sub] = { w: from, s: [], f: from };
    }
    const got = await this.collectEvents(name, args, norm.cursor, a.max_results, { left: subrequestBudget(this.env) - 2 }, def, (r) => this.withdrawn(r, def, a, baseUrl, signedIn), call);
    for (const f of got.failed) errors.push({ account: f.account, error: f.reason instanceof ReauthRequired ? `${f.reason.message} (status reauth_needed)` : this.describe(f.reason) });
    // One line per field, so text in a subject cannot pass for another field.
    const flat = (s: string) => s.replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/g, " ").trim();
    return done({
      messages: got.events.map(({ data: d }) => ({
        account: d.account,
        message_id: d.messageId,
        thread_id: d.threadId,
        date: d.date,
        headers: untrusted(d.account, d.messageId, `From: ${flat(d.from)}\nTo: ${flat(d.to)}\nSubject: ${flat(d.subject)}`),
      })),
      cursor: encodeCursor(got.cursor),
      has_more: got.hasMore,
      ...(norm.truncated || got.gap ? { truncated: true, note: "Some mail from this period was skipped: the cursor was over 7 days old, or more arrived at once than one check can list. Use search to see what was missed." } : {}),
    });
  }

  private subRows(): SubRow[] {
    return this.ctx.storage.sql.exec<SubRow>("SELECT * FROM event_subs").toArray();
  }

  private status(s: SubRow) {
    const unchecked = (JSON.parse(s.unchecked ?? "[]") as string[]).flatMap((sub) => this.row(sub)?.alias ?? []);
    const lastError = s.paused ? PAUSED + s.paused : [s.last_error?.replace(/\.$/, unchecked.length ? "" : "."), unchecked.length ? UNCHECKED + unchecked.join(", ") : null].filter(Boolean).join(". ") || null;
    return { active: s.active === 1, lastDeliveryAt: s.last_delivery_at ? new Date(s.last_delivery_at).toISOString() : null, lastError, ...(s.failed_since ? { failedSince: new Date(s.failed_since).toISOString() } : {}) };
  }

  /** Handles events/subscribe for webhook delivery. The same principal, URL, event and arguments always map to one subscription, so repeating the call refreshes it. */
  async subscribeEvents(principal: string, params: Record<string, unknown>, clientId: string | null = null, grantId?: string): Promise<RpcOut> {
    if (this.env.DEMO_MODE === "1") return { error: { code: ERR.Forbidden, message: "Events are unavailable in demo" } };
    try {
      if (!principal) throw new EventError(ERR.Forbidden, "Webhook delivery needs a signed-in user");
      const signedIn = this.signedInFromHere(principal, clientId);
      const stillSignedIn = () => {
        const ended = grantId && this.ctx.storage.sql.exec("SELECT 1 FROM ended_grants WHERE id = ?", grantId).toArray().length > 0;
        if (ended || !signedIn()) throw new EventError(ERR.Forbidden, CLIENT_ENDED);
      };
      stillSignedIn();
      const name = params.name === "calendar.changed" ? "calendar.changed" : parseName(params.name);
      const calendar = name === "calendar.changed" ? calendarPollArgs(params.arguments) : undefined;
      const args = calendar ?? parseArgs(params.arguments);
      const delivery = (params.delivery ?? {}) as Record<string, unknown>;
      if (delivery.mode !== undefined && delivery.mode !== "webhook") throw new EventError(ERR.Unsupported, "Only webhook delivery uses events/subscribe", { feature: "deliveryMode", value: delivery.mode });
      const url = parseCallbackUrl(delivery.url);
      const secretBytes = parseSecret(delivery.secret);
      const secret = delivery.secret as string;
      const rows = calendar ? [] : this.eventAccounts(args);
      const binding = calendar ? null : this.mailBinding(args);
      const source = calendar ? await this.calendarAccess(calendar) : undefined;
      if (source && calendar && params.cursor != null) {
        await decodeCalendarCursor(params.cursor, await calendarBinding(source.row.provider, source.row.sub, calendar));
      }
      const id = await subscriptionId(principal, url, name, args);
      const now = Date.now();
      const refreshBefore = grantTtl(params.ttlMs, now);
      const refreshAt = refreshBefore ? Date.parse(refreshBefore) : null;
      const { TOKEN_KEY } = await this.live();
      const aad = `event-sub:${id}`;
      // The signing secret is stored sealed, with the subscription id as additional data, like the account tokens.
      const sealed = await encryptToken(TOKEN_KEY, secret, aad);
      const refresh = async (existing: SubRow): Promise<RpcOut> => {
        if (calendar) {
          const valid = await this.calendarAccess(calendar, existing.cursor);
          if (!valid.allowed() || valid.row.sub !== source?.row.sub) throw new EventError(ERR.Forbidden, "Calendar access changed");
        }
        // A new secret rotates: the old one keeps signing for a short grace window.
        // One sealed with a key that has since changed cannot sign, so it is dropped with the error it left.
        const old = await decryptToken(TOKEN_KEY, { ciphertext: existing.secret, iv: existing.iv, keyVersion: existing.key_version }, aad).catch(() => null);
        if (!calendar) this.adoptBinding(existing);
        if (!calendar && (existing.mail_binding !== binding || this.mailBinding(args) !== binding)) {
          throw new EventError(ERR.Forbidden, "Mail account changed. Remove the subscription and subscribe again.");
        }
        stillSignedIn();
        if (!this.sameSubscription(existing)) throw new EventError(ERR.NotFound, "Subscription changed. Retry.");
        if (calendar || !existing.active) {
          if (calendar && !source?.allowed()) throw new EventError(ERR.Forbidden, "Calendar access changed");
          const latest = this.subRows().find(s => s.id === id)!;
          const pending = JSON.parse(latest.pending) as Pending[];
          if (pending.some((p) => p.attempts >= MAX_ATTEMPTS)) {
            for (const p of pending) p.attempts = 0;
            this.ctx.storage.sql.exec("UPDATE event_subs SET pending = ? WHERE id = ?", JSON.stringify(pending), id);
          }
        }
        if (old === null) {
          this.ctx.storage.sql.exec("UPDATE event_subs SET prev_secret = NULL, prev_iv = NULL, prev_key_version = NULL, prev_until = NULL, last_error = NULL, paused = NULL WHERE id = ?", id);
          existing.last_error = existing.paused = null;
        } else if (old !== secret) {
          this.ctx.storage.sql.exec(
            "UPDATE event_subs SET prev_secret = secret, prev_iv = iv, prev_key_version = key_version, prev_until = ? WHERE id = ?",
            now + ROTATION_GRACE_MS, id,
          );
        }
        this.ctx.storage.sql.exec(
          "UPDATE event_subs SET secret = ?, iv = ?, key_version = ?, refresh_before = ?, active = 1, failed_since = NULL, stopped_at = NULL, client_id = COALESCE(?, client_id), revoked = 0 WHERE id = ?",
          sealed.ciphertext, sealed.iv, sealed.keyVersion, refreshAt, clientId, id,
        );
        await this.scheduleEvents(id);
        // Like a message, the answer tells nothing of an account that cannot be read now.
        const cursor = calendar ? existing.cursor : this.readableCursor(existing.cursor, name as EventName, args);
        return { result: { resultType: "complete", id, refreshBefore, cursor, truncated: false, deliveryStatus: this.status({ ...existing, active: 1, failed_since: null }) } };
      };
      const existing = this.subRows().find((s) => s.id === id);
      if (existing) return await refresh(existing);
      if (this.subRows().length >= MAX_SUBSCRIPTIONS) throw new EventError(ERR.ResourceExhausted, "Too many event subscriptions", { limit: "subscriptions", max: MAX_SUBSCRIPTIONS });
      // A callback URL is verified once per principal: it must echo a random challenge, delivered signed with the new secret, before mail events go to it.
      const verified = this.ctx.storage.sql.exec("SELECT 1 FROM event_verified WHERE principal = ? AND url = ?", principal.toLowerCase(), url).toArray().length > 0;
      if (!verified) {
        const challenge = randomToken(24);
        const res = await deliver(url, secretBytes, id, webhookId("verification"), JSON.stringify({ type: "verification", challenge }), true, source?.allowed);
        if (!res.ok) throw new EventError(ERR.CallbackEndpointError, "The callback endpoint could not be verified", { reason: res.error });
        let echoed = "";
        try {
          echoed = String((JSON.parse(res.body ?? "") as { challenge?: unknown }).challenge ?? "");
        } catch {
          echoed = "";
        }
        if (!timingSafeEqual(echoed, challenge)) throw new EventError(ERR.CallbackEndpointError, "The callback endpoint did not echo the challenge", { reason: "challenge_failed" });
        this.ctx.storage.sql.exec("INSERT OR REPLACE INTO event_verified (principal, url, at) VALUES (?,?,?)", principal.toLowerCase(), url, now);
      }
      let encoded: string, truncated = false;
      if (name === "calendar.changed") {
        if (!source?.allowed()) throw new EventError(ERR.Forbidden, "Calendar access changed");
        const base = await this.pollCalendarEvents({ name, arguments: args, cursor: params.cursor });
        if ("error" in base) return base;
        if (!source.allowed()) throw new EventError(ERR.Forbidden, "Calendar access changed");
        // Keep a validated resume cursor until changes since that point are delivered.
        encoded = typeof params.cursor === "string" ? params.cursor : String(base.result.cursor);
      } else {
        if (binding !== this.mailBinding(args)) throw new EventError(ERR.Forbidden, "Mail account changed");
        const norm = this.normaliseCursor(name, args.account, rows, decodeCursor(params.cursor, name), params.maxAgeMs as number | undefined);
        encoded = encodeCursor(norm.cursor);
        truncated = norm.truncated;
      }
      // A second subscribe for the same key may have landed while this one waited on the challenge.
      // Nothing awaits between this check and the insert, so it cannot land in between.
      const raced = this.subRows().find((s) => s.id === id);
      if (raced) return await refresh(raced);
      stillSignedIn();
      if (this.subRows().length >= MAX_SUBSCRIPTIONS) throw new EventError(ERR.ResourceExhausted, "Too many event subscriptions", { limit: "subscriptions", max: MAX_SUBSCRIPTIONS });
      this.ctx.storage.sql.exec(
        `INSERT INTO event_subs (id, principal, url, name, args, secret, iv, key_version, refresh_before, cursor, pending, active, last_delivery_at, last_error, failed_since, created_at, mail_binding, client_id)
         VALUES (?,?,?,?,?,?,?,?,?,?,'[]',1,NULL,NULL,NULL,?,?,?)`,
        id, principal.toLowerCase(), url, name, canonical(args), sealed.ciphertext, sealed.iv, sealed.keyVersion, refreshAt, encoded, now, binding, clientId,
      );
      await this.scheduleEvents(id);
      const row = this.subRows().find((s) => s.id === id)!;
      return { result: { resultType: "complete", id, refreshBefore, cursor: calendar ? row.cursor : this.readableCursor(row.cursor, name as EventName, args), truncated } };
    } catch (e) {
      return rpcError(e);
    }
  }

  private readableCursor(encoded: string, name: EventName, args: EventArgs): string {
    const position = decodeCursor(encoded, name)!;
    const readable = new Set(this.eventAccounts(args, false).map((r) => r.sub));
    return encodeCursor({ ...position, a: Object.fromEntries(Object.entries(position.a).filter(([sub]) => readable.has(sub))) });
  }

  /** Handles events/unsubscribe. Deleting the row also drops any deliveries still pending for it. */
  async unsubscribeEvents(principal: string, params: Record<string, unknown>): Promise<RpcOut> {
    try {
      if (!principal) throw new EventError(ERR.Forbidden, "Webhook delivery needs a signed-in user");
      const name = params.name === "calendar.changed" ? "calendar.changed" : parseName(params.name);
      const calendar = name === "calendar.changed" ? calendarPollArgs(params.arguments) : undefined;
      const args = calendar ?? parseArgs(params.arguments);
      const url = parseCallbackUrl(((params.delivery ?? {}) as Record<string, unknown>).url);
      const id = await subscriptionId(principal, url, name, args);
      if (!this.subRows().some((s) => s.id === id)) throw new EventError(ERR.NotFound, "No such subscription", { kind: "subscription" });
      if (calendar) new CalendarWatches(this.ctx.storage).remove(id);
      this.ctx.storage.sql.exec("DELETE FROM event_subs WHERE id = ?", id);
      return { result: { resultType: "complete" } };
    } catch (e) {
      return rpcError(e);
    }
  }

  // Webhook subscriptions as the accounts page lists them (api.ts leaves out all but the host of the address). Never includes the secret.
  listEventSubscriptions() {
    return this.subRows().map((s) => ({ id: s.id, name: s.name, arguments: JSON.parse(s.args) as { account: string } & Record<string, string>, accountEmail: this.resolve(JSON.parse(s.args).account)?.email ?? null, url: s.url, createdAt: new Date(s.created_at).toISOString(), refreshBefore: s.refresh_before ? new Date(s.refresh_before).toISOString() : null, pending: (JSON.parse(s.pending) as unknown[]).length, ...this.status(s) }));
  }

  private deleteSubscription(s: SubRow): void {
    if (s.name === "calendar.changed") new CalendarWatches(this.ctx.storage).remove(s.id);
    this.ctx.storage.sql.exec("DELETE FROM event_subs WHERE id = ?", s.id);
  }

  /** The owner's Remove on the accounts page. False when there is no such subscription. */
  removeEventSubscription(id: string): boolean {
    const s = this.subRows().find((row) => row.id === id);
    if (s) this.deleteSubscription(s);
    return !!s;
  }

  /** Called when a client has no grant left from this owner. Nothing more is delivered, and the next round sends the notice and deletes the rows. */
  endClientSubscriptions(principal: string, clientId: string, grantId?: string): void {
    const client = canonical([principal.toLowerCase(), clientId]);
    this.endings.set(client, (this.endings.get(client) ?? 0) + 1);
    if (grantId) {
      // No access token lives for a day.
      this.ctx.storage.sql.exec("DELETE FROM ended_grants WHERE at < ?", Date.now() - 86_400_000);
      this.ctx.storage.sql.exec("INSERT OR REPLACE INTO ended_grants (id, at) VALUES (?,?)", grantId, Date.now());
    }
    this.ctx.storage.sql.exec("UPDATE event_subs SET revoked = 1 WHERE principal = ? AND client_id = ?", principal.toLowerCase(), clientId);
  }

  // A grant can also end with no request to this server, by expiring. One list call per owner a day finds those.
  // KV may show a new grant late, so a client has to be missing twice before its subscriptions end.
  private async endLostClients(now: number, budget: Budget): Promise<void> {
    const bound = this.subRows().filter((s) => s.client_id && !s.revoked);
    if (!bound.length) return;
    const storage = this.ctx.storage;
    const noted = () => storage.get<GrantCheck>("grantCheck");
    const last = await noted();
    if (last && last.at > now) return;
    // Stored before looking, so a look that fails is not tried again every round.
    await storage.put("grantCheck", { ...last, at: now + GRANT_RECHECK_MS, missing: last?.missing ?? [] });
    for (const owner of last ? new Set(bound.map((s) => s.principal)) : []) {
      budget.left -= 1;
      const signedIn = await clientsWithGrants(this.env.OAUTH_KV, owner);
      // Read again, as a client may have signed in or subscribed meanwhile.
      const before = (await noted())!;
      const own = bound.filter((s) => s.principal === owner), gone = own.filter((s) => !signedIn.has(s.client_id!));
      for (const s of gone) if (before.missing.includes(s.id)) this.endClientSubscriptions(owner, s.client_id!);
      const others = before.missing.filter((id) => !own.some((s) => s.id === id));
      await storage.put("grantCheck", { ...before, missing: [...others, ...gone.filter((s) => !before.missing.includes(s.id)).map((s) => s.id)] });
    }
    const after = (await noted())!, ids = new Set(this.subRows().map((s) => s.id));
    // A webhook that was removed or expired since is no reason to look again soon.
    after.missing = after.missing.filter((id) => ids.has(id));
    await storage.put("grantCheck", { ...after, at: now + (after.missing.length || now < (after.unsure ?? 0) ? GRANT_RECHECK_MS : GRANT_CHECK_MS) });
  }

  /** A client gave up a grant while KV still listed another, which a later sign-in may have replaced. A look at the sign-ins within the next minutes settles it. */
  async checkGrantsSoon(): Promise<void> {
    const check = await this.ctx.storage.get<GrantCheck>("grantCheck");
    const soon = Date.now() + GRANT_RECHECK_MS;
    await this.ctx.storage.put("grantCheck", { at: Math.min(check?.at ?? soon, soon), missing: check?.missing ?? [], unsure: Date.now() + KV_LAG_MS });
  }

  /** A client gave up a grant and KV lists no other. It may only be slow to list the one a sign-in just gave, so then the looks at the sign-ins settle it. */
  async clientLeft(principal: string, clientId: string, grantId: string): Promise<void> {
    const last = (await this.ctx.storage.get<SignIns>("signIns"))?.[canonical([principal.toLowerCase(), clientId])];
    if (last && last.grant !== grantId && Date.now() - last.at < KV_LAG_MS) return this.checkGrantsSoon();
    this.endClientSubscriptions(principal, clientId, grantId);
  }

  /** A client has signed in, with a grant id, or subscribed, so its subscriptions have to be missing twice from here before they end. */
  async clientIsBack(principal: string, clientId: string, grantId?: string): Promise<void> {
    if (grantId) {
      const at = Date.now(), recent = Object.entries((await this.ctx.storage.get<SignIns>("signIns")) ?? {}).filter(([, s]) => at - s.at < KV_LAG_MS);
      await this.ctx.storage.put("signIns", { ...Object.fromEntries(recent), [canonical([principal.toLowerCase(), clientId])]: { grant: grantId, at } });
    }
    const check = await this.ctx.storage.get<GrantCheck>("grantCheck");
    const own = new Set(this.subRows().filter((s) => s.principal === principal.toLowerCase() && s.client_id === clientId).map((s) => s.id));
    if (check?.missing.some((id) => own.has(id))) await this.ctx.storage.put("grantCheck", { ...check, missing: check.missing.filter((id) => !own.has(id)) });
  }

  private async scheduleEvents(id: string) {
    const own = this.subRows().find((s) => s.id === id);
    if (!own) return;
    if (own.client_id) await this.clientIsBack(own.principal, own.client_id);
    // A client revoked just before its subscribe arrived had no row to end, so the sign-ins are looked at soon and not tomorrow.
    const check = await this.ctx.storage.get<GrantCheck>("grantCheck");
    const soon = Date.now() + GRANT_RECHECK_MS;
    if (!check || check.at > soon) await this.ctx.storage.put("grantCheck", { ...check, at: soon, missing: check?.missing ?? [] });
    const at = await this.ctx.storage.getAlarm();
    if (at === null) await this.ctx.storage.setAlarm(Date.now() + POLL_MS);
  }

  /** Durable Object alarm: runs one round, then sets the next alarm while any subscription remains, even if the round threw. */
  async alarm() {
    if (this.env.DEMO_MODE === "1") return;
    const storage = this.ctx.storage;
    const due = await storage.get<number>("calendarRegularAlarm");
    const hints = await storage.list<boolean>({ prefix: "calendarHint:" });
    await storage.delete(["calendarRegularAlarm", ...hints.keys()]);
    const early = due !== undefined && due > Date.now() && hints.size > 0;
    try {
      await this.runEvents(early ? [...hints.keys()].map(key => key.slice("calendarHint:".length)) : undefined);
    } finally {
      if (this.subRows().length) {
        const next = await storage.getAlarm();
        const target = early ? due! : Date.now() + POLL_MS;
        if (next === null || target < next) await storage.setAlarm(target);
      }
    }
  }

  // One round: drop expired subscriptions, look for new mail, deliver what is pending in order.
  // Every subscription shares one subrequest budget. A later one looks with what is left, so with
  // fewer pages and messages per account (eventShare); what does not fit at all waits for the next round.
  async runEvents(only?: string[]): Promise<void> {
    const now = Date.now();
    // A stored setup can change owners without rotating the token key.
    const setup = this.setupRow()?.iv;
    const setupCurrent = () => this.setupRow()?.iv === setup;
    const env = await this.live();
    // With a stored setup that cannot be read the owner list is empty, which would end every subscription.
    if (setup && !env.OWNER_EMAILS) {
      for (const s of this.subRows()) this.stopFailing(s);
      return;
    }
    const owners = ownerEmails(env);
    const budget: Budget = { left: subrequestBudget(env) - 2 };
    const { TOKEN_KEY } = env;
    if (!only) {
      await this.endLostClients(now, budget).catch((e) => console.error("sign-ins of webhook clients not checked", errorClass(e)));
    }
    const rows = this.subRows().filter(s => !only || only.includes(s.id));
    const start = (await this.ctx.storage.get<number>("subscriptionOffset") ?? 0) % (rows.length || 1);
    if (!only && rows.length > 1) await this.ctx.storage.put("subscriptionOffset", start + 1);
    for (const s of [...rows.slice(start), ...rows.slice(0, start)]) {
      if (budget.left < 1) break;
      try {
        await this.runSubscription(s, now, owners, TOKEN_KEY, budget, setupCurrent);
      } catch (e) {
        console.error("event subscription round failed", s.id, errorClass(e));
      }
    }
  }

  private async calendarAccess(args: ReturnType<typeof calendarPollArgs>, cursor?: string) {
    const row = this.resolve(args.account);
    const def = TOOL_BY_NAME.get("list_events")!;
    if (!row) throw new EventError(ERR.InvalidParams, "No unique calendar account found. Use an alias.");
    const allowed = () => {
      const current = this.resolve(args.account);
      return !!current && current.sub === row.sub && current.provider === row.provider &&
        this.gate(this.view(current), def, args) === null;
    };
    if (!allowed()) throw new EventError(ERR.Forbidden, "Calendar reading is unavailable");
    if (cursor !== undefined) await decodeCalendarCursor(cursor, await calendarBinding(row.provider, row.sub, args));
    return { row, allowed };
  }

  private sameSubscription(s: SubRow) {
    return this.ctx.storage.sql.exec("SELECT 1 FROM event_subs WHERE id = ? AND secret = ? AND cursor = ? AND created_at = ? AND refresh_before IS ? AND active = ? AND revoked = ?",
      s.id, s.secret, s.cursor, s.created_at, s.refresh_before, s.active, s.revoked).toArray().length === 1;
  }

  private currentSubscription(s: SubRow) {
    return s.active === 1 && (s.refresh_before === null || s.refresh_before > Date.now()) && this.sameSubscription(s);
  }

  // Push payloads are hints only. Bind them to a current, authorised watch and coalesce bursts.
  async calendarHint(hint: CalendarHint): Promise<boolean> {
    if (this.env.DEMO_MODE === "1" || this.env.CALENDAR_PUSH !== "1" || !this.env.PUBLIC_URL) return false;
    const ids = await new CalendarWatches(this.ctx.storage).acceptAll(hint);
    if (!ids.length) return false;
    const owners = ownerEmails(await this.live());
    const storage = this.ctx.storage;
    let accepted = false;
    for (const s of this.subRows()) {
      if (s.name !== "calendar.changed" || !ids.includes(s.id) || !owners.includes(s.principal)) continue;
      try {
        const { row, allowed } = await this.calendarAccess(calendarPollArgs(JSON.parse(s.args)), s.cursor);
        if (row.provider !== hint.provider || !allowed() || !this.currentSubscription(s)) continue;
        await storage.put("calendarHint:" + s.id, true);
        accepted = true;
      } catch { continue; }
    }
    if (!accepted) return false;
    const next = await storage.getAlarm();
    const wake = Date.now() + 5_000;
    if (next === null || next > wake) {
      if (await storage.get("calendarRegularAlarm") === undefined) await storage.put("calendarRegularAlarm", next ?? Date.now() + POLL_MS);
      await storage.setAlarm(wake);
    }
    return true;
  }

  // The row stays active, so the next round tries again. The accounts page and the client see the reason as the last error.
  private pauseSubscription(s: SubRow, reason: string): void {
    if (s.paused !== reason) this.ctx.storage.sql.exec("UPDATE event_subs SET paused = ?, unchecked = NULL WHERE id = ? AND secret = ?", reason, s.id, s.secret);
    this.stopFailing(s);
  }

  private resumeSubscription(s: SubRow): void {
    if (!s.paused) return;
    this.ctx.storage.sql.exec("UPDATE event_subs SET paused = NULL WHERE id = ?", s.id);
    s.paused = null;
  }

  // DROP_AFTER_FAILING_MS counts only the time in which there was something to deliver. `failed_since` is moved on by the rest.
  private stopFailing(s: SubRow): void {
    this.ctx.storage.sql.exec("UPDATE event_subs SET stopped_at = ? WHERE id = ? AND failed_since IS NOT NULL AND stopped_at IS NULL", Date.now(), s.id);
  }

  private goOnFailing(s: SubRow): void {
    if (s.stopped_at === null) return;
    this.ctx.storage.sql.exec("UPDATE event_subs SET failed_since = failed_since + ? - stopped_at, stopped_at = NULL WHERE id = ? AND stopped_at IS NOT NULL", Date.now(), s.id);
    s.stopped_at = null;
  }

  private async runCalendarSubscription(s: SubRow, secrets: Uint8Array[], budget: Budget, setupCurrent: () => boolean, terminate: (code: number, message: string) => Promise<void>) {
    const sql = this.ctx.storage.sql;
    const watches = new CalendarWatches(this.ctx.storage);
    const args = calendarPollArgs(JSON.parse(s.args));
    const env = await this.live();
    let access;
    try { access = await this.calendarAccess(args, s.cursor); }
    catch {
      const found = this.resolve(args.account);
      const same = found && await decodeCalendarCursor(s.cursor, await calendarBinding(found.provider, found.sub, args)).catch(() => null);
      if (!same) return terminate(ERR.NotFound, "Calendar account changed or removed. Subscribe again.");
      if (!this.sameSubscription(s)) return;
      watches.remove(s.id);
      return this.pauseSubscription(s, !hasArea(this.env, "calendar") ? "Calendar is not enabled on this server."
        : found.status === "reauth_needed" ? "the account needs signing in again." : "calendar reading is off or not allowed for this account.");
    }
    this.resumeSubscription(s);
    const { row, allowed } = access;
    const active = () => setupCurrent() && this.currentSubscription(s) && allowed() && ownerEmails(env).includes(s.principal);
    if (!active()) return;
    const queued = JSON.parse(s.pending) as Pending[];
    let pending: Pending | undefined = queued[0];
    let next = s.next_cursor;
    if (pending && pending.attempts >= MAX_ATTEMPTS) return;
    if (!pending) {
      if (budget.left < 5) return;
      // Reserve refresh, retry and delivery even when those are not needed.
      const bytes: ProviderBudget = { remaining: PROVIDER_MAX_BYTES, calls: Math.min(8, budget.left - 3), allowed: active };
      const before = bytes.calls!;
      let result;
      try {
        const out = await this.pollCalendarEvents({ name: s.name, arguments: args, cursor: s.cursor }, bytes);
        if ("error" in out) throw new Error();
        result = out.result;
      } catch {
        sql.exec("UPDATE event_subs SET last_error = 'Calendar snapshot incomplete. Retaining the last cursor.' WHERE id = ? AND secret = ?", s.id, s.secret);
        this.stopFailing(s);
        return;
      } finally { budget.left -= before - Math.max(0, bytes.calls!) + 2; }
      if (!active()) return;
      const change = (result.events as Record<string, unknown>[])[0];
      if (change) {
        next = String(result.cursor);
        pending = { wid: webhookId(), body: JSON.stringify({ ...change, cursor: next }), attempts: 0 };
        sql.exec("UPDATE event_subs SET pending = ?, next_cursor = ? WHERE id = ?", JSON.stringify([pending]), next, s.id);
      } else {
        sql.exec("UPDATE event_subs SET active = 1, last_error = NULL WHERE id = ?", s.id);
        this.stopFailing(s);
      }
      if (env.CALENDAR_PUSH === "1" && env.PUBLIC_URL && row.provider !== "zoho" && budget.left >= 3) {
        const clients = this.apiClients(row, env, false, { remaining: PROVIDER_MAX_BYTES, calls: 1, allowed: active });
        budget.left -= 2;
        await watches.maintain({ id: s.id, accountKey: row.sub, provider: row.provider, calendarId: args.calendar_id, publicUrl: env.PUBLIC_URL,
          google: clients.google, graph: clients.graph, active });
      }
    }
    if (!pending || !next || budget.left < 1 || !active()) return;
    budget.left--;
    this.goOnFailing(s);
    const response = await deliver(s.url, secrets, s.id, pending.wid, pending.body, false, active);
    const now = Date.now();
    if (response.ok) {
      // Kept whatever changed meanwhile, or the receiver would get it again.
      sql.exec("UPDATE event_subs SET cursor = ?, pending = '[]', next_cursor = NULL, last_delivery_at = ?, failed_since = NULL, stopped_at = NULL, last_error = NULL, active = 1 WHERE id = ? AND created_at = ?", next, now, s.id, s.created_at);
    } else if (active()) {
      pending.attempts++;
      const pause = pending.attempts >= MAX_ATTEMPTS;
      sql.exec("UPDATE event_subs SET pending = ?, last_error = ?, failed_since = COALESCE(failed_since, ?), active = ? WHERE id = ?",
        JSON.stringify([pending]), pause ? "Calendar delivery paused. Refresh the subscription to retry." : "Calendar delivery failed. Retrying.", now, pause ? 0 : 1, s.id);
    }
  }

  // Null when a secret cannot be opened, as after a change of TOKEN_KEY.
  private async signingSecrets(s: SubRow, now: number, tokenKey: string | undefined): Promise<Uint8Array[] | null> {
    const aad = `event-sub:${s.id}`;
    try {
      // The stored secret keeps its whsec_ prefix, which slice(6) drops before decoding. The previous secret signs too while its grace window is open.
      const secrets = [fromB64((await decryptToken(tokenKey, { ciphertext: s.secret, iv: s.iv, keyVersion: s.key_version }, aad)).slice(6))];
      if (s.prev_secret && s.prev_iv && s.prev_until && s.prev_until > now) {
        secrets.push(fromB64((await decryptToken(tokenKey, { ciphertext: s.prev_secret, iv: s.prev_iv, keyVersion: s.prev_key_version ?? 1 }, aad)).slice(6)));
      }
      return secrets;
    } catch {
      return null;
    }
  }

  private async runSubscription(s: SubRow, now: number, owners: string[], tokenKey: string | undefined, budget: Budget, setupCurrent: () => boolean): Promise<void> {
    if (!setupCurrent() || !this.sameSubscription(s)) return;
    if (s.refresh_before !== null && s.refresh_before < now) return this.deleteSubscription(s);
    const secrets = await this.signingSecrets(s, now, tokenKey);
    if (!setupCurrent() || !this.sameSubscription(s)) return;
    const terminate = async (code: number, message: string) => {
      budget.left -= 1;
      // With no secret the notice cannot be signed, so the row goes without one.
      if (secrets) await deliver(s.url, secrets, s.id, webhookId("terminated"), JSON.stringify({ type: "terminated", error: { code, message } }), false, () => this.sameSubscription(s));
      if (this.sameSubscription(s)) this.deleteSubscription(s);
    };
    if (s.revoked) return terminate(ERR.Forbidden, CLIENT_ENDED);
    // The owner list is checked every round, so removing an address from OWNER_EMAILS ends its subscriptions.
    if (!owners.includes(s.principal)) return terminate(ERR.Forbidden, "Forbidden");
    if (secrets && s.refresh_before === null && s.failed_since && (s.stopped_at ?? now) - s.failed_since > DROP_AFTER_FAILING_MS) return terminate(ERR.Forbidden, "Delivery failed for too long");
    if (!s.active) return;
    if (!secrets) return this.pauseSubscription(s, "the signing secret cannot be read. Restore the earlier TOKEN_KEY, or have the client subscribe again.");
    if (s.name === "calendar.changed") return this.runCalendarSubscription(s, secrets, budget, setupCurrent, terminate);
    const pending = JSON.parse(s.pending) as Pending[];
    const args = JSON.parse(s.args) as EventArgs;
    try {
      this.adoptBinding(s);
      if (s.mail_binding !== this.mailBinding(args)) return terminate(ERR.Forbidden, "Mail account changed. Subscribe again.");
    } catch (e) {
      if (e instanceof EventError) return terminate(ERR.NotFound, e.message);
      throw e;
    }
    if (!hasArea(this.env, "mail")) return this.pauseSubscription(s, "Mail is not enabled on this server.");
    const rows = this.eventAccounts(args, false);
    const signInNeeded = this.rows().filter((r) => r.status === "reauth_needed" && (s.mail_binding === null || r.sub === this.resolve(args.account)?.sub) && this.toolOn(this.view(r), TOOL_BY_NAME.get("search")!));
    if (!rows.length) {
      const all = s.mail_binding === null;
      return this.pauseSubscription(s, signInNeeded.length ? all ? "no account can be read. One or more need signing in again." : "the account needs signing in again."
        : `reading mail is off or not allowed for ${all ? "every" : "this"} account.`);
    }
    this.resumeSubscription(s);
    let next = s.next_cursor ?? s.cursor;
    const looking = !pending.some((p) => this.queued(p, s, args) !== "hold");
    if (looking) {
      const name = s.name as EventName;
      const norm = this.normaliseCursor(name, args.account, rows, decodeCursor(next, name));
      const search = TOOL_BY_NAME.get("search")!;
      const got = await this.collectEvents(name, args, norm.cursor, 10, budget, search, (r) => this.currentSubscription(s) ? this.withdrawn(r, search) : CLIENT_ENDED);
      if (!this.currentSubscription(s)) return;
      // An account that failed stays named until it is looked at again. With many accounts a round reaches only some.
      const named = JSON.parse(s.unchecked ?? "[]") as string[];
      const unchecked = [...got.failed.map((f) => f.sub), ...signInNeeded.map((r) => r.sub), ...got.notReached.filter((sub) => named.includes(sub))];
      this.ctx.storage.sql.exec("UPDATE event_subs SET unchecked = ? WHERE id = ?", unchecked.length ? JSON.stringify([...new Set(unchecked)]) : null, s.id);
      const after = encodeCursor(got.cursor);
      const cursorAccounts = this.rows().map((r) => ({ sub: r.sub, email: r.email }));
      const before = shortCursor(s.cursor, name);
      if (norm.truncated || got.gap) pending.push({ wid: webhookId("gap"), body: JSON.stringify({ type: "gap", cursor: before }), attempts: 0, cursorAccounts });
      // The cursor in each body is safe to persist: the position before this batch, and after it on the last event.
      got.events.forEach((e, i) => pending.push({ wid: webhookId(), body: JSON.stringify({ ...e, cursor: i === got.events.length - 1 ? shortCursor(after, name) : before }), attempts: 0, accountSub: got.eventOwners[i], cursorAccounts }));
      next = after;
    }
    let outcome: "none" | "ok" | "fail" = "none";
    let error: string | null = null;
    let rejected = false;
    let exhausted = false;
    const upgradeGap = "Some queued events were skipped during upgrade because their account could not be verified.";
    const isLegacy = (p: Pending) => {
      if (!p.cursorAccounts) return true;
      if (p.accountSub) return false;
      try { return JSON.parse(p.body)?.type !== "gap"; } catch { return true; }
    };
    const hasLegacy = pending.some(isLegacy);
    const skippedLegacy = hasLegacy || s.last_error?.includes(upgradeGap);
    if (hasLegacy) {
      // A queue from before account binding cannot safely replay its bodies. Offer the last delivered
      // cursor to still-authorized accounts so the receiver can poll for any missed messages.
      const kept = pending.filter((p) => !isLegacy(p));
      pending.splice(0, pending.length, ...kept);
      const cursorAccounts = this.rows().map(({ sub, email }) => ({ sub, email }));
      pending.push({ wid: webhookId("gap"), body: JSON.stringify({ type: "gap", cursor: s.cursor }), attempts: 0, cursorAccounts });
    }
    // Preserve retry IDs even if a renewal interrupts the first delivery.
    if (pending.length && (hasLegacy || looking)) {
      this.ctx.storage.sql.exec("UPDATE event_subs SET pending = ?, next_cursor = ? WHERE id = ?", JSON.stringify(pending), next, s.id);
    }
    // These two stay beside a failure, and until a later message is delivered.
    let lasting = [s.last_error?.includes(REJECTED) ? REJECTED : null, skippedLegacy ? upgradeGap : null].filter(Boolean).join(" ") || null;
    // Deliver in order, past the messages on hold, and stop at the first failure. A 410 or 413 drops an ordinary message.
    let i = 0;
    while (i < pending.length && budget.left > 0) {
      const p = pending[i];
      const ready = this.queued(p, s, args);
      if (ready === "hold") {
        i++;
        continue;
      }
      if (ready === "drop") {
        pending.splice(i, 1);
        continue;
      }
      const { gap, body, cursor, allowed, renamed } = ready;
      const safe = new Set(p.cursorAccounts!.filter((saved) => allowed.some((r) => r.sub === saved.sub && r.email === saved.email)).map((saved) => saved.sub));
      const visible = Object.fromEntries(Object.entries(cursor.a).filter(([sub]) => safe.has(sub)));
      // Signing yields control. Recheck the event and cursor accounts just before dispatch.
      const stillAllowed = () => {
        if (!setupCurrent() || !this.currentSubscription(s)) return false;
        try {
          if (s.mail_binding !== this.mailBinding(args)) return false;
          const current = this.eventAccounts(args, false);
          return allowed.filter(r => r.sub === p.accountSub || r.sub in visible).every(saved =>
            current.some(r => r.sub === saved.sub && r.provider === saved.provider && r.email === saved.email));
        } catch { return false; }
      };
      const long = body.cursor!.length > MAX_BODY_CURSOR;
      if (renamed || long || Object.keys(visible).length !== Object.keys(cursor.a).length) p.body = JSON.stringify({ ...body, cursor: shortCursor(encodeCursor({ ...cursor, a: visible }), s.name as EventName) });
      budget.left -= 1;
      this.goOnFailing(s);
      // A client can unsubscribe or rotate the secret while the request is being signed or sent.
      const res = await deliver(s.url, secrets, s.id, p.wid, p.body, false, stillAllowed);
      const permanent = res.status === 410 || res.status === 413;
      if (res.ok || (permanent && !gap)) {
        pending.splice(i, 1);
        rejected = !res.ok;
        if (rejected && !lasting?.includes(REJECTED)) lasting = [REJECTED, lasting].filter(Boolean).join(" ");
        if (res.ok && !gap) lasting = hasLegacy ? upgradeGap : null;
        // Stored at once and whatever changed meanwhile, or the receiver would get it again.
        const queue = JSON.stringify(pending);
        if (res.ok) {
          outcome = "ok";
          this.ctx.storage.sql.exec("UPDATE event_subs SET pending = ?, last_delivery_at = ?, last_error = ?, failed_since = NULL, stopped_at = NULL WHERE id = ? AND created_at = ?", queue, Date.now(), lasting, s.id, s.created_at);
        } else {
          this.ctx.storage.sql.exec("UPDATE event_subs SET pending = ?, last_error = ? WHERE id = ? AND created_at = ?", queue, lasting, s.id, s.created_at);
        }
        if (!stillAllowed()) return;
        continue;
      }
      if (!stillAllowed()) return;
      outcome = "fail";
      error = res.error ?? "http_5xx";
      p.attempts = permanent ? MAX_ATTEMPTS : p.attempts + 1;
      exhausted = p.attempts >= MAX_ATTEMPTS && gap;
      if (exhausted) {
        error = "Gap delivery paused. Refresh the subscription to retry.";
      } else if (p.attempts >= MAX_ATTEMPTS) {
        // Leave the last confirmed cursor in place until the receiver can recover by polling.
        pending[i] = { wid: webhookId("gap"), body: JSON.stringify({ type: "gap", cursor: shortCursor(s.cursor, s.name as EventName) }), attempts: 0, accountSub: p.accountSub, cursorAccounts: p.cursorAccounts };
        error = "Mail delivery exhausted. Gap notification pending.";
      }
      break;
    }
    // The cursor clients see stays at the last fully delivered batch until this one is done.
    const cursor = pending.length ? s.cursor : next;
    // Delivery status is written with SQL expressions, so a refresh that ran meanwhile is not overwritten.
    const t = Date.now();
    const statusError = outcome === "none" && !rejected && !hasLegacy ? null : [outcome === "fail" ? error : null, lasting].filter(Boolean).join(" ") || null;
    if (outcome === "ok") {
      this.ctx.storage.sql.exec("UPDATE event_subs SET cursor = ?, next_cursor = ?, pending = ?, last_delivery_at = ?, last_error = ?, failed_since = NULL, stopped_at = NULL, active = 1 WHERE id = ?", cursor, next, JSON.stringify(pending), t, statusError, s.id);
    } else if (outcome === "fail") {
      this.ctx.storage.sql.exec(
        "UPDATE event_subs SET cursor = ?, next_cursor = ?, pending = ?, last_error = ?, failed_since = COALESCE(failed_since, ?), active = CASE WHEN ? OR COALESCE(failed_since, ?) < ? THEN 0 ELSE active END WHERE id = ?",
        cursor, next, JSON.stringify(pending), statusError, t, exhausted ? 1 : 0, t, t - 3_600_000, s.id,
      );
    } else if (statusError) {
      this.ctx.storage.sql.exec("UPDATE event_subs SET cursor = ?, next_cursor = ?, pending = ?, last_error = ? WHERE id = ?", cursor, next, JSON.stringify(pending), statusError, s.id);
    } else {
      // Quiet, so an error about a delivery stays until one succeeds. Older versions put one about the look for mail here too.
      this.ctx.storage.sql.exec("UPDATE event_subs SET cursor = ?, next_cursor = ?, pending = ?, last_error = CASE WHEN ? AND last_error LIKE ? THEN NULL ELSE last_error END WHERE id = ?", cursor, next, JSON.stringify(pending), looking ? 1 : 0, `${UNCHECKED}%`, s.id);
    }
    if (outcome !== "fail" && pending.every((p) => this.queued(p, s, args) === "hold")) this.stopFailing(s);
  }

  // What to do with a queued message now: send it, hold it while its account cannot be read, or drop it for good.
  private queued(p: Pending, s: SubRow, args: EventArgs): "hold" | "drop" | { gap: boolean; body: MailEvent & { type?: string; cursor?: string }; cursor: Cursor; allowed: Row[]; renamed: boolean } {
    let body: MailEvent & { type?: string; cursor?: string };
    let cursor: Cursor | null;
    try {
      body = JSON.parse(p.body);
      cursor = typeof body.cursor === "string" ? decodeCursor(body.cursor, s.name as EventName) : null;
    } catch {
      return "drop";
    }
    const gap = !body.eventId && body.type === "gap";
    if (!cursor || !p.cursorAccounts || (!body.eventId && !gap)) return "drop";
    let allowed: Row[] = [];
    try { allowed = this.eventAccounts(args, false); } catch (e) { if (!(e instanceof EventError)) throw e; }
    const account = p.accountSub ? this.row(p.accountSub) : undefined;
    // A notice that stands for one account's message would leave out that account's position while it cannot be read.
    if (gap) return p.accountSub && !account ? "drop" : !allowed.length || (account && !allowed.some((r) => r.sub === account.sub)) ? "hold" : { gap, body, cursor, allowed, renamed: false };
    if (!account || !body.data || account.email !== body.data.accountEmail) return "drop";
    if (!allowed.some((r) => r.sub === account.sub)) return "hold";
    const renamed = account.alias !== body.data.account;
    body.data.account = account.alias;
    return { gap, body, cursor, allowed, renamed };
  }
}

type AccountInput = { sub: string; email: string; refreshToken?: string; scopes: string[]; provider?: Provider; photoUrl?: string; meta?: ZohoMeta; chatEligible?: boolean };
type Address = { emailAddress?: { name?: string; address?: string } };
type Pending = { wid: string; body: string; attempts: number; accountSub?: string; cursorAccounts?: { sub: string; email: string }[] };
type SubRow = {
  id: string;
  mail_binding: string | null;
  client_id: string | null;
  revoked: number;
  principal: string;
  url: string;
  name: string;
  args: string;
  secret: string;
  iv: string;
  key_version: number;
  refresh_before: number | null;
  cursor: string;
  // Where the next look for mail starts. `cursor` stays behind it while deliveries are pending.
  next_cursor: string | null;
  pending: string;
  active: number;
  last_delivery_at: number | null;
  last_error: string | null;
  failed_since: number | null;
  stopped_at: number | null;
  // Why the subscription waits, null when it does not.
  paused: string | null;
  // Ids of the accounts whose mail could not be looked at, as JSON.
  unchecked: string | null;
  created_at: number;
  prev_secret: string | null;
  prev_iv: string | null;
  prev_key_version: number | null;
  prev_until: number | null;
};
// Subrequests still available in this round (see subrequestBudget in env.ts). Each step subtracts what it spends.
type Budget = { left: number };
// When to look next at the sign-ins of webhook clients, the subscriptions whose client was missing at the last look, and until when a look may still see old grants.
type GrantCheck = { at: number; missing: string[]; unsure?: number };
// The newest grant of each client that signed in during the last minutes.
type SignIns = Record<string, { grant: string; at: number }>;
type NewMailInput = { account: string; cursor?: string; kind: "received" | "sent"; since_minutes?: number; max_results: number };
type Item = MailEvent["data"] & { t: number; id: string };
/** JSON-RPC result or error returned to mcp.ts for events/* calls. */
export type RpcOut = { result: Record<string, unknown> } | { error: { code: number; message: string; data?: Record<string, unknown> } };

// The cursor for a message body. Seen ids only spare the receiver a few repeats, which it can tell by eventId, so a long list is left out.
function shortCursor(encoded: string, name: EventName): string {
  const cursor = encoded.length > MAX_BODY_CURSOR ? decodeCursor(encoded, name) : null;
  return cursor ? encodeCursor({ ...cursor, a: Object.fromEntries(Object.entries(cursor.a).map(([sub, p]) => [sub, { ...p, s: [] }])) }) : encoded;
}

// EventError keeps its own code; anything else is logged and sent as a generic internal error.
function rpcError(e: unknown): RpcOut {
  if (e instanceof EventError) return { error: { code: e.code, message: e.message, ...(e.data ? { data: e.data } : {}) } };
  console.error("events failure", errorClass(e));
  return { error: { code: -32603, message: "Internal error" } };
}

// The least an account can use: a token refresh, one page and one message.
const MIN_EVENT_SHARE = 3;

// What one account may spend in a look for new mail: a token refresh, list pages, then one call per
// new Gmail message. A share of 6 or more gives 4 pages and the rest to messages. A smaller share
// (many accounts, or a webhook round where earlier subscriptions spent the budget) gives 1 page, as
// most looks need no more, so a Gmail gap is reported from 100 mails in the window instead of 400. Null
// when the share cannot cover one page and one message.
function eventShare(left: number, accounts: number): { pages: number; cap: number } | null {
  const share = Math.floor(left / Math.max(1, accounts));
  if (share < MIN_EVENT_SHARE) return null;
  const pages = share < 6 ? 1 : 4;
  return { pages, cap: Math.min(10, share - 1 - pages) };
}
