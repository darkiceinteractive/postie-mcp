import { DurableObject } from "cloudflare:workers";
import { decryptToken, encryptToken, toB64 } from "./crypto";
import { missingSecrets, subrequestBudget, type Env } from "./env";
import { GmailClient, GmailError, ReauthRequired, TokenCache } from "./gmail";
import { revokeToken } from "./google";
import { type Folders, GraphClient, GraphError } from "./graph";
import {
  MS_BASE_SCOPES,
  MS_SCOPES,
  MS_SIGN_IN_SCOPES,
  MicrosoftAuthError,
  exchangeMicrosoftCode,
  hasMsScope,
  microsoftIdentity,
  normaliseScopes,
  refreshMicrosoftToken,
  type MicrosoftClient,
} from "./microsoft";
import { MimeError } from "./mime";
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
  BASE_SCOPES,
  GROUPS,
  MAX_FAN_OUT,
  SCOPES,
  TOOL_BY_NAME,
  TOOLS,
  ToolError,
  type AccountSummary,
  type Group,
  type Provider,
  type ToolCtx,
  type ToolDef,
} from "./tools";

export type Status = "ok" | "needs_scopes" | "reauth_needed";

export interface AccountView {
  sub: string;
  email: string;
  provider: Provider;
  alias: string;
  isDefault: boolean;
  status: Status;
  scopes: string[];
  groups: Record<Group, boolean>;
  tools: Record<string, boolean>;
}

export interface CheckResult {
  status: Status;
  error?: string;
}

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
  status: Status;
  group_switches: string;
  tool_switches: string;
  created_at: number;
  photo_url: string | null;
};

const ALIAS_RE = /^[a-z0-9][a-z0-9._-]{0,31}$/i;
const RESERVED_ALIASES = new Set(["all", "default"]);

export function hasScope(granted: string[], required: string): boolean {
  if (granted.includes(required)) return true;
  return required === SCOPES.read && granted.includes(SCOPES.modify);
}

// Graph permission for a tool: its own msScope, else the one that matches its Gmail scope.
const MS_FOR_GOOGLE: Record<string, string> = {
  [SCOPES.read]: MS_SCOPES.read,
  [SCOPES.modify]: MS_SCOPES.readWrite,
  [SCOPES.compose]: MS_SCOPES.readWrite,
  [SCOPES.settings]: MS_SCOPES.settingsWrite,
};
export const msScopeFor = (def: ToolDef): string | null => def.msScope ?? (def.scope ? MS_FOR_GOOGLE[def.scope] ?? def.scope : null);

const baseScopesOk = (provider: Provider, scopes: string[]) =>
  provider === "microsoft" ? MS_BASE_SCOPES.every((s) => hasMsScope(scopes, s)) : BASE_SCOPES.every((s) => hasScope(scopes, s));

export interface MicrosoftState {
  configured: boolean;
  // Set from MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET, so the page cannot change it.
  fromEnv: boolean;
  clientId: string;
}

const MS_CLIENT_ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const MS_CLIENT_SECRET_RE = /^[\x21-\x7e]{10,200}$/;
// Additional data bound into the sealed client secret, so it cannot be swapped with a refresh token.
const MS_SECRET_AAD = "provider-config:microsoft";

const defaultGroups = (): Record<Group, boolean> =>
  Object.fromEntries(Object.entries(GROUPS).map(([g, v]) => [g, v.defaultOn])) as Record<Group, boolean>;

const fail = (text: string): CallResult => ({ ok: false, text });

const SETUP_WINDOW_MS = 3600_000;
const SETUP_MAX_FAILURES = 10;
// Wrong codes are counted per caller address, so a stranger guessing cannot lock the owner out.
// The total across all addresses is capped as well.
const SETUP_MAX_FAILURES_TOTAL = 100;

export class Hub extends DurableObject<Env> {
  private tokens = new Map<string, TokenCache>();
  private folders = new Map<string, { value?: Folders }>();
  private checks = new Map<string, Promise<CheckResult>>();
  private config: ConfigCache | null = null;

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
    ctx.storage.sql.exec("DROP TABLE IF EXISTS setup_failures");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS setup_attempts (at INTEGER NOT NULL, ip TEXT NOT NULL)");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS setup_meta (k TEXT PRIMARY KEY, v TEXT NOT NULL)");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS provider_config (provider TEXT PRIMARY KEY, client_id TEXT NOT NULL, secret TEXT NOT NULL, iv TEXT NOT NULL, key_version INTEGER NOT NULL)");
    const cols = ctx.storage.sql.exec<{ name: string }>("PRAGMA table_info(accounts)").toArray();
    if (!cols.some((c) => c.name === "provider")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN provider TEXT NOT NULL DEFAULT 'google'");
    if (!cols.some((c) => c.name === "photo_url")) ctx.storage.sql.exec("ALTER TABLE accounts ADD COLUMN photo_url TEXT");
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS photos (sub TEXT PRIMARY KEY, type TEXT NOT NULL, data BLOB, fetched_at INTEGER NOT NULL)");
  }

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

  markClaimed(): void {
    this.ctx.storage.sql.exec("INSERT OR IGNORE INTO setup_meta (k, v) VALUES ('claimed', '1')");
  }

  private claimed(): boolean {
    return this.ctx.storage.sql.exec("SELECT 1 FROM setup_meta WHERE k = 'claimed'").toArray().length > 0;
  }

  // `signedIn` is the Worker's verdict on the request's owner session.
  async saveSetup(input: SetupInput, signedIn: boolean, ip = ""): Promise<SetupResult> {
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
    sql.exec("DELETE FROM setup_attempts WHERE rowid = ?", attempt);
    // Once an owner has signed in, the code alone may not change a working setup. A setup nobody
    // can sign in to (for example after SETUP_CODE changed) is open to the code holder again.
    if (this.claimed() && !missingSecrets(await this.live()).length && !signedIn) return { error: "sign_in_required", status: 401 };
    const checked = validateSetup(input);
    if ("error" in checked) return { error: checked.error, status: 400 };
    const row = this.setupRow();
    const stored = row ? await decryptConfig(code, row) : null;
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
    return {
      sub: r.sub,
      email: r.email,
      provider: r.provider,
      alias: r.alias,
      isDefault: r.is_default === 1,
      status: r.status,
      scopes: r.scopes.split(" ").filter(Boolean),
      groups: { ...defaultGroups(), ...JSON.parse(r.group_switches) },
      tools: JSON.parse(r.tool_switches),
    };
  }

  private toolOn(a: AccountView, def: ToolDef): boolean {
    return a.groups[def.group] && (a.tools[def.name] ?? true);
  }

  private gate(a: AccountView, def: ToolDef): string | null {
    if (a.status === "reauth_needed") return "the account must be linked again (reauth_needed)";
    if (a.provider === "microsoft" && !def.outlook) return `${def.name} is not available for Microsoft accounts`;
    if (!this.toolOn(a, def)) return `${def.name} is switched off for this account`;
    if (a.provider === "microsoft") {
      const need = msScopeFor(def);
      if (need && !hasMsScope(a.scopes, need)) return `Microsoft has not granted ${need} for this account (needs_scopes); link it again and allow it`;
      return null;
    }
    if (def.scope && !hasScope(a.scopes, def.scope)) return `Google has not granted ${def.scope} for this account (needs_scopes); link it again and allow it`;
    return null;
  }

  // The Microsoft app's client id and secret: env wins, else the values the owner saved on the page.
  private async microsoftClient(env: Env): Promise<MicrosoftClient | null> {
    if (env.MICROSOFT_CLIENT_ID && env.MICROSOFT_CLIENT_SECRET) return { clientId: env.MICROSOFT_CLIENT_ID, clientSecret: env.MICROSOFT_CLIENT_SECRET };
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
    return { configured: !!client, fromEnv, clientId: client?.clientId ?? "" };
  }

  async saveMicrosoftClient(clientId: string, clientSecret: string): Promise<{ ok: true } | { error: string }> {
    const env = await this.live();
    if (env.MICROSOFT_CLIENT_ID && env.MICROSOFT_CLIENT_SECRET) return { error: "set_in_env" };
    const id = clientId.trim();
    const secret = clientSecret.trim();
    if (!MS_CLIENT_ID_RE.test(id)) return { error: "bad_client_id" };
    if (!MS_CLIENT_SECRET_RE.test(secret)) return { error: "bad_client_secret" };
    const sealed = await encryptToken(env.TOKEN_KEY, secret, MS_SECRET_AAD);
    this.ctx.storage.sql.exec("INSERT OR REPLACE INTO provider_config (provider, client_id, secret, iv, key_version) VALUES ('microsoft', ?, ?, ?, ?)", id, sealed.ciphertext, sealed.iv, sealed.keyVersion);
    // Cached access tokens were issued to the old client; refresh with the new one.
    for (const r of this.rows()) if (r.provider === "microsoft") this.tokens.delete(r.sub);
    return { ok: true };
  }

  // The code is exchanged here so the client secret never leaves the Durable Object.
  async linkMicrosoft(code: string, redirectUri: string, scopes: string[]): Promise<{ account: AccountView } | { error: string }> {
    const env = await this.live();
    const client = await this.microsoftClient(env);
    if (!client) return { error: "microsoft_not_set_up" };
    try {
      const tokens = await exchangeMicrosoftCode(env, client, code, redirectUri, scopes);
      const identity = await microsoftIdentity(env, tokens.access_token);
      const account = await this.upsertAccount({
        sub: identity.sub,
        email: identity.email,
        refreshToken: tokens.refresh_token,
        scopes: normaliseScopes(tokens.scope),
        provider: "microsoft",
      });
      this.folders.delete(identity.sub);
      return { account };
    } catch (e) {
      if (e instanceof MicrosoftAuthError) return { error: e.code };
      console.error("microsoft link failure", e instanceof Error ? e.message : e);
      return { error: "failed" };
    }
  }

  listAccounts(): AccountView[] {
    return this.rows().map((r) => this.view(r));
  }

  async upsertAccount(input: { sub: string; email: string; refreshToken?: string; scopes: string[]; provider?: Provider; photoUrl?: string }): Promise<AccountView> {
    const existing = this.row(input.sub);
    const provider: Provider = input.provider ?? "google";
    const scopesOk = baseScopesOk(provider, input.scopes);
    // Without a new refresh token the stored one is unchanged, so a dead one stays dead.
    const status: Status = existing?.status === "reauth_needed" && !input.refreshToken ? "reauth_needed" : scopesOk ? "ok" : "needs_scopes";
    const scopes = input.scopes.join(" ");
    const { TOKEN_KEY } = await this.live();
    this.tokens.delete(input.sub);
    this.ctx.storage.sql.exec("DELETE FROM photos WHERE sub = ?", input.sub);
    if (existing) {
      const sealed = input.refreshToken ? await encryptToken(TOKEN_KEY, input.refreshToken, input.sub) : null;
      this.ctx.storage.sql.exec(
        `UPDATE accounts SET email = ?, scopes = ?, status = ?${sealed ? ", refresh_token = ?, iv = ?, key_version = ?" : ""} WHERE sub = ?`,
        ...[input.email, scopes, status, ...(sealed ? [sealed.ciphertext, sealed.iv, sealed.keyVersion] : []), input.sub],
      );
    } else {
      if (!input.refreshToken) throw new Error(`${provider === "microsoft" ? "Microsoft" : "Google"} returned no refresh token`);
      const sealed = await encryptToken(TOKEN_KEY, input.refreshToken, input.sub);
      const first = this.rows().length === 0;
      this.ctx.storage.sql.exec(
        "INSERT INTO accounts (sub,email,alias,is_default,refresh_token,iv,key_version,scopes,status,group_switches,tool_switches,created_at,provider) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
        input.sub, input.email, this.freeAlias(input.email), first ? 1 : 0, sealed.ciphertext, sealed.iv, sealed.keyVersion,
        scopes, status, JSON.stringify(defaultGroups()), "{}", Date.now(), provider,
      );
    }
    if (input.photoUrl) this.ctx.storage.sql.exec("UPDATE accounts SET photo_url = ? WHERE sub = ?", input.photoUrl, input.sub);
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

  setDefault(sub: string): void {
    if (!this.row(sub)) throw new Error("No such account");
    this.ctx.storage.sql.exec("UPDATE accounts SET is_default = (sub = ?)", sub);
  }

  setSwitch(sub: string, target: { group: Group } | { tool: string }, on: boolean): AccountView {
    const r = this.row(sub);
    if (!r) throw new Error("No such account");
    if ("group" in target) {
      if (!(target.group in GROUPS)) throw new Error("Unknown group");
      const groups = { ...JSON.parse(r.group_switches), [target.group]: on };
      this.ctx.storage.sql.exec("UPDATE accounts SET group_switches = ? WHERE sub = ?", JSON.stringify(groups), sub);
    } else {
      if (!TOOL_BY_NAME.has(target.tool)) throw new Error("Unknown tool");
      const tools = { ...JSON.parse(r.tool_switches), [target.tool]: on };
      this.ctx.storage.sql.exec("UPDATE accounts SET tool_switches = ? WHERE sub = ?", JSON.stringify(tools), sub);
    }
    return this.view(this.row(sub)!);
  }

  async removeAccount(sub: string): Promise<{ revoked: boolean }> {
    const r = this.row(sub);
    if (!r) throw new Error("No such account");
    let revoked = false;
    // Microsoft has no endpoint for an app to revoke one refresh token; the owner removes the app's access in their account.
    if (r.provider !== "microsoft") {
      try {
        const env = await this.live();
        revoked = await revokeToken(env, await decryptToken(env.TOKEN_KEY, { ciphertext: r.refresh_token, iv: r.iv, keyVersion: r.key_version }, r.sub));
      } catch {
        revoked = false;
      }
    }
    this.tokens.delete(sub);
    this.folders.delete(sub);
    this.ctx.storage.sql.exec("DELETE FROM accounts WHERE sub = ?", sub);
    this.ctx.storage.sql.exec("DELETE FROM photos WHERE sub = ?", sub);
    if (r.is_default) this.ctx.storage.sql.exec("UPDATE accounts SET is_default = 1 WHERE sub = (SELECT sub FROM accounts ORDER BY alias LIMIT 1)");
    return { revoked };
  }

  listEnabledTools(): string[] {
    const accounts = this.listAccounts();
    return TOOLS.filter((t) => (t.noAccount ? accounts.length === 0 || accounts.some((a) => this.toolOn(a, t)) : accounts.some((a) => this.gate(a, t) === null))).map((t) => t.name);
  }

  private markReauth(sub: string) {
    this.ctx.storage.sql.exec("UPDATE accounts SET status = 'reauth_needed' WHERE sub = ?", sub);
    this.tokens.delete(sub);
  }

  private tokenCache(r: Row, env: Env): TokenCache {
    let cache = this.tokens.get(r.sub);
    if (!cache) {
      const stored = () => {
        const cur = this.row(r.sub);
        if (!cur) throw new ToolError("Account was removed");
        return decryptToken(env.TOKEN_KEY, { ciphertext: cur.refresh_token, iv: cur.iv, keyVersion: cur.key_version }, cur.sub);
      };
      // A failed save must not throw away the access token just issued; the old refresh token stays usable for a while.
      const onRotate = async (refreshToken: string) => {
        try {
          if (!this.row(r.sub)) return;
          const sealed = await encryptToken(env.TOKEN_KEY, refreshToken, r.sub);
          this.ctx.storage.sql.exec("UPDATE accounts SET refresh_token = ?, iv = ?, key_version = ? WHERE sub = ?", sealed.ciphertext, sealed.iv, sealed.keyVersion, r.sub);
        } catch (e) {
          console.error("could not store a rotated refresh token", e instanceof Error ? e.message : e);
        }
      };
      const issue =
        r.provider === "microsoft"
          ? async (refreshToken: string) => {
              const client = await this.microsoftClient(env);
              if (!client) throw new ToolError("The Microsoft app is not set up on this server");
              const cur = this.row(r.sub);
              const granted = normaliseScopes(cur?.scopes).filter((s) => !MS_SIGN_IN_SCOPES.includes(s.toLowerCase()) && s.toLowerCase() !== "profile");
              return refreshMicrosoftToken(env, client, refreshToken, granted.length ? granted : MS_BASE_SCOPES);
            }
          : undefined;
      cache = new TokenCache(env, stored, { issue, onRotate });
      this.tokens.set(r.sub, cache);
    }
    return cache;
  }

  private clientFor(r: Row, env: Env, retryOn401 = true): GmailClient {
    return new GmailClient(env, this.tokenCache(r, env), retryOn401);
  }

  private graphFor(r: Row, env: Env, retryOn401 = true): GraphClient {
    let folders = this.folders.get(r.sub);
    if (!folders) this.folders.set(r.sub, (folders = {}));
    return new GraphClient(env, this.tokenCache(r, env), folders, retryOn401);
  }

  private summaries(): AccountSummary[] {
    return this.listAccounts().map((a) => ({ alias: a.alias, email: a.email, provider: a.provider, isDefault: a.isDefault, status: a.status }));
  }

  private resolve(ref: string): Row | undefined {
    const all = this.rows();
    if (ref.toLowerCase() === "default") return all.find((r) => r.is_default === 1);
    const q = ref.toLowerCase();
    return all.find((r) => r.alias.toLowerCase() === q) ?? all.find((r) => r.email.toLowerCase() === q);
  }

  private async runOn(r: Row, def: ToolDef, args: unknown, baseUrl: string, retryOn401 = true): Promise<unknown> {
    const reason = this.gate(this.view(r), def);
    if (reason) throw new ToolError(`Refused for ${r.alias}: ${reason}`);
    const env = await this.live();
    const ms = r.provider === "microsoft";
    const none = new Proxy({}, { get: () => { throw new ToolError("This tool needs a Google account"); } }) as GmailClient;
    const ctx: ToolCtx = {
      gmail: ms ? none : this.clientFor(r, env, retryOn401),
      graph: ms ? this.graphFor(r, env, retryOn401) : undefined,
      provider: r.provider,
      alias: r.alias,
      email: r.email,
      accounts: this.summaries(),
      baseUrl,
    };
    try {
      return await (ms ? def.outlook! : def.handler)(ctx, args);
    } catch (e) {
      if (e instanceof ReauthRequired) {
        this.markReauth(r.sub);
        throw new ToolError(`${r.alias}: ${e.message} (status reauth_needed)`);
      }
      throw e;
    }
  }

  async callTool(name: string, args: unknown, baseUrl: string): Promise<CallResult> {
    const def = TOOL_BY_NAME.get(name);
    if (!def) return fail(`Unknown tool: ${name}`);
    const parsed = def.input.safeParse(args ?? {});
    if (!parsed.success) return fail(`Invalid arguments: ${parsed.error.issues.map((i) => `${i.path.join(".") || "input"}: ${i.message}`).join("; ")}`);
    const input = parsed.data as { account?: string };
    try {
      if (def.noAccount) {
        const accounts = this.listAccounts();
        if (accounts.length > 0 && !accounts.some((a) => this.toolOn(a, def))) return fail(`${name} is switched off`);
        const none = new Proxy({}, { get: () => { throw new ToolError("This tool has no account"); } }) as GmailClient;
        return { ok: true, text: JSON.stringify(await def.handler({ gmail: none, provider: "google", alias: "", email: "", accounts: this.summaries(), baseUrl }, input)) };
      }
      if (input.account?.toLowerCase() === "all") {
        if (!def.allowAll) return fail(`${name} does not accept account "all"`);
        return { ok: true, text: JSON.stringify(await this.fanOut(def, input, baseUrl)) };
      }
      const r = this.resolve(input.account ?? "");
      if (!r) return fail(`No account matches "${input.account}". Call list_accounts for the aliases.`);
      return { ok: true, text: JSON.stringify(await this.runOn(r, def, input, baseUrl)) };
    } catch (e) {
      return fail(this.describe(e));
    }
  }

  private describe(e: unknown): string {
    if (e instanceof ToolError || e instanceof MimeError) return e.message;
    if (e instanceof GmailError) return `Gmail API error ${e.status}: ${e.message}`;
    if (e instanceof GraphError) return `Microsoft Graph error ${e.status}: ${e.message}`;
    if (e instanceof MicrosoftAuthError) return e.message;
    console.error("tool failure", e instanceof Error ? e.message : e);
    return "Unexpected error";
  }

  // Reports only whether Google still accepts the stored grant; never returns mailbox data.
  // The account's own picture, fetched once and kept: a week when there is one, a day when there is none.
  async accountPhoto(sub: string): Promise<{ type: string; bytes: ArrayBuffer } | null> {
    const r = this.row(sub);
    if (!r) return null;
    const cached = this.ctx.storage.sql.exec<{ type: string; data: ArrayBuffer | null; fetched_at: number }>("SELECT type, data, fetched_at FROM photos WHERE sub = ?", sub).toArray()[0];
    if (cached && Date.now() - cached.fetched_at < (cached.data ? 7 : 1) * 86_400_000) return cached.data ? { type: cached.type, bytes: cached.data } : null;
    let photo: { type: string; bytes: ArrayBuffer } | null = null;
    try {
      if (r.provider === "microsoft") {
        const g = this.graphFor(r, await this.live(), false);
        // Personal accounts may not offer sized photos, so fall back to the stored one.
        photo = await g
          .request<{ type: string; bytes: ArrayBuffer }>("GET", "photos/96x96/$value", { binary: true })
          .catch((e) => (e instanceof GraphError && e.status !== 401 ? g.request<{ type: string; bytes: ArrayBuffer }>("GET", "photo/$value", { binary: true }) : Promise.reject(e)));
      } else if (r.photo_url) {
        const res = await fetch(r.photo_url.replace(/=s\d+(-c)?$/, "") + "=s96-c");
        if (res.ok) photo = { type: res.headers.get("content-type") ?? "", bytes: await res.arrayBuffer() };
        else await res.body?.cancel();
      }
    } catch (e) {
      if (e instanceof ReauthRequired) return null;
      photo = null;
    }
    if (photo && (!/^image\/(jpeg|png|gif|webp)$/.test(photo.type) || photo.bytes.byteLength > 256_000)) photo = null;
    this.ctx.storage.sql.exec(
      "INSERT INTO photos (sub, type, data, fetched_at) VALUES (?,?,?,?) ON CONFLICT(sub) DO UPDATE SET type = excluded.type, data = excluded.data, fetched_at = excluded.fetched_at",
      sub, photo?.type ?? "", photo?.bytes ?? null, Date.now(),
    );
    return photo;
  }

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
    try {
      if (r.provider === "microsoft") await this.graphFor(r, await this.live()).request("GET", "mailFolders/inbox", { query: { $select: "id" } });
      else await this.clientFor(r, await this.live()).request("GET", "profile");
    } catch (e) {
      if (e instanceof ReauthRequired) {
        this.markReauth(sub);
        return { status: "reauth_needed" };
      }
      const error =
        e instanceof GmailError ? `Gmail answered ${e.status}`
        : e instanceof GraphError && e.status === 404 ? "This Microsoft account has no mailbox"
        : e instanceof GraphError ? `Microsoft Graph answered ${e.status}`
        : e instanceof ToolError ? e.message
        : r.provider === "microsoft" ? "Could not reach Microsoft" : "Could not reach Google";
      return { status: this.row(sub)?.status ?? r.status, error };
    }
    const cur = this.row(sub) ?? r;
    if (cur.status === "reauth_needed") {
      const status: Status = baseScopesOk(cur.provider, cur.scopes.split(" ")) ? "ok" : "needs_scopes";
      this.ctx.storage.sql.exec("UPDATE accounts SET status = ? WHERE sub = ?", status, sub);
      return { status };
    }
    return { status: cur.status };
  }

  private async fanOut(def: ToolDef, input: unknown, baseUrl: string) {
    const results: unknown[] = [];
    const errors: { account: string; error: string }[] = [];
    const eligible: Row[] = [];
    for (const r of this.rows()) {
      const reason = this.gate(this.view(r), def);
      if (reason) errors.push({ account: r.alias, error: reason });
      else if (eligible.length < MAX_FAN_OUT) eligible.push(r);
      else errors.push({ account: r.alias, error: `skipped: fan-out is capped at ${MAX_FAN_OUT} accounts` });
    }
    let args = input;
    let limit: number | undefined;
    const asked = (input as { max_results?: number }).max_results;
    if (def.budgeted && typeof asked === "number" && eligible.length > 0) {
      // Per account: 1 list call, 1 call per thread, and up to 1 token refresh.
      const cap = Math.max(1, Math.floor(subrequestBudget(this.env) / eligible.length) - 2);
      if (cap < asked) {
        limit = cap;
        args = { ...(input as object), max_results: cap };
      }
    }
    const settled = await Promise.allSettled(eligible.map((r) => this.runOn(r, def, args, baseUrl, !def.budgeted)));
    settled.forEach((s, i) => {
      if (s.status === "fulfilled") results.push(s.value);
      else errors.push({ account: eligible[i].alias, error: this.describe(s.reason) });
    });
    if (limit === undefined) return { results, errors };
    return {
      results,
      errors,
      limited_to: limit,
      note: `Results are limited to ${limit} per account to stay within request limits. Search one account by name for more.`,
    };
  }
}
