import { DurableObject } from "cloudflare:workers";

export class KvStore extends DurableObject {
  constructor(ctx, env) {
    super(ctx, env);
    ctx.storage.sql.exec("CREATE TABLE IF NOT EXISTS kv (key TEXT PRIMARY KEY, value TEXT NOT NULL, expiration INTEGER, metadata TEXT)");
  }
  get(key) {
    const row = this.ctx.storage.sql.exec("SELECT value, expiration FROM kv WHERE key = ?", key).toArray()[0];
    if (!row) return null;
    if (row.expiration && row.expiration <= Date.now() / 1000) {
      this.ctx.storage.sql.exec("DELETE FROM kv WHERE key = ?", key);
      return null;
    }
    return row.value;
  }
  put(key, value, expiration, metadata) {
    this.ctx.storage.sql.exec(
      "INSERT INTO kv (key, value, expiration, metadata) VALUES (?, ?, ?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value, expiration = excluded.expiration, metadata = excluded.metadata",
      key, value, expiration ?? null, metadata === undefined ? null : JSON.stringify(metadata),
    );
  }
  delete(key) {
    this.ctx.storage.sql.exec("DELETE FROM kv WHERE key = ?", key);
  }
  list(prefix, limit, cursor) {
    const rows = this.ctx.storage.sql
      .exec("SELECT key, expiration, metadata FROM kv WHERE key > ? AND substr(key, 1, ?) = ? AND (expiration IS NULL OR expiration > ?) ORDER BY key LIMIT ?", cursor ?? "", prefix.length, prefix, Date.now() / 1000, limit + 1)
      .toArray();
    const page = rows.slice(0, limit);
    const complete = rows.length <= limit;
    return {
      keys: page.map((r) => ({ name: r.key, ...(r.expiration ? { expiration: r.expiration } : {}), ...(r.metadata ? { metadata: JSON.parse(r.metadata) } : {}) })),
      list_complete: complete,
      cursor: complete ? undefined : page[page.length - 1].key,
    };
  }
}

export function kvBinding(ns) {
  const store = () => ns.get(ns.idFromName("kv"));
  return {
    async get(key, opts) {
      const type = typeof opts === "string" ? opts : opts?.type ?? "text";
      const value = await store().get(key);
      if (value === null) return null;
      return type === "json" ? JSON.parse(value) : value;
    },
    async put(key, value, opts = {}) {
      const expiration = opts.expiration ?? (opts.expirationTtl ? Math.floor(Date.now() / 1000) + opts.expirationTtl : undefined);
      await store().put(key, typeof value === "string" ? value : String(value), expiration, opts.metadata);
    },
    async delete(key) {
      await store().delete(key);
    },
    async list(opts = {}) {
      return store().list(opts.prefix ?? "", opts.limit ?? 1000, opts.cursor);
    },
  };
}
