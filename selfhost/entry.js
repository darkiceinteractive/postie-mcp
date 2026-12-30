import worker, { Hub as BaseHub } from "./worker.js";
import { kvBinding } from "./kv.js";
import { publicOrigin, safeAssetPath } from "./path-guard.js";

export { KvStore } from "./kv.js";

const TYPES = {
  html: "text/html; charset=utf-8",
  js: "text/javascript; charset=utf-8",
  css: "text/css; charset=utf-8",
  json: "application/json",
  svg: "image/svg+xml",
  png: "image/png",
  ico: "image/x-icon",
  txt: "text/plain; charset=utf-8",
};

function assets(disk) {
  return {
    async fetch(request) {
      const url = new URL(request.url);
      if (safeAssetPath(url.pathname) === null) return new Response("Not found", { status: 404 });
      if (url.pathname === "/") url.pathname = "/index.html";
      if (url.pathname === "/privacy") url.pathname = "/privacy.html";
      const res = await disk.fetch(new Request(url, request));
      if (res.status !== 200) return res;
      const ext = url.pathname.split(".").pop();
      const out = new Response(res.body, res);
      out.headers.set("content-type", TYPES[ext] ?? "application/octet-stream");
      return out;
    },
  };
}

const wrapped = new WeakMap();

function withBindings(env) {
  let e = wrapped.get(env);
  if (!e) {
    e = { ...env, OAUTH_KV: kvBinding(env.KV_STORE), ASSETS: assets(env.DISK_ASSETS) };
    // workerd gives unset fromEnvironment bindings a null value. Workers omits them.
    for (const key of Object.keys(e)) if (e[key] === null) delete e[key];
    wrapped.set(env, e);
  }
  return e;
}

export class Hub extends BaseHub {
  constructor(ctx, env) {
    super(ctx, withBindings(env));
  }
}

export default {
  fetch(request, env, ctx) {
    // workerd accepts any Host header, so links, redirects and the Origin check must come from PUBLIC_URL, not the request.
    if (!env.PUBLIC_URL) return new Response("Set PUBLIC_URL to this server's public HTTPS address, then restart.", { status: 503 });
    const origin = publicOrigin(env.PUBLIC_URL);
    if (!origin) return new Response("PUBLIC_URL must be a full address, such as https://mail.example.com. Correct it, then restart.", { status: 503 });
    // TLS ends in front of workerd, so it sees http, and the sign-in library takes its issuer and token audience from the request URL.
    // Only the path and query are kept: resolved against a base, a path starting with // would become another host.
    const { pathname, search } = new URL(request.url);
    return worker.fetch(new Request(origin + pathname + search, request), withBindings(env), ctx);
  },
};
