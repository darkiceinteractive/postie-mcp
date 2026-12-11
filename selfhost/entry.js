import worker from "./worker.js";
import { kvBinding } from "./kv.js";
import { safeAssetPath } from "./path-guard.js";

export { Hub } from "./worker.js";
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
    wrapped.set(env, e);
  }
  return e;
}

export default {
  fetch(request, env, ctx) {
    // workerd accepts any Host header, so links, redirects and the Origin check must come from PUBLIC_URL, not the request.
    if (!env.PUBLIC_URL) return new Response("Set PUBLIC_URL to this server's public HTTPS address, then restart.", { status: 503 });
    return worker.fetch(request, withBindings(env), ctx);
  },
};
