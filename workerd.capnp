using Workerd = import "/workerd/workerd.capnp";

# Self-host config: the same bundle as the Cloudflare deploy, on standalone workerd.
# Paths are those inside the container; override with --directory-path name=path.
const config :Workerd.Config = (
  services = [
    (name = "main", worker = .mainWorker),
    (name = "assets", disk = (path = "/app/public")),
    (name = "state", disk = (path = "/data", writable = true)),
  ],
  sockets = [(name = "http", address = "*:8787", http = (), service = "main")],
);

const mainWorker :Workerd.Worker = (
  modules = [
    (name = "entry.js", esModule = embed "selfhost/entry.js"),
    (name = "worker.js", esModule = embed "dist/worker.js"),
    (name = "kv.js", esModule = embed "selfhost/kv.js"),
    (name = "path-guard.js", esModule = embed "selfhost/path-guard.js"),
  ],
  compatibilityDate = "2026-11-01",
  compatibilityFlags = ["global_fetch_strictly_public"],
  durableObjectNamespaces = [
    (className = "Hub", uniqueKey = "hub", enableSql = true),
    (className = "KvStore", uniqueKey = "kv", enableSql = true),
  ],
  durableObjectStorage = (localDisk = "state"),
  bindings = [
    (name = "HUB", durableObjectNamespace = "Hub"),
    (name = "KV_STORE", durableObjectNamespace = "KvStore"),
    (name = "DISK_ASSETS", service = "assets"),
    (name = "OWNER_EMAILS", fromEnvironment = "OWNER_EMAILS"),
    (name = "TOKEN_KEY", fromEnvironment = "TOKEN_KEY"),
    (name = "GOOGLE_CLIENT_ID", fromEnvironment = "GOOGLE_CLIENT_ID"),
    (name = "GOOGLE_CLIENT_SECRET", fromEnvironment = "GOOGLE_CLIENT_SECRET"),
    (name = "SETUP_CODE", fromEnvironment = "SETUP_CODE"),
    (name = "PUBLIC_URL", fromEnvironment = "PUBLIC_URL"),
    (name = "GMAIL_API_BASE", fromEnvironment = "GMAIL_API_BASE"),
    (name = "GOOGLE_API_BASE", fromEnvironment = "GOOGLE_API_BASE"),
    (name = "CHAT_API_BASE", fromEnvironment = "CHAT_API_BASE"),
    (name = "GOOGLE_OAUTH_BASE", fromEnvironment = "GOOGLE_OAUTH_BASE"),
    (name = "GOOGLE_AUTH_URL", fromEnvironment = "GOOGLE_AUTH_URL"),
    (name = "MICROSOFT_CLIENT_ID", fromEnvironment = "MICROSOFT_CLIENT_ID"),
    (name = "MICROSOFT_CLIENT_SECRET", fromEnvironment = "MICROSOFT_CLIENT_SECRET"),
    (name = "MICROSOFT_LOGIN_BASE", fromEnvironment = "MICROSOFT_LOGIN_BASE"),
    (name = "GRAPH_API_BASE", fromEnvironment = "GRAPH_API_BASE"),
    (name = "ZOHO_CLIENT_ID", fromEnvironment = "ZOHO_CLIENT_ID"),
    (name = "ZOHO_CLIENT_SECRET", fromEnvironment = "ZOHO_CLIENT_SECRET"),
    (name = "ZOHO_ACCOUNTS_BASE", fromEnvironment = "ZOHO_ACCOUNTS_BASE"),
    (name = "ZOHO_MAIL_BASE", fromEnvironment = "ZOHO_MAIL_BASE"),
    (name = "SUBREQUEST_BUDGET", fromEnvironment = "SUBREQUEST_BUDGET"),
    (name = "DEMO_MODE", fromEnvironment = "DEMO_MODE"),
    (name = "POSTIE_AREAS", fromEnvironment = "POSTIE_AREAS"),
    (name = "CALENDAR_PUSH", fromEnvironment = "CALENDAR_PUSH"),
  ],
);
