// The Google Cloud console part of setup: the scopes and the console steps with exact values for a server URL.
// Used by `google-steps` (as JSON) and by the guided setup (as text). Nothing here calls Google.
/** The scopes asked for at sign-in. The Gmail ones match the server's own list in src/tools.ts. */
export const GOOGLE_SCOPES = [
  "openid",
  "email",
  "https://www.googleapis.com/auth/gmail.readonly",
  "https://www.googleapis.com/auth/gmail.modify",
  "https://www.googleapis.com/auth/gmail.compose",
];
/** The scope of the `settings` service, requested only when the person allows it. */
export const OPTIONAL_SCOPES = ["https://www.googleapis.com/auth/gmail.settings.basic"];
/** The scopes of the `calendar` service in SERVICES (src/providers.ts): read-only for the read tools, events for create, update and delete. Asked for only when the person ticks Calendar or presses Allow. */
export const CALENDAR_SCOPES = [
  "https://www.googleapis.com/auth/calendar.readonly",
  "https://www.googleapis.com/auth/calendar.events",
];
/** The scope of the `files` service in SERVICES (src/providers.ts): Google Drive, asked for only when the person ticks Files or presses Allow. It needs the Drive API turned on in the project. */
export const FILES_SCOPES = ["https://www.googleapis.com/auth/drive"];
export const CONTACTS_SCOPES = [
  "https://www.googleapis.com/auth/contacts",
  "https://www.googleapis.com/auth/contacts.other.readonly",
];
export const TASKS_SCOPES = ["https://www.googleapis.com/auth/tasks"];
// Second-level labels such as the co in example.co.uk, a short list rather than the full public suffix list.
const SECOND_LEVEL = new Set(["co", "com", "org", "net", "gov", "edu", "ac"]);

/** The domain for Google's Authorized domain field. IP addresses and bare hosts come back unchanged, and workers.dev keeps the account label. */
export function registrableDomain(origin) {
  const host = new URL(origin).hostname;
  const labels = host.split(".");
  if (labels.length <= 2 || /^[\d.]+$/.test(host) || host.startsWith("[")) return host;
  if (host.endsWith(".workers.dev")) return labels.slice(-3).join(".");
  const tld = labels[labels.length - 1];
  const take = tld.length === 2 && SECOND_LEVEL.has(labels[labels.length - 2]) ? 3 : 2;
  return labels.slice(-take).join(".");
}

/** Console steps, redirect URIs and the authorized domain for a server at `url`. */
export function googleSteps(url, areas) {
  const redirects = [`${url}/login/callback`, `${url}/google/callback`];
  const domain = registrableDomain(url);
  const steps = [
    { n: 1, title: "Create or pick a Google Cloud project and enable the Gmail API",
      console: "https://console.cloud.google.com/apis/library/gmail.googleapis.com",
      detail: "Create a project if you have none, then click Enable on the Gmail API page. " +
        "If you will tick Calendar, also enable the Google Calendar API (https://console.cloud.google.com/apis/library/calendar-json.googleapis.com). For Files, enable the Google Drive API (https://console.cloud.google.com/apis/library/drive.googleapis.com) in the same project. For Contacts, enable the People API (https://console.cloud.google.com/apis/library/people.googleapis.com). For Tasks, enable the Tasks API (https://console.cloud.google.com/apis/library/tasks.googleapis.com)." },
    { n: 2, title: "Set up the Google Auth Platform consent screen",
      console: "https://console.cloud.google.com/auth/overview",
      values: { "App name": "Postie", "User support email": "your address", Audience: "External", "Developer contact email": "your address" } },
    { n: 3, title: "Fill in the Branding page",
      console: "https://console.cloud.google.com/auth/branding",
      values: { "Application home page": url, "Application privacy policy link": `${url}/privacy`, "Authorized domain": domain },
      detail: "The server serves its own privacy page, so the Worker must be deployed first. Save the page." },
    { n: 4, title: "Publish the app: set the publishing status to In production (not Testing)",
      console: "https://console.cloud.google.com/auth/audience",
      detail: "In Testing, Google expires sign-ins after 7 days and every account needs linking again weekly. Click Publish app and confirm. " +
        "The unverified-app warning at sign-in is expected; click Advanced, then continue." },
    { n: 5, title: "Add data access scopes",
      console: "https://console.cloud.google.com/auth/scopes",
      values: { Scopes: [...GOOGLE_SCOPES], "Optional scope (only for the Mail settings service)": [...OPTIONAL_SCOPES],
        "Optional scopes (only for the Calendar service)": [...CALENDAR_SCOPES], "Optional scope (only for the Files service)": [...FILES_SCOPES], "Optional scopes (only for the Contacts service)": [...CONTACTS_SCOPES], "Optional scope (only for the Tasks service)": [...TASKS_SCOPES] },
      detail: "Add them on the Data access page. The Drive scope is restricted and requested only for Files. An unverified app is capped at 100 users." },
    { n: 6, title: "Create an OAuth client of type Web application",
      console: "https://console.cloud.google.com/auth/clients",
      values: { "Application type": "Web application", Name: "Postie", "Authorized redirect URIs": redirects },
      detail: "Add both redirect URIs: /login/callback is the owner sign-in, /google/callback links a mailbox. Copy the client ID and client secret." },
  ];
  if (areas) {
    const products = { mail: "Gmail", calendar: "Google Calendar", files: "Google Drive", contacts: "People",
      tasks: "Tasks", docs: "Google Docs", sheets: "Google Sheets", slides: "Google Slides", chat: "Google Chat" };
    const selected = new Set(areas.map(id => products[id]));
    const office = { docs: "documents", sheets: "spreadsheets", slides: "presentations" };
    if (areas.some(id => office[id])) selected.add("Google Drive");
    steps[0] = { n: 1, title: "Create or pick a Google Cloud project",
      console: "https://console.cloud.google.com/apis/library",
      detail: "Enable these APIs for your selected areas. " + [...selected].join(", ") };
    const scope = id => "https://www.googleapis.com/auth/" + id;
    const optional = { mail: OPTIONAL_SCOPES, calendar: CALENDAR_SCOPES, files: FILES_SCOPES,
      contacts: CONTACTS_SCOPES, tasks: TASKS_SCOPES, chat: ["chat.spaces.readonly", "chat.messages.readonly", "chat.messages.create"].map(scope) };
    for (const [id, resource] of Object.entries(office)) optional[id] = [scope(resource + ".readonly"), scope(resource), scope("drive.readonly")];
    const values = { Scopes: areas.includes("mail") ? [...GOOGLE_SCOPES] : ["openid", "email", "profile"] };
    for (const id of areas) values[id === "mail" ? "Optional Mail settings" : "Optional " + products[id]] = [...optional[id]];
    steps[4] = { ...steps[4], values, detail: "Review these scopes for the selected areas. Grant optional access separately for each account." };
    steps[5].detail = "Add both redirect URIs. The first signs in the owner. The second links an account.";
  }
  return { redirects, domain, steps };
}

/** Why no gcloud command can do these steps, for an agent that asks. It is output only; nothing reads it. */
export const GCLOUD_NOTE = {
  can_create_consent_screen: false,
  can_create_web_client: false,
  reason: "The gcloud route is the IAP OAuth Admin API, shut down on March 19, 2026, and it only ever made internal brands and IAP-only clients. " +
    "`gcloud iam oauth-clients create` makes workforce federation clients, not Google sign-in clients. " +
    "No supported CLI creates an External consent screen or a standard Web client.",
  source: "https://docs.cloud.google.com/iap/docs/programmatic-oauth-clients",
};
