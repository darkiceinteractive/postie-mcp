// Builds, from the registry alone, the accounts and tool arguments the exhaustive gate test needs, and counts every provider request.
// Argument values come from property names and JSON schema types, so a new tool is picked up without editing the test.
import { AREAS, deriveAreas, type Area } from "../src/areas";
import { PROVIDERS, SERVICES } from "../src/providers";
import { describeOnce, type Provider, type ToolDef } from "../src/tools";
import { fake, installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msEvent, msFake } from "./fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake } from "./fake-zoho";
import "./fake-zoho-office";
import { stub } from "./helpers";

export const catalog = deriveAreas(AREAS);
export const providers = Object.keys(PROVIDERS) as Provider[];
export const BASE_URL = "https://example.test";
export const ALIAS = "restricted";

export const requests: { method: string; url: string }[] = [];
const TOKEN_HOSTS = new Set(["oauth.test", "mslogin.test", "zohoaccounts.test"]);
export const apiRequests = () => requests.filter((r) => !TOKEN_HOSTS.has(new URL(r.url).hostname));
export const writeRequests = () => apiRequests().filter((r) => r.method !== "GET" && r.method !== "HEAD");

export function installCounter() {
  installFake();
  const inner = globalThis.fetch;
  globalThis.fetch = (input: RequestInfo | URL, init?: RequestInit) => {
    const req = new Request(input, init);
    requests.push({ method: req.method, url: req.url });
    return inner(req);
  };
}

export const supports = (area: Area, def: ToolDef, provider: Provider) => area.scopes[provider].length > 0 && !!PROVIDERS[provider].handlerFor(def);

export const universe = (provider: Provider) => [
  ...new Set([...PROVIDERS[provider].baseScopes, ...Object.values(SERVICES).flatMap((s) => s.scopes[provider])]),
];

export async function saveClients() {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  await stub().saveZohoClient(ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET);
}

export const emailOf = (provider: Provider) => `${provider}@example.test`;

/** Puts one stored event with a guest, organised by someone else, in the linked mailbox. */
export function seedGuestEvent(provider: Provider) {
  const me = emailOf(provider);
  const id = "guestevent";
  const organiser = "organiser@example.test";
  const guest = "guest@example.test";
  const start = "2026-12-15T09:00:00Z";
  const end = "2026-12-15T10:00:00Z";
  const seeds: Record<Provider, () => string> = {
    google: () => {
      fake.calendars[me] = [{
        id: me, summary: "Main", primary: true, accessRole: "owner", timeZone: "UTC",
        events: [{ id, summary: "Meeting", start: { dateTime: start }, end: { dateTime: end }, organizer: { email: organiser },
          attendees: [{ email: me, self: true, responseStatus: "needsAction" }, { email: guest, responseStatus: "needsAction" }] }],
      }];
      return me;
    },
    microsoft: () => {
      msFake.events[me] = [msEvent({ id, subject: "Meeting", start, end, organizer: organiser, attendees: [{ email: me }, { email: guest }] })];
      return "cal-main";
    },
    zoho: () => {
      // The fake answers 401 for a mailbox it does not hold.
      zohoFake.mailbox(me);
      zohoFake.calendarEvents[me] = [{ uid: id, etag: "1", title: "Meeting", isallday: false,
        dateandtime: { start: "20261215T090000+0000", end: "20261215T100000+0000", timezone: "UTC" }, attendees: [{ email: me }, { email: guest }] }];
      return "main";
    },
  };
  return { eventId: id, calendarId: seeds[provider]() };
}

export function link(provider: Provider, scopes: string[]) {
  const email = emailOf(provider);
  const prefix: Record<Provider, string> = { google: "rt-", microsoft: "msrt-", zoho: "zrt-" };
  const f = ZOHO_FOLDER_IDS as Record<string, string>;
  const folder = (name: string) => f[Object.keys(f).find((k) => k.toLowerCase().startsWith(name))!];
  return stub().upsertAccount({
    // WorkDrive reads the numeric user id and data centre out of the Zoho subject.
    sub: `${provider}:au:8800001`,
    email,
    provider,
    scopes,
    chatEligible: true,
    refreshToken: prefix[provider] + email,
    ...(provider === "zoho"
      ? { meta: { dc: "au" as const, accountId: "55500000000001", folders: { inbox: folder("inbox"), drafts: folder("draft"), sent: folder("sent"), spam: folder("spam"), trash: folder("trash") } } }
      : {}),
  }).then(async (account) => {
    if (account.alias !== ALIAS) await stub().setAlias(account.sub, ALIAS);
    return account;
  });
}

// Id shapes a provider's handler checks before it makes a request.
const BY_PROVIDER: Record<Provider, Record<string, unknown[]>> = {
  google: { space_id: ["spaces/AAA"], thread_id: ["spaces/AAA/threads/T1", "t1"], message_id: ["spaces/AAA/messages/M1", "m1"], contact_id: ["people/c123", "otherContacts/c123"] },
  microsoft: { space_id: ["chat:abc", "channel:team:chan"], thread_id: ["t1"], message_id: ["m1"] },
  zoho: {
    space_id: ["cliq:CT_1"], thread_id: ["CT_1-T-1", "7001"], message_id: ["1_1", "201"], draft_id: ["1002_201"],
    contact_id: ["123"], task_id: ["123"], list_id: ["123"],
  },
};

const BY_NAME: Record<string, unknown[]> = {
  to: [["recipient@example.test"], "recipient@example.test"], from: ["person@example.test"], with: [["reader@example.test"]], attendees: [["guest@example.test"]], emails: [["person@example.test"]],
  start: ["2026-12-15T09:00:00Z"], end: ["2026-12-15T10:00:00Z"], due: ["2026-12-15"], timezone: ["UTC"],
  kind: ["chat", "channel"], range: ["A1:A1"], values: [[["test"]]], since_minutes: [60], expected_count: [1],
  content: ["dGV4dA=="], email: ["person@example.test"], query: ["sample"], name: ["sample"], title: ["sample"],
};

function fromSchema(s: any): unknown {
  if (!s) return "sample";
  if (s.const !== undefined) return s.const;
  if (s.enum) return s.enum[0];
  if (s.anyOf || s.oneOf) return fromSchema((s.anyOf ?? s.oneOf)[0]);
  if (s.type === "boolean") return true;
  if (s.type === "integer" || s.type === "number") return s.minimum ?? 1;
  if (s.type === "array") return Array.from({ length: Math.max(1, s.minItems ?? 1) }, () => fromSchema(s.items));
  if (s.type === "object") return Object.fromEntries(((s.required ?? []) as string[]).map((k) => [k, fromSchema(s.properties?.[k])]));
  return "sample";
}

/** Argument sets to try: the required properties, then that set with one property added or swapped. Only those the tool's input accepts. */
export function argumentVariants(def: ToolDef, provider: Provider, account: string): Record<string, unknown>[] {
  const schema = describeOnce(def).inputSchema as any;
  const props: Record<string, any> = schema.properties ?? {};
  // The same name can be a list on one tool and a string on another.
  const samples = (key: string) => {
    const named = (BY_PROVIDER[provider][key] ?? BY_NAME[key] ?? []).filter((v) => props[key]?.type !== "string" || typeof v === "string");
    return named.length ? named : [fromSchema(props[key])];
  };
  const base: Record<string, unknown> = {};
  if (props.account) base.account = account;
  for (const key of (schema.required ?? []) as string[]) if (key !== "account") base[key] = samples(key)[0];
  const out = [base];
  for (const key of Object.keys(props)) {
    if (key === "account") continue;
    for (const value of samples(key)) if (base[key] !== value) out.push({ ...base, [key]: value });
  }
  // For tools that need two optional properties together, such as a condition and an action.
  out.push(Object.fromEntries([...Object.keys(props).map((key) => [key, samples(key)[0]]), ...Object.entries(base)].filter(([key]) => key !== "account" || props.account)));
  if (props.account) out[out.length - 1].account = account;
  // Tools that need "at least one field" still need it when a second property is varied.
  if (!def.input.safeParse(base).success) {
    const seed = out.find((v) => def.input.safeParse(v).success);
    if (seed) for (const v of [...out]) out.push({ ...seed, ...v });
  }
  return out.filter((v) => def.input.safeParse(v).success);
}

export function requiredScopes(def: ToolDef, provider: Provider, args: unknown): string[] {
  const area = catalog.areaByToolName.get(def.name)!;
  const scope = PROVIDERS[provider].scopeFor(def);
  const shared = scope && !area.included && AREAS.some(other => other !== area && PROVIDERS[provider].hasScope(other.scopes[provider], scope));
  const needs = [...(shared ? area.scopes[provider] : []), scope, def.additionalScope, ...(def.requiredScopes?.(provider, def.input.parse(args)) ?? [])];
  return [...new Set(needs.filter((s): s is string => !!s))];
}

export const subsets = <T>(items: T[]): T[][] => items.reduce<T[][]>((all, item) => [...all, ...all.map((s) => [...s, item])], [[]]);
