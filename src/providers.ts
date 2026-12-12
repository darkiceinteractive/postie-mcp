// What the Hub needs to know about each mail provider, looked up by the account's provider instead of branching on its name.
// The pure parts live here: name, base scopes, how a granted scope is matched, which scope a tool needs and which handler runs it.
// The parts that hold state (tokens, API clients, revoke, the live check, photos, new mail) are an exhaustive switch in hub.ts
// ending in unknownProvider(), so adding a member to Provider is a compile error here and at every switch until it is filled in.
import { CONTACT_SCOPES } from "./contacts-tools";
import { MS_BASE_SCOPES, MS_SCOPES, hasMsScope } from "./microsoft";
import { TASK_SCOPES } from "./tasks-tools";
import { BASE_SCOPES, SCOPES, type Provider, type ToolDef } from "./tools";

export interface ProviderInfo {
  // Shown in messages, for example "Google has not granted ...".
  label: string;
  // Status "ok" needs every one of these.
  baseScopes: string[];
  hasScope(granted: string[], need: string): boolean;
  // The scope a tool needs on this provider, or null when it needs none.
  scopeFor(def: ToolDef): string | null;
  // The tool's handler for this provider. Undefined means the tool is refused for the provider's accounts.
  handlerFor(def: ToolDef): ToolDef["handler"] | undefined;
}

// A read-only Google scope and the broader scope that also covers it.
const GOOGLE_IMPLIED: Record<string, string> = {
  [SCOPES.read]: SCOPES.modify,
  [CONTACT_SCOPES.google.read]: CONTACT_SCOPES.google.write,
  [TASK_SCOPES.google.read]: TASK_SCOPES.google.write,
};

function hasGoogleScope(granted: string[], required: string): boolean {
  if (granted.includes(required)) return true;
  return Object.hasOwn(GOOGLE_IMPLIED, required) && granted.includes(GOOGLE_IMPLIED[required]);
}

// Graph permission for a tool: its own msScope, else the one that matches its Gmail scope.
const MS_FOR_GOOGLE: Record<string, string> = {
  [SCOPES.read]: MS_SCOPES.read,
  [SCOPES.modify]: MS_SCOPES.readWrite,
  [SCOPES.compose]: MS_SCOPES.readWrite,
  [SCOPES.settings]: MS_SCOPES.settingsWrite,
};

export const PROVIDERS: Record<Provider, ProviderInfo> = {
  google: {
    label: "Google",
    baseScopes: BASE_SCOPES,
    hasScope: hasGoogleScope,
    scopeFor: (def) => def.scope,
    handlerFor: (def) => def.handler,
  },
  microsoft: {
    label: "Microsoft",
    baseScopes: MS_BASE_SCOPES,
    hasScope: hasMsScope,
    scopeFor: (def) => def.msScope ?? (def.scope ? MS_FOR_GOOGLE[def.scope] ?? def.scope : null),
    handlerFor: (def) => def.outlook,
  },
};

export type ServiceId = "settings" | "contacts" | "tasks";

export interface ServiceInfo {
  label: string;
  description: string;
  // Extra scopes, beyond the base mail scopes, that each provider must grant for the service.
  scopes: Record<Provider, string[]>;
}

/**
 * Optional bundles of extra scopes an account may be asked for when it is added, or later through the account= link.
 * Granting one never changes account status; its tools are gated by their own scope as usual.
 */
export const SERVICES: Record<ServiceId, ServiceInfo> = {
  settings: {
    label: "Mail settings",
    description: "Filters, inbox rules and send-as addresses. Needed for the Settings switch.",
    scopes: { google: [SCOPES.settings], microsoft: [MS_SCOPES.settingsWrite] },
  },
  contacts: {
    label: "Contacts",
    description: "Search, read, add and change contacts, including people mailed but not saved. Needed for the Contacts switches.",
    scopes: {
      google: [CONTACT_SCOPES.google.write, CONTACT_SCOPES.google.other],
      microsoft: [CONTACT_SCOPES.microsoft.write, CONTACT_SCOPES.microsoft.people],
    },
  },
  tasks: {
    label: "Tasks",
    description: "List, add, change and complete tasks and task lists. Needed for the Tasks switches.",
    scopes: { google: [TASK_SCOPES.google.write], microsoft: [TASK_SCOPES.microsoft.write] },
  },
};

export const SERVICE_IDS = Object.keys(SERVICES) as ServiceId[];

const isServiceId = (id: string): id is ServiceId => Object.hasOwn(SERVICES, id);

/** True for each service whose every scope for the provider is among the granted scopes. */
export function servicesGranted(provider: Provider, granted: string[]): Record<ServiceId, boolean> {
  const p = PROVIDERS[provider];
  return Object.fromEntries(SERVICE_IDS.map((id) => [id, SERVICES[id].scopes[provider].every((s) => p.hasScope(granted, s))])) as Record<ServiceId, boolean>;
}

/** The provider's scopes for the given services, without repeats. */
export const serviceScopes = (provider: Provider, ids: ServiceId[]): string[] => [...new Set(ids.flatMap((id) => SERVICES[id].scopes[provider]))];

/** Services named by a link route's query: services=<id>,<id> (unknown ids ignored), and settings=1 as the older form of services=settings. */
export function requestedServices(params: URLSearchParams): ServiceId[] {
  const ids = new Set((params.get("services") ?? "").split(",").map((s) => s.trim()).filter(isServiceId));
  if (params.get("settings") === "1") ids.add("settings");
  return [...ids];
}

/** Joins scope lists in order, dropping repeats compared without case. */
export function mergeScopes(...lists: string[][]): string[] {
  const seen = new Set<string>();
  return lists.flat().filter((s) => {
    const k = s.toLowerCase();
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });
}

/** The `default` of every switch on a provider. Reached at run time only by a stored provider this build does not know. */
export function unknownProvider(provider: never): never {
  throw new Error(`Unknown provider: ${String(provider)}`);
}
