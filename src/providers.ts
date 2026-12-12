// What the Hub needs to know about each mail provider, looked up by the account's provider instead of branching on its name.
// The pure parts live here: name, base scopes, how a granted scope is matched, which scope a tool needs and which handler runs it.
// The parts that hold state (tokens, API clients, revoke, the live check, photos, new mail) are an exhaustive switch in hub.ts
// ending in unknownProvider(), so adding a member to Provider is a compile error here and at every switch until it is filled in.
import { MS_BASE_SCOPES, MS_SCOPES, hasMsScope } from "./microsoft";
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

// gmail.modify also covers gmail.readonly.
function hasGoogleScope(granted: string[], required: string): boolean {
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

/** The `default` of every switch on a provider. Reached at run time only by a stored provider this build does not know. */
export function unknownProvider(provider: never): never {
  throw new Error(`Unknown provider: ${String(provider)}`);
}
