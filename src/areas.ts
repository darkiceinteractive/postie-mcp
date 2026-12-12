import { mail } from "./areas/mail";
import { calendar } from "./areas/calendar";
import { files } from "./areas/files";
import { contacts } from "./areas/contacts";
import { tasks } from "./areas/tasks";
import type { Provider, ToolDef } from "./mail-tools";

export interface AreaGroup {
  id: string;
  label: string;
  description: string;
  defaultOn: boolean;
  hidden?: boolean;
}

export interface Area {
  id: string;
  label: string;
  description: string;
  scopes: Record<Provider, string[]>;
  groups: AreaGroup[];
  tools: ToolDef[];
  // Additional optional permissions belonging to an area.
  services?: Record<string, { label: string; description: string; scopes: Record<Provider, string[]> }>;
  included?: boolean;
}

export const AREAS: Area[] = [mail, calendar, files, contacts, tasks];

export function deriveAreas(areas: Area[]) {
  const tools = areas.flatMap((area) => area.tools);
  return {
    tools,
    toolByName: new Map(tools.map((tool) => [tool.name, tool])),
    groups: Object.fromEntries(areas.flatMap((area) => area.groups.map(({ id, label, defaultOn }) => [id, { label, defaultOn }]))),
    services: Object.fromEntries(areas.flatMap((area) => [
      ...(!area.included ? [[area.id, { label: area.label, description: area.description, scopes: area.scopes }]] : []),
      ...Object.entries(area.services ?? {}),
    ])),
  };
}

export function areaState(area: Area, provider: Provider, granted: string[], hasScope: (granted: string[], required: string) => boolean): "on" | "needs_permission" | "unavailable" {
  const scopes = area.scopes[provider];
  if (!scopes.length) return "unavailable";
  return scopes.every((scope) => hasScope(granted, scope)) ? "on" : "needs_permission";
}
