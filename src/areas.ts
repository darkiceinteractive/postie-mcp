import { mail } from "./areas/mail";
import { calendar } from "./areas/calendar";
import { files } from "./areas/files";
import { contacts } from "./areas/contacts";
import { tasks } from "./areas/tasks";
import { docs } from "./docs-tools";
import { sheets } from "./sheets-tools";
import { slides } from "./slides-tools";
import { chat } from "./chat-tools";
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
  eligible?: (account: { sub: string; provider: Provider; chatEligible: boolean }) => boolean;
}

export const AREAS: Area[] = [mail, calendar, files, contacts, tasks, docs, sheets, slides, chat];

export function deriveAreas(areas: Area[]) {
  const tools = areas.flatMap((area) => area.tools);
  // An unknown argument is refused, not dropped: dropping it reports success for something that was not done.
  // Set on the row itself, so tools/list, a call and the Hub's own parsing agree.
  for (const tool of tools) tool.input = tool.input.strict();
  return {
    tools,
    toolByName: new Map(tools.map((tool) => [tool.name, tool])),
    areaByToolName: new Map(areas.flatMap((area) => area.tools.map((tool) => [tool.name, area] as const))),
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
