import { AREAS } from "./areas";
import type { Env } from "./env";
import type { ToolDef } from "./mail-tools";
import { AREA_BY_TOOL_NAME } from "./tools";

type Selection = Pick<Env, "POSTIE_AREAS">;

// Existing installations have no setting. Invalid explicit selections must never expand to all.
export function installedAreas(env: Selection) {
  const raw = env.POSTIE_AREAS;
  if (raw === undefined || raw === "all") return AREAS;
  const ids = raw.split(",").map(id => id.trim());
  if (ids.length > AREAS.length || new Set(ids).size !== ids.length || !ids.every(id => AREAS.some(area => area.id === id))) return [];
  return AREAS.filter(area => ids.includes(area.id));
}
export function hasArea(env: Selection, id: string) {
  return installedAreas(env).some(area => area.id === id);
}
export function hasService(env: Selection, name: string) {
  return installedAreas(env).some(area => area.id === name || Object.hasOwn(area.services ?? {}, name));
}
export function installedTool(env: Selection, def: ToolDef) {
  if (def.name === "list_accounts") return installedAreas(env).length > 0;
  return hasArea(env, AREA_BY_TOOL_NAME.get(def.name)?.id ?? "");
}
export function previewBlocked(env: Pick<Env, "DEMO_MODE">, def: ToolDef) {
  return env.DEMO_MODE === "1" && ["send", "chat_send", "invite", "share", "calendar_edit"].includes(def.group);
}
