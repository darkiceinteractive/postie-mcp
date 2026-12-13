export * from "./mail-tools";
import { AREAS, deriveAreas } from "./areas";

const catalog = deriveAreas(AREAS);
export const TOOLS = catalog.tools;
export const AREA_BY_TOOL_NAME = catalog.areaByToolName;
export const TOOL_BY_NAME = catalog.toolByName;
export const GROUPS = catalog.groups;

// Clients may cache discovery for a whole session. Account switches only affect execution.
export function connectorTools(area: string, requested?: string) {
  if (requested !== undefined) {
    const tool = TOOL_BY_NAME.get(requested);
    if (!tool || (area !== "all" && requested !== "list_accounts" && AREA_BY_TOOL_NAME.get(requested)?.id !== area)) return [];
    return [tool];
  }
  return area === "all" ? TOOLS : TOOLS.filter(t => t.name === "list_accounts" || AREA_BY_TOOL_NAME.get(t.name)?.id === area);
}
