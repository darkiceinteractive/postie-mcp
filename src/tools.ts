export * from "./mail-tools";
import { AREAS, deriveAreas } from "./areas";

const catalog = deriveAreas(AREAS);
export const TOOLS = catalog.tools;
export const TOOL_BY_NAME = catalog.toolByName;
export const GROUPS = catalog.groups;
