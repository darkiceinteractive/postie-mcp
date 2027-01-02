export * from "./mail-tools";
import { AREAS, deriveAreas } from "./areas";
import type { ToolDef } from "./mail-tools";
import { z } from "zod";

const catalog = deriveAreas(AREAS);
export const TOOLS = catalog.tools;
export const AREA_BY_TOOL_NAME = catalog.areaByToolName;
export const TOOL_BY_NAME = catalog.toolByName;
export const GROUPS = catalog.groups;

// Only registry metadata is reusable. The SDK still handles each request and the Hub checks every call.
function describeTool(tool: ToolDef) {
  const schema = z.toJSONSchema(tool.input, { io: "input", target: "draft-2020-12" });
  if (schema.type !== "object") throw new Error("Expected an object input for " + tool.name);
  const inputSchema: { type: "object"; [key: string]: unknown } = Object.assign({ type: "object" as const }, schema);
  return {
    name: tool.name, title: tool.title, description: tool.description, inputSchema,
    annotations: { readOnlyHint: !!tool.readOnly, destructiveHint: !!tool.destructive },
  };
}

const descriptions = new WeakMap<ToolDef, ReturnType<typeof describeTool>>();
export function describeOnce(tool: ToolDef) {
  let description = descriptions.get(tool);
  if (!description) {
    description = describeTool(tool);
    descriptions.set(tool, description);
  }
  return description;
}

// Clients may cache discovery for a whole session. Account switches only affect execution.
export function connectorTools(area: string, requested?: string) {
  if (requested !== undefined) {
    const tool = TOOL_BY_NAME.get(requested);
    if (!tool || (area !== "all" && requested !== "list_accounts" && AREA_BY_TOOL_NAME.get(requested)?.id !== area)) return [];
    return [tool];
  }
  return area === "all" ? TOOLS : TOOLS.filter(t => t.name === "list_accounts" || AREA_BY_TOOL_NAME.get(t.name)?.id === area);
}
