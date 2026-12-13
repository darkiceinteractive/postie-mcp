import { describe, expect, it } from "vitest";
import { z } from "zod";
import { AREAS, areaState, deriveAreas, type Area } from "../src/areas";
import { GROUPS, TOOLS, TOOL_BY_NAME } from "../src/tools";
import { PROVIDERS, SERVICES } from "../src/providers";
import { mail } from "../src/areas/mail";

describe("areas", () => {
  it("derives the existing mail catalogues", () => {
    const derived = deriveAreas(AREAS);
    expect(AREAS[0]).toBe(mail);
    expect(derived.tools).toEqual(TOOLS);
    expect(derived.toolByName).toEqual(TOOL_BY_NAME);
    expect(derived.groups).toEqual(GROUPS);
    for (const [id, service] of Object.entries(derived.services)) expect(SERVICES[id]).toEqual(service);
    for (const group of mail.groups) expect(GROUPS[group.id]).toEqual({ label: group.label, defaultOn: group.defaultOn });
    const files = AREAS.find((area) => area.id === "files")!;
    expect(derived.services.files.scopes).toEqual(files.scopes);
    for (const group of files.groups) expect(GROUPS[group.id]).toEqual({ label: group.label, defaultOn: group.defaultOn });
    for (const tool of files.tools) expect(TOOL_BY_NAME.get(tool.name)).toBe(tool);
    const contacts = AREAS.find((area) => area.id === "contacts")!;
    expect(derived.services.contacts.scopes).toEqual(contacts.scopes);
    for (const group of contacts.groups) expect(GROUPS[group.id]).toEqual({ label: group.label, defaultOn: group.defaultOn });
    for (const tool of contacts.tools) expect(TOOL_BY_NAME.get(tool.name)).toBe(tool);
    const tasks = AREAS.find((area) => area.id === "tasks")!;
    expect(derived.services.tasks.scopes).toEqual(tasks.scopes);
    for (const group of tasks.groups) expect(GROUPS[group.id]).toEqual({ label: group.label, defaultOn: group.defaultOn });
    for (const tool of tasks.tools) expect(TOOL_BY_NAME.get(tool.name)).toBe(tool);
    expect(Object.keys(GROUPS)).toEqual(expect.arrayContaining(["docs", "docs_edit", "docs_replace"]));
    expect(Object.keys(GROUPS)).toEqual(expect.arrayContaining(["sheets", "sheets_edit", "sheets_replace"]));
    expect(Object.keys(GROUPS)).toEqual(expect.arrayContaining(["slides", "slides_edit", "slides_replace"]));
    expect(Object.keys(GROUPS)).toEqual(expect.arrayContaining(["chat", "chat_send"]));
  });

  it("derives a second area's tool, switch and permission from its registration", () => {
    const extra: Area = {
      id: "example", label: "Example", description: "Example area",
      scopes: { google: ["example.read"], microsoft: [], zoho: [] },
      groups: [{ id: "example_read", label: "Example read", description: "Read examples", defaultOn: false }],
      tools: [{ name: "example_list", title: "List examples", group: "example_read", scope: "example.read", description: "List examples", input: z.object({}), handler: async () => [] }],
    };
    const derived = deriveAreas([mail, extra]);
    expect(derived.toolByName.get("example_list")).toBe(extra.tools[0]);
    expect(derived.groups.example_read).toEqual({ label: "Example read", defaultOn: false });
    expect(derived.services.example.scopes).toEqual(extra.scopes);
    expect(areaState(extra, "google", ["example.read"], PROVIDERS.google.hasScope)).toBe("on");
    expect(areaState(extra, "google", [], PROVIDERS.google.hasScope)).toBe("needs_permission");
    expect(areaState(extra, "microsoft", [], PROVIDERS.microsoft.hasScope)).toBe("unavailable");
  });

  it("exposes Zoho operations only with grantable permissions and keeps optional writes separate", () => {
    expect(areaState(mail, "zoho", mail.scopes.zoho, PROVIDERS.zoho.hasScope)).toBe("on");
    const denied = new Set(["update_contact", "save_suggested_contact", "append_document_text", "replace_document_text", "replace_slide_text", "export_presentation", "create_task_list", "rename_task_list", "delete_task_list"]);
    for (const area of AREAS.filter((entry) => entry.id !== "mail")) {
      expect(areaState(area, "zoho", [], PROVIDERS.zoho.hasScope)).toBe("needs_permission");
      expect(areaState(area, "zoho", area.scopes.zoho, PROVIDERS.zoho.hasScope)).toBe("on");
      const offered = [...area.scopes.zoho, ...Object.values(area.services ?? {}).flatMap(s => s.scopes.zoho)];
      for (const tool of area.tools) {
        if (denied.has(tool.name)) expect(tool.zoho, tool.name).toBeUndefined();
        if (!tool.zoho) continue;
        const needs = [PROVIDERS.zoho.scopeFor(tool), ...tool.requiredScopes?.("zoho", {}) ?? []].filter(Boolean);
        expect(needs.length, tool.name).toBeGreaterThan(0);
        for (const need of needs) expect(offered, tool.name).toContain(need);
        if (!tool.readOnly && area.id !== "docs") expect(needs.some(n => !area.scopes.zoho.includes(n!)), tool.name).toBe(true);
      }
    }
    expect(PROVIDERS.zoho.handlerFor(TOOL_BY_NAME.get("search")!)).toBeDefined();
  });
});
