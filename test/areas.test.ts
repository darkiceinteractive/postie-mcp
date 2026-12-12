import { describe, expect, it } from "vitest";
import { z } from "zod";
import { AREAS, areaState, deriveAreas, type Area } from "../src/areas";
import { GROUPS, TOOLS, TOOL_BY_NAME } from "../src/tools";
import { PROVIDERS, SERVICES } from "../src/providers";
import { mail } from "../src/areas/mail";

describe("areas", () => {
  it("derives the existing mail catalogues", () => {
    const derived = deriveAreas([mail]);
    expect(AREAS[0]).toBe(mail);
    const all = deriveAreas(AREAS);
    expect(derived.tools).toEqual(mail.tools);
    expect(all.tools).toEqual(TOOLS);
    expect(all.toolByName).toEqual(TOOL_BY_NAME);
    expect(all.groups).toEqual(GROUPS);
    expect(all.services).toEqual(SERVICES);
    expect(Object.keys(derived.groups)).toEqual(["read", "organise", "draft", "send", "settings", "accounts"]);
    expect(derived.services.settings).toEqual(SERVICES.settings);
    expect(Object.keys(GROUPS)).toEqual(["read", "organise", "draft", "send", "settings", "accounts", "docs", "docs_edit", "docs_replace"]);
  });

  it("derives a second area's tool, switch and permission from its registration", () => {
    const extra: Area = {
      id: "example", label: "Example", description: "Example area",
      scopes: { google: ["example.read"], microsoft: [] },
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
});
