// Saving an edit back over a OneDrive file, against the fake's real upload sessions.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, expect, it } from "vitest";
import { installFake } from "./fake-google";
import { MS_CLIENT_ID, MS_CLIENT_SECRET, msFake } from "./fake-microsoft";
import { stub } from "./helpers";
import { MS_BASE_SCOPES } from "../src/microsoft";

beforeAll(() => { installFake(); });
beforeEach(async () => { msFake.reset(); await reset(); await abortAllDurableObjects(); });

const call = async (name: string, args: Record<string, unknown>) => {
  const result = await stub().callTool(name, { account: "office", ...args }, "https://example.test");
  return { ...result, data: result.ok ? JSON.parse(result.text) : undefined };
};

it.each([
  ["create_presentation", "presentation_id", "append_slide", { title: "Added", text: "Body" }],
  ["create_document", "document_id", "append_document_text", { text: "More" }],
])("replaces the file that %s made", async (create, key, edit, change) => {
  await stub().saveMicrosoftClient(MS_CLIENT_ID, MS_CLIENT_SECRET);
  await stub().upsertAccount({ sub: "ms:office", email: "office@example.test", refreshToken: "msrt-office@example.test", scopes: [...MS_BASE_SCOPES, "Files.ReadWrite"], provider: "microsoft" });
  const made = await call(create, { title: "Example" });
  expect(made.text).not.toMatch(/error/i);
  const edited = await call(edit, { [key]: made.data[key], ...change });
  expect(edited.ok, edited.text).toBe(true);
});
