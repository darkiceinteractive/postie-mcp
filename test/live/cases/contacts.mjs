import { PREFIX } from "../lib.mjs";

export const area = "contacts";
export const tools = ["list_contact_groups", "create_contact", "search_contacts", "get_contact", "update_contact", "delete_contact"];

export const contactUndo = (id) => ({ id, tool: "delete_contact", args: { contact_id: id }, check: (r) => r.deleted === true });

export async function find(t) {
  if (!t.can("search_contacts") || !t.can("delete_contact")) return [];
  const page = await t.step("search_contacts", { query: PREFIX.slice(0, -1), max_results: 30 }, { cleanup: true, quiet: true, step: "find" });
  return (page?.contacts ?? []).filter((c) => c.source === "saved" && (c.given_name ?? c.name ?? "").startsWith(PREFIX))
    .map((c) => ({ ...contactUndo(c.id), name: c.given_name ?? c.name }));
}

export async function run(t) {
  await t.step("list_contact_groups", {}, { check: (d) => Array.isArray(d.groups) });
  await t.step("search_contacts", { query: PREFIX.slice(0, -1), max_results: 5 }, { check: (d) => Array.isArray(d.contacts) });
  if (!t.can("create_contact")) return;
  // Deleting a contact is off by default. Without it every run would leave one behind.
  if (!t.can("delete_contact")) return t.note("create_contact", "skipped", "no_cleanup");
  const contact = { given_name: t.prefix, family_name: "Test", emails: [`${t.prefix}@example.com`], company: "First company" };
  const right = (company) => (d) => d.contact.given_name === contact.given_name && d.contact.family_name === "Test" && d.contact.emails[0]?.toLowerCase() === contact.emails[0] && d.contact.company === company;
  const made = await t.step("create_contact", contact, { undo: (d) => contactUndo(d.contact.id), check: right("First company") });
  if (!made) return;
  const target = { contact_id: made.contact.id };
  await t.step("get_contact", target, { tries: 4, check: right("First company") });
  await t.step("search_contacts", { query: t.prefix, max_results: 30 }, { tries: 6, check: (d) => d.contacts.some((c) => c.id === made.contact.id), step: "after_create" });
  if (await t.step("update_contact", { ...target, company: "Second company" }, { check: right("Second company") })) {
    await t.step("get_contact", target, { tries: 4, check: right("Second company"), step: "after_update" });
  }
  if (await t.undo(made.contact.id)) await t.gone("get_contact", target);
}
