import { expect } from "vitest";
import { fake, personFixture } from "../fake-google";
import { journey } from "./connector";

journey("contacts", async ({ call, account, email }) => {
  fake.otherContacts[email] = [personFixture({ id: "suggested", name: "Grace Hopper", emails: ["grace@example.test"], kind: "other" })];
  expect((await call("list_contact_groups", { account })).groups).toEqual(expect.arrayContaining([expect.objectContaining({ id: "contactGroups/myContacts" })]));
  const created = await call("create_contact", { account, name: "Ada Lovelace", emails: ["ada@example.test"] });
  const contact_id = created.contact.id;
  expect((await call("search_contacts", { account, query: "Ada" })).contacts).toEqual(expect.arrayContaining([expect.objectContaining({ id: contact_id })]));
  expect((await call("get_contact", { account, contact_id })).contact.name).toBe("Ada Lovelace");
  await call("update_contact", { account, contact_id, company: "Engines" });
  expect((await call("get_contact", { account, contact_id })).contact.company).toBe("Engines");
  const saved = await call("save_suggested_contact", { account, contact_id: "otherContacts/suggested" });
  expect(saved.contact).toMatchObject({ name: "Grace Hopper", source: "saved" });
  expect((await call("get_contact", { account, contact_id: saved.contact.id })).contact.name).toBe("Grace Hopper");
  expect((await call("delete_contact", { account, contact_id })).deleted).toBe(true);
  expect(fake.contacts[email].some((p) => p.resourceName === contact_id)).toBe(false);
});
