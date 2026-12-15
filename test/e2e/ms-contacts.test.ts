import { expect } from "vitest";
import { CONTACT_FOLDER, msFake } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("contacts", async ({ call, account, email }) => {
  expect((await call("list_contact_groups", { account })).groups).toEqual(expect.arrayContaining([expect.objectContaining({ id: CONTACT_FOLDER })]));
  const contact_id = (await call("create_contact", { account, name: "Ada Lovelace", emails: ["ada@example.test"] })).contact.id;
  expect((await call("search_contacts", { account, query: "Ada" })).contacts).toEqual(expect.arrayContaining([expect.objectContaining({ id: contact_id })]));
  expect((await call("get_contact", { account, contact_id })).contact.name).toBe("Ada Lovelace");
  await call("update_contact", { account, contact_id, company: "Engines" });
  expect((await call("get_contact", { account, contact_id })).contact.company).toBe("Engines");
  msFake.people[email] = [{ id: "suggested", displayName: "Grace Hopper", scoredEmailAddresses: [{ address: "grace@example.test", relevanceScore: 1 }], phones: [{ type: "Business", number: "0123456789" }], subclass: "ImplicitContact" }];
  const saved = await call("save_suggested_contact", { account, contact_id: "suggested" });
  expect(saved.contact).toMatchObject({ source: "saved", name: "Grace Hopper", emails: ["grace@example.test"], phones: [{ type: "work", number: "0123456789" }] });
  expect(msFake.contacts[email]).toEqual(expect.arrayContaining([expect.objectContaining({ id: saved.contact.id, businessPhones: ["0123456789"] })]));
  expect((await call("delete_contact", { account, contact_id })).deleted).toBe(true);
  expect(msFake.contacts[email].some((c) => c.id === contact_id)).toBe(false);
});
