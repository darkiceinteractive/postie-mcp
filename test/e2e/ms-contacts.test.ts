import { expect } from "vitest";
import { CONTACT_FOLDER, msFake } from "../fake-microsoft";
import { microsoftJourney } from "./microsoft";

microsoftJourney("contacts", async ({ call, deny, account, email }) => {
  expect((await call("list_contact_groups", { account })).groups).toEqual(expect.arrayContaining([expect.objectContaining({ id: CONTACT_FOLDER })]));
  const contact_id = (await call("create_contact", { account, name: "Ada Lovelace", emails: ["ada@example.test"] })).contact.id;
  expect((await call("search_contacts", { account, query: "Ada" })).contacts).toEqual(expect.arrayContaining([expect.objectContaining({ id: contact_id })]));
  expect((await call("get_contact", { account, contact_id })).contact.name).toBe("Ada Lovelace");
  await call("update_contact", { account, contact_id, company: "Engines" });
  expect((await call("get_contact", { account, contact_id })).contact.company).toBe("Engines");
  expect(await deny("save_suggested_contact", { account, contact_id: "suggested" })).toMatch(/not available for Microsoft accounts/);
  expect((await call("delete_contact", { account, contact_id })).deleted).toBe(true);
  expect(msFake.contacts[email].some((c) => c.id === contact_id)).toBe(false);
});
