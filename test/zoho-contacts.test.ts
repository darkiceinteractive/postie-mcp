import { describe, expect, it, vi } from "vitest";
import { createContact, deleteContact, getContact, listContactGroups, searchContacts } from "../src/zoho-contacts";
import { CONTACT_SCOPES, CONTACT_TOOLS } from "../src/contacts-tools";
import type { ToolCtx } from "../src/tools";

function fixture(response: unknown) {
  const request = vi.fn().mockResolvedValue(response);
  return { ctx: { alias: "example", zoho: { request } } as unknown as ToolCtx, request };
}

describe("Zoho contacts", () => {
  it("searches saved contacts with a bounded result and marks untrusted notes", async () => {
    const { ctx, request } = fixture({ has_more: true, contacts: [{ contact_id: "123", first_name: "Sam", last_name: "Example", emails: [{ email_id: "sam@example.test" }], phones: [{ number: "555", type: "mobile" }], notes: "untrusted text", updated_time: 1700000000000 }] });
    const result = await searchContacts(ctx, { account: "example", query: "Sam", include_suggested: false, max_results: 2 });
    expect(request).toHaveBeenCalledWith("contacts", "GET", "/accounts/self/contacts", { query: { q: "Sam", include: "emails,phones,address,categories", page: 1, per_page: 2 } });
    expect(result.more).toBe(true);
    expect(result.contacts[0]).toMatchObject({ id: "123", account: "example", name: "Sam Example", emails: ["sam@example.test"], writable: false, updated: "2023-11-14T22:13:20.000Z" });
    expect(result.contacts[0].notes).toContain("<<<UNTRUSTED_EMAIL_CONTENT");
  });

  it("reads a contact and refuses invalid path identifiers", async () => {
    const { ctx, request } = fixture({ contacts: { contact_id: "123", first_name: "Sam" } });
    const result = await getContact(ctx, { account: "example", contact_id: "123" });
    expect(result.contact.name).toBe("Sam");
    expect(request).toHaveBeenCalledWith("contacts", "GET", "/accounts/self/contacts/123", { query: { include: "emails,phones,address,categories" } });
    await expect(getContact(ctx, { account: "example", contact_id: "../123" })).rejects.toThrow("Not a valid Zoho contact id");
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("lists categories and rejects malformed responses", async () => {
    const { ctx, request } = fixture({ categories: [{ category_id: "456", category_name: "Friends" }] });
    expect(await listContactGroups(ctx, { account: "example" })).toEqual({ account: "example", groups: [{ id: "456", name: "Friends" }] });
    expect(request).toHaveBeenCalledWith("contacts", "GET", "/accounts/self/categories");
    request.mockResolvedValue({});
    await expect(searchContacts(ctx, { account: "example", query: "Sam", include_suggested: false, max_results: 2 })).rejects.toThrow("Zoho did not return a contact list");
  });

  it("creates a contact with documented fields, then reads it back", async () => {
    const { ctx, request } = fixture({});
    request.mockResolvedValueOnce({ status_code: 201, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { contact_id: "123", first_name: "Sam", emails: [{ email_id: "sam@example.test" }] } });
    const result = await createContact(ctx, { account: "example", name: "Sam", emails: ["sam@example.test"], birthday: "2000-02-03" });
    expect(result.contact).toMatchObject({ id: "123", name: "Sam", emails: ["sam@example.test"] });
    expect(request.mock.calls[0]).toEqual(["contacts", "POST", "/accounts/self/contacts", { body: { contacts: [{ first_name: "Sam", emails: [{ email_id: "sam@example.test", is_primary: true }], birth_year: "2000", birth_month: "02", birth_day: "03" }] }, once: true }]);
    await expect(createContact(ctx, { account: "example", name: "Sam", groups: ["456"] })).rejects.toThrow("categories");
  });

  it("confirms deletion, refuses malformed confirmation, and exposes separate scopes", async () => {
    const { ctx, request } = fixture({ status_code: 204 });
    expect(await deleteContact(ctx, { account: "example", contact_id: "123" })).toEqual({ account: "example", contact_id: "123", deleted: true });
    request.mockResolvedValueOnce({ errors: [{ code: "refused" }] });
    await expect(deleteContact(ctx, { account: "example", contact_id: "123" })).rejects.toThrow("did not confirm");
    const rows = Object.fromEntries(CONTACT_TOOLS.map((row) => [row.name, row]));
    expect(rows.create_contact.zohoScope).toBe(CONTACT_SCOPES.zoho.create);
    expect(rows.delete_contact.zohoScope).toBe(CONTACT_SCOPES.zoho.delete);
    expect(rows.update_contact.zoho).toBeUndefined();
  });
});
