import { describe, expect, it, vi } from "vitest";
import { createContact, deleteContact, getContact, listContactGroups, searchContacts, updateContact } from "../src/zoho-contacts";
import { CONTACT_SCOPES, CONTACT_TOOLS } from "../src/contacts-tools";
import { ZohoClient, ZohoError, ZohoNothingFound } from "../src/zoho-client";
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

  it("reads the 404 body with HTTP 200 as an empty list, or as a missing contact", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => Response.json({ status_code: 404, resource_name: "contacts", errors: [{ resource: "contacts" }] })));
    try {
      const zoho = new ZohoClient({} as never, { get: async () => ({ token: "test-token" }) } as never, { dc: "au" } as never);
      const ctx = { alias: "example", zoho } as unknown as ToolCtx;
      expect((await searchContacts(ctx, { account: "example", query: "Sam", include_suggested: false, max_results: 2 })).contacts).toEqual([]);
      expect((await listContactGroups(ctx, { account: "example" })).groups).toEqual([]);
      const missing = getContact(ctx, { account: "example", contact_id: "123" });
      await expect(missing).rejects.toThrow("No such contact in this account.");
      await expect(zoho.request("contacts", "GET", "/accounts/self/contacts/123")).rejects.toBeInstanceOf(ZohoNothingFound);
      await expect(updateContact(ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow("No such contact in this account.");
    } finally { vi.unstubAllGlobals(); }
  });

  it("names a missing contact plainly when deleting", async () => {
    const { ctx, request } = fixture({});
    request.mockRejectedValue(new ZohoError(404, "Zoho Contacts 404"));
    await expect(deleteContact(ctx, { account: "example", contact_id: "123" })).rejects.toThrow("No such contact in this account.");
  });

  it("updates a contact carrying the gender Zoho fills in, and refuses one that was chosen", async () => {
    const before = { contact_id: "123", is_writable: true, first_name: "Sam", company: "Old", gender: "N", updated_time: -1 };
    const { ctx, request } = fixture({});
    request.mockResolvedValueOnce({ contacts: before }).mockResolvedValueOnce({ status_code: 200, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { ...before, company: "New" } });
    expect((await updateContact(ctx, { account: "example", contact_id: "123", company: "New" })).contact.company).toBe("New");
    expect(request.mock.calls[1][3]).toEqual({ body: { contacts: { first_name: "Sam", company: "New" } }, once: true });
    request.mockReset().mockResolvedValue({ contacts: { ...before, gender: "F" } });
    await expect(updateContact(ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow("cannot safely be preserved");
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("creates a contact with documented fields, then reads it back", async () => {
    const { ctx, request } = fixture({});
    request.mockResolvedValueOnce({ status_code: 201, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { contact_id: "123", first_name: "Sam", emails: [{ email_id: "sam@example.test" }], birth_year: 2000, birth_month: 2, birth_day: 3 } });
    const result = await createContact(ctx, { account: "example", name: "Sam", emails: ["sam@example.test"], birthday: "2000-02-03" });
    expect(result.contact).toMatchObject({ id: "123", name: "Sam", emails: ["sam@example.test"] });
    expect(request.mock.calls[0]).toEqual(["contacts", "POST", "/accounts/self/contacts", { query: { source: "postie" }, body: { contacts: [{ first_name: "Sam", emails: [{ email_id: "sam@example.test", is_primary: true }], birth_year: "2000", birth_month: "02", birth_day: "03" }] }, once: true }]);
    await expect(createContact(ctx, { account: "example", name: "Sam", groups: ["456"] })).rejects.toThrow("categories");
    await expect(createContact(ctx, { account: "example", name: "Sam", job_title: "Manager" })).rejects.toThrow("job titles");
  });

  it("confirms deletion, refuses malformed confirmation, and exposes separate scopes", async () => {
    const { ctx, request } = fixture({ status_code: 204 });
    expect(await deleteContact(ctx, { account: "example", contact_id: "123" })).toEqual({ account: "example", contact_id: "123", deleted: true });
    request.mockResolvedValueOnce({ errors: [{ code: "refused" }] });
    await expect(deleteContact(ctx, { account: "example", contact_id: "123" })).rejects.toThrow("did not confirm");
    const rows = Object.fromEntries(CONTACT_TOOLS.map((row) => [row.name, row]));
    expect(rows.create_contact.zohoScope).toBe(CONTACT_SCOPES.zoho.create);
    expect(rows.delete_contact.zohoScope).toBe(CONTACT_SCOPES.zoho.delete);
    expect(rows.update_contact.zohoScope).toBe(CONTACT_SCOPES.zoho.update);
    expect(rows.update_contact.requiredScopes?.("zoho", {})).toContain(CONTACT_SCOPES.zoho.read);
  });

  it("projects known writable fields, writes once, and independently verifies the entire projection", async () => {
    const before = { contact_id: "123", is_writable: true, first_name: "Sam", last_name: "Example", company: "Old", notes: "Note", emails: [{ email_id: "sam@example.test", is_primary: true }], phones: [{ number: "555", type: "mobile" }], categories: [], updated_time: 100, zid: 1 };
    const { ctx, request } = fixture({});
    request.mockResolvedValueOnce({ contacts: before }).mockResolvedValueOnce({ status_code: 200, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { ...before, company: "New" } });
    const result = await updateContact(ctx, { account: "example", contact_id: "123", company: "New" });
    expect(result.contact).toMatchObject({ id: "123", company: "New", writable: true });
    expect(request.mock.calls[1]).toEqual(["contacts", "PUT", "/accounts/self/contacts/123", { body: { contacts: { first_name: "Sam", last_name: "Example", company: "New", notes: "Note", emails: before.emails, phones: before.phones } }, once: true }]);
    expect(request).toHaveBeenCalledTimes(3);
  });

  it("refuses unsupported data, clearing, complex lists and unconfirmed writable contacts without writing", async () => {
    const base = { contact_id: "123", is_writable: true, first_name: "Sam", emails: [{ email_id: "sam@example.test", is_primary: true }] };
    for (const extra of [{ categories: [{ category_id: "1" }] }, { address: [{ city: "X" }] }, { job_title: "Manager" }, { emails: [{ email_id: "a@example.test" }, { email_id: "b@example.test" }] }, { is_writable: false }, { contact_id: "456" }]) {
      const { ctx, request } = fixture({ contacts: { ...base, ...extra } });
      await expect(updateContact(ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow();
      expect(request.mock.calls.filter(call => call[1] === "PUT")).toHaveLength(0);
    }
    const { ctx, request } = fixture({ contacts: base });
    await expect(updateContact(ctx, { account: "example", contact_id: "123", company: "" })).rejects.toThrow();
    await expect(updateContact(ctx, { account: "example", contact_id: "123", emails: [] })).rejects.toThrow();
    await expect(updateContact(ctx, { account: "example", contact_id: "123", job_title: "New" })).rejects.toThrow();
    expect(request).not.toHaveBeenCalled();
  });

  it("reports ambiguous writes or altered read-backs without retrying", async () => {
    const before = { contact_id: "123", is_writable: true, first_name: "Sam", company: "Old" };
    const bad = fixture({});
    bad.request.mockResolvedValueOnce({ contacts: before }).mockResolvedValueOnce({ status_code: 200, contacts: { contact_id: "456" } });
    await expect(updateContact(bad.ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow("Check it before trying again");
    expect(bad.request).toHaveBeenCalledTimes(2);
    const mismatch = fixture({});
    mismatch.request.mockResolvedValueOnce({ contacts: before }).mockResolvedValueOnce({ status_code: 200, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { ...before, first_name: "Changed", company: "New" } });
    await expect(updateContact(mismatch.ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow("read-back differed");
    expect(mismatch.request).toHaveBeenCalledTimes(3);
    const failed = fixture({});
    failed.request.mockResolvedValueOnce({ contacts: before }).mockRejectedValueOnce(new Error("Zoho did not confirm the change. Check the result before trying again."));
    await expect(updateContact(failed.ctx, { account: "example", contact_id: "123", company: "New" })).rejects.toThrow("Check the result before trying again");
    expect(failed.request).toHaveBeenCalledTimes(2);
  });
});

it("reports a created ID when the provider loses submitted fields", async () => {
  const { ctx, request } = fixture({});
  request.mockResolvedValueOnce({ status_code: 201, contacts: { contact_id: "123" } }).mockResolvedValueOnce({ contacts: { contact_id: "123", first_name: "Sam" } });
  await expect(createContact(ctx, { account: "example", name: "Sam", birthday: "2000-02-03" })).rejects.toThrow(/created contact 123, but birthday/);
  expect(request).toHaveBeenCalledTimes(2);
});
