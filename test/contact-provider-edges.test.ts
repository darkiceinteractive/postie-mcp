import { describe, expect, it, vi } from "vitest";
import type { ToolCtx } from "../src/tools";
import { updateContactInput } from "../src/contacts-tools";
import { GoogleApiError } from "../src/google-api";
import { GraphError } from "../src/graph";
import * as google from "../src/google-contacts";
import * as microsoft from "../src/outlook-contacts";
import * as zoho from "../src/zoho-contacts";

const account = "contacts";
const saved = { account, contact_id: "people/c123" };
const outlookId = { account, contact_id: "ms1" };
const zohoId = { account, contact_id: "123" };
const search = { account, query: "Lee", include_suggested: true, max_results: 3 };

// Return exactly the scripted pages. An unexpected retry or write must fail the test.
function fixture(client: "google" | "graph" | "zoho", ...responses: unknown[]) {
  const request = vi.fn(async (..._args: unknown[]) => {
    if (!responses.length) throw new Error("Unexpected contact request");
    const next = responses.shift();
    if (next instanceof Error) throw next;
    return next;
  });
  return { request, ctx: { alias: account, [client]: { request } } as unknown as ToolCtx };
}

describe("Google People", () => {
  it("maps alternate address forms without inventing a missing birthday year or phone type", async () => {
    const { ctx } = fixture("google", {
      resourceName: saved.contact_id, phoneNumbers: [{}, { value: "5550" }],
      addresses: [{ formattedValue: "1 Sample St\nTown" }, { streetAddress: "2 Example St", region: "North", country: "AU" }, {}],
      birthdays: [{ date: { month: 2, day: 3 } }], metadata: { sources: [{}, { updateTime: "2026-10-01T00:00:00Z" }] },
    });
    expect((await google.getContact(ctx, saved)).contact).toMatchObject({
      name: null, birthday: null, phones: [{ number: "5550", type: "other" }], emails: [],
      addresses: ["1 Sample St, Town", "2 Example St, North, AU"], updated: "2026-10-01T00:00:00Z",
    });
  });

  it("bounds provider collections and keeps the note boundary and original id", async () => {
    const person = { resourceName: saved.contact_id, biographies: [{ value: "x".repeat(2600) }],
      addresses: Array(6).fill({ formattedValue: "a".repeat(510) }),
      phoneNumbers: [{ value: "9".repeat(101) }, { value: "555" }],
      emailAddresses: [{ value: "a".repeat(321) }, { value: "lee@example.test" }],
      memberships: [{ contactGroupMembership: { contactGroupResourceName: "x".repeat(513) } }],
    };
    const { ctx, request } = fixture("google", {}, { results: [{ person }, { person }, {}, { person: { resourceName: "people/c456" } }] });
    const result = await google.searchContacts(ctx, { ...search, max_results: 1 });
    expect(result.truncated).toBe(true);
    expect(result.contacts).toMatchObject([{ id: saved.contact_id, emails: ["lee@example.test"], phones: [{ number: "555" }], groups: [] }]);
    expect(result.contacts[0].addresses).toEqual(Array(5).fill("a".repeat(500)));
    expect(result.contacts[0].notes).toMatch(/\[truncated\]\n<<<END_UNTRUSTED_EMAIL_CONTENT>>>$/);
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("follows group pages, omits nameless ids and falls back to a resource name", async () => {
    const { ctx, request } = fixture("google",
      { contactGroups: [{ name: "No id" }, { resourceName: "contactGroups/1" }], nextPageToken: "next" },
      { contactGroups: [{ resourceName: "contactGroups/2", name: "Personal", formattedName: "Home" }] });
    expect((await google.listContactGroups(ctx, { account })).groups).toEqual([
      { id: "contactGroups/1", name: "contactGroups/1" }, { id: "contactGroups/2", name: "Home" },
    ]);
    expect(request.mock.calls[1][2]).toMatchObject({ query: { pageToken: "next" } });
  });

  it("separates missing permission, missing contact, quota and service errors", async () => {
    const { ctx } = fixture("google", new GoogleApiError(403, "Forbidden"), new GoogleApiError(404, "Gone"),
      new GoogleApiError(429, "Busy"), new GoogleApiError(503, "Unavailable"), new Error("Offline"));
    for (const expected of [/not granted/, /could not find/, /rate limiting/, /503: Unavailable/, /Offline/]) {
      await expect(google.getContact(ctx, saved)).rejects.toThrow(expected);
    }
  });

  it("does not silently drop a failed suggestion lookup for a rate limit", async () => {
    const { ctx } = fixture("google", {}, { results: [{ person: { resourceName: saved.contact_id } }] }, new GoogleApiError(429, "Busy"));
    await expect(google.searchContacts(ctx, search)).rejects.toThrow(/rate limiting/);
  });

  it("keeps suggestion ids out of saved-contact operations and vice versa", async () => {
    const { ctx, request } = fixture("google");
    const suggestion = { account, contact_id: "otherContacts/abc" };
    await expect(google.getContact(ctx, suggestion)).rejects.toThrow(/cannot read a suggested/);
    await expect(google.updateContact(ctx, { ...suggestion, company: "Sample" })).rejects.toThrow(/cannot be changed/);
    await expect(google.deleteContact(ctx, suggestion)).rejects.toThrow(/cannot be deleted/);
    await expect(google.saveSuggestedContact(ctx, saved)).rejects.toThrow(/Not a suggested/);
    await expect(google.getContact(ctx, outlookId)).rejects.toThrow(/Not a saved/);
    await expect(google.createContact(ctx, { account, name: "Lee", groups: ["Unknown"] })).rejects.toThrow(/group id/);
    expect(request).not.toHaveBeenCalled();
  });

  it("preserves the default group once and serialises an explicit birthday, address and note", async () => {
    const { ctx, request } = fixture("google", { resourceName: saved.contact_id, birthdays: [{ date: { year: 2000, month: 2, day: 29 } }] });
    const groups = ["contactGroups/myContacts", "contactGroups/1"];
    const result = await google.createContact(ctx, { account, given_name: "Lee", groups: [...groups, groups[1]],
      addresses: ["PO Box 8"], birthday: "2000-02-29", notes: "Met at work" });
    expect(result.contact.birthday).toBe("2000-02-29");
    expect(request.mock.calls[0][2]).toMatchObject({ body: {
      addresses: [{ formattedValue: "PO Box 8" }], birthdays: [{ date: { year: 2000, month: 2, day: 29 } }],
      memberships: groups.map(contactGroupResourceName => ({ contactGroupMembership: { contactGroupResourceName } })),
      biographies: [{ contentType: "TEXT_PLAIN", value: "Met at work" }],
    } });
  });

  it("requires a version for updates and never retries a denial or an uncertain transport error", async () => {
    const args = { ...saved, notes: "Change" };
    const noVersion = fixture("google", { metadata: { sources: [{ type: "CONTACT" }] } });
    await expect(google.updateContact(noVersion.ctx, args)).rejects.toThrow(/version/);
    expect(noVersion.request).toHaveBeenCalledTimes(1);
    const current = { metadata: { sources: [{ type: "CONTACT", etag: "v1" }] } };
    for (const failure of [new GoogleApiError(403, "Forbidden"), new Error("Offline")]) {
      const { ctx, request } = fixture("google", current, failure);
      await expect(google.updateContact(ctx, args)).rejects.toThrow(/not granted|Offline/);
      expect(request.mock.calls.map(c => c[0])).toEqual(["GET", "PATCH"]);
    }
  });
});

describe("Outlook contacts", () => {
  const candidate = { id: outlookId.contact_id, personType: { subclass: "ImplicitContact" }, phones: [], scoredEmailAddresses: [] };

  it("matches telephone digits across punctuation, omitting empty addresses and unknown birth years", async () => {
    const { ctx } = fixture("graph", { value: [
      { id: "1", homePhones: ["(02) 555 1234"], birthday: "1604-06-15", emailAddresses: [{}, { address: " " }] },
      { id: "2", businessPhones: ["555-1234"], birthday: "0001-06-15" }, { id: "3", mobilePhone: "765-4321" },
    ] }, { value: [] });
    const result = await microsoft.searchContacts(ctx, { ...search, query: "555 1234", include_suggested: false });
    expect(result.contacts).toMatchObject([{ id: "1", birthday: null, emails: [] }, { id: "2", birthday: null }]);
  });

  it("keeps only implicit suggestions, with unknown phone types marked other and absent emails omitted", async () => {
    const { ctx } = fixture("graph", {}, { value: [{ id: "directory" }, { ...candidate, phones: [{ number: "555" }, {}], scoredEmailAddresses: [{}] }] }, { value: [] });
    const result = await microsoft.searchContacts(ctx, search);
    expect(result.contacts).toMatchObject([{ id: candidate.id, writable: false, emails: [], phones: [{ type: "other", number: "555" }] }]);
  });

  it("propagates a people service outage and a refused contact read", async () => {
    const { ctx } = fixture("graph", {}, new GraphError(503, "Busy"), {}, new GraphError(403, "Refused"));
    await expect(microsoft.searchContacts(ctx, search)).rejects.toThrow("Busy");
    await expect(microsoft.getContact(ctx, outlookId)).rejects.toThrow("Refused");
  });

  it("does not start a save if there is insufficient budget for a lookup and write", async () => {
    const { ctx, request } = fixture("graph");
    await expect(microsoft.saveSuggestedContact({ ...ctx, callBudget: 2 }, outlookId)).rejects.toThrow(/budget/);
    expect(request).not.toHaveBeenCalled();
  });

  it.each([
    [{}, /invalid people list/],
    [{ value: Array(251).fill(candidate) }, /invalid people list/],
    [{ value: [candidate, candidate] }, /ambiguous/],
    [{ value: [candidate] }, /no name, company or email/],
    [{ value: [{ ...candidate, phones: [{ number: "123" }] }] }, /safe Outlook contact slot/],
    [{ value: [{ ...candidate, scoredEmailAddresses: [{}] }] }, /cannot be copied safely/],
  ] as const)("refuses unsafe suggested contact data before posting, case %#", async (page, message) => {
    const { ctx, request } = fixture("graph", page);
    await expect(microsoft.saveSuggestedContact(ctx, outlookId)).rejects.toThrow(message);
    expect(request.mock.calls.map(c => c[0])).toEqual(["GET"]);
  });

  it("distinguishes a refused copy from a missing confirmation and does not repeat either", async () => {
    const match = { value: [{ ...candidate, companyName: "Example" }] };
    const { ctx, request } = fixture("graph", match, new GraphError(403, "No permission"), match, { id: " " });
    await expect(microsoft.saveSuggestedContact(ctx, outlookId)).rejects.toThrow("No permission");
    await expect(microsoft.saveSuggestedContact(ctx, outlookId)).rejects.toThrow(/did not confirm/);
    expect(request.mock.calls.map(c => c[0])).toEqual(["GET", "POST", "GET", "POST"]);
    expect(request.mock.calls[1][2]).toMatchObject({ noRetry: true, body: { companyName: "Example" } });
  });

  it("does not rewrite the same folder and patches only the requested birthday when provided", async () => {
    const now = { id: "ms1", parentFolderId: "folder" };
    const { ctx, request } = fixture("graph", now, {}, now, {}, { ...now, birthday: "2000-02-29T00:00:00Z" });
    const args = { ...outlookId, groups: ["folder"] };
    await microsoft.updateContact(ctx, args);
    expect(request.mock.calls.map(c => c[0])).toEqual(["GET", "GET"]);
    const result = await microsoft.updateContact(ctx, { ...args, birthday: "2000-02-29" });
    expect(request.mock.calls[4]).toEqual(["PATCH", "contacts/ms1", { body: { birthday: "2000-02-29T00:00:00Z" } }]);
    expect(result.contact.birthday).toBe("2000-02-29");
  });
});

describe("Zoho contacts", () => {
  const record = { contact_id: zohoId.contact_id, is_writable: true };
  const confirmation = { status_code: 200, contacts: { contact_id: zohoId.contact_id } };

  it("drops empty fields and unknown categories, while preserving an incomplete result notice", async () => {
    const { ctx } = fixture("zoho", { contacts: [{ contact_id: "123", phones: [{}, { number: "555" }],
      emails: [{ email_id: "" }], address: [{}, { city: "Sample", country: "AU" }], categories: [{ category_id: "18" }, {}] }, { contact_id: "456" }] });
    const result = await zoho.searchContacts(ctx, { ...search, max_results: 1 });
    expect(result).toMatchObject({ more: true, note: expect.stringContaining("saved contacts only"), contacts: [{
      id: "123", name: null, writable: false, emails: [], addresses: ["Sample, AU"], groups: ["18"], phones: [{ number: "555", type: "other" }],
    }] });
  });

  it("refuses incomplete contact pages and missing or mismatched single-record responses", async () => {
    const { ctx } = fixture("zoho", { contacts: [record, null] }, { contacts: [] }, { contacts: { contact_id: "456" } }, {});
    await expect(zoho.searchContacts(ctx, search)).rejects.toThrow(/invalid contact/);
    await expect(zoho.getContact(ctx, zohoId)).rejects.toThrow(/did not return a contact/);
    await expect(zoho.getContact(ctx, zohoId)).rejects.toThrow(/different contact/);
    await expect(zoho.updateContact(ctx, { ...zohoId, company: "New" })).rejects.toThrow(/did not return a contact/);
  });

  it("rejects a missing category list and drops entries missing a name or usable id", async () => {
    const { ctx } = fixture("zoho", {}, { categories: [
      { category_id: "7", category_name: "Friends" }, { category_id: "8", category_name: " " }, { category_id: 8, category_name: "Other" },
    ] });
    await expect(zoho.listContactGroups(ctx, { account })).rejects.toThrow(/contact groups/);
    expect((await zoho.listContactGroups(ctx, { account })).groups).toEqual([{ id: "7", name: "Friends" }]);
  });

  it("refuses conflicting names before creation and stops after a missing id or failed read-back", async () => {
    const { ctx, request } = fixture("zoho", {}, confirmation, new Error("Offline"));
    const args = { account, given_name: "Lee", family_name: "Sample" };
    await expect(zoho.createContact(ctx, { ...args, name: "Lee Sample" })).rejects.toThrow(/not both/);
    expect(request).not.toHaveBeenCalled();
    await expect(zoho.createContact(ctx, args)).rejects.toThrow(/did not confirm/);
    await expect(zoho.createContact(ctx, args)).rejects.toThrow(/created contact 123.*not be read back/);
    expect(request.mock.calls.map(c => c[1])).toEqual(["POST", "POST", "GET"]);
  });

  it("checks every supplied contact field against the saved record after creation", async () => {
    const phones = [{ number: "555", type: "mobile" as const }];
    const emails = ["first@example.test", "second@example.test"];
    const { ctx, request } = fixture("zoho", confirmation, { contacts: { ...record, first_name: "Lee", last_name: "Sample",
      company: "Example", notes: "Office", phones, emails: emails.map(email_id => ({ email_id })), address: [{ street_addr: "PO Box 5" }] } });
    const result = await zoho.createContact(ctx, { account, given_name: "Lee", family_name: "Sample", company: "Example",
      emails, phones, addresses: ["PO Box 5"], notes: "Office" });
    expect(result.contact).toMatchObject({ emails, phones, notes: expect.stringContaining("UNTRUSTED_EMAIL_CONTENT") });
    expect(request.mock.calls[0][3]).toMatchObject({ once: true, body: { contacts: [{ emails: [
      { email_id: emails[0], is_primary: true }, { email_id: emails[1] },
    ] }] } });
  });

  it.each([
    { first_name: 123 }, { phones: [null] }, { phones: [{ number: "555", type: "" }] },
    { phones: [{ number: "555", type: "home", extension: "4" }] }, { emails: [{ email_id: "" }] },
    { emails: [{ email_id: "lee@example.test", is_primary: "yes" }] },
  ])("stops before replacement when existing fields cannot be preserved, case %#", async fields => {
    const { ctx, request } = fixture("zoho", { contacts: { ...record, ...fields } });
    await expect(zoho.updateContact(ctx, { ...zohoId, company: "New" })).rejects.toThrow(/no change was made/);
    expect(request.mock.calls.map(c => c[1])).toEqual(["GET"]);
  });

  it("updates supported fields together and independently verifies the preserved company", async () => {
    const before = { ...record, company: "Example", first_name: "", phones: [], emails: [] };
    const phones = [{ type: "work" as const, number: "555" }];
    const replacement = { company: "Example", first_name: "Ari", last_name: "Sample", phones,
      emails: [{ email_id: "ari@example.test", is_primary: true }], notes: "Office" };
    const { ctx, request } = fixture("zoho", { contacts: before }, confirmation, { contacts: { ...record, ...replacement } });
    const args = updateContactInput.parse({ ...zohoId, given_name: "Ari", family_name: "Sample",
      phones, emails: ["ari@example.test"], notes: "Office" });
    const result = await zoho.updateContact(ctx, args);
    expect(request.mock.calls[1][3]).toEqual({ body: { contacts: replacement }, once: true });
    expect(request.mock.calls.map(c => c[1])).toEqual(["GET", "PUT", "GET"]);
    expect(result.contact).toMatchObject({ name: "Ari Sample", company: "Example", phones });
  });

  it("reports a lost read-back after a confirmed edit without repeating the write", async () => {
    const { ctx, request } = fixture("zoho", { contacts: record }, confirmation, { contacts: { ...record, is_writable: false } });
    await expect(zoho.updateContact(ctx, { ...zohoId, company: "Example" })).rejects.toThrow(/accepted.*could not be verified/);
    expect(request.mock.calls.map(c => c[1])).toEqual(["GET", "PUT", "GET"]);
  });
});
