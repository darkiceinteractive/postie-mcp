import { describe, expect, it, vi } from "vitest";
import { saveSuggestedContact } from "../src/outlook-contacts";
import { GraphError } from "../src/graph";
import type { ToolCtx } from "../src/tools";

const person = {
  id: "person1", personType: { class: "Person", subclass: "ImplicitContact" }, displayName: "Example Person",
  givenName: "Example", surname: "Person", scoredEmailAddresses: [{ address: "example@example.test" }],
  phones: [{ type: "Business", number: "0123456789" }, { type: "HOME", number: "0211111111" }, { type: "Mobile", number: "0411111111" }], companyName: "Example", jobTitle: "Manager",
};
const args = { account: "sample", contact_id: "person1" };
function fake(responses: unknown[]) {
  const request = vi.fn(async (_method: string, _path: string, _opts: unknown) => {
    const response = responses.shift(); if (response instanceof Error) throw response; return response;
  });
  return { request, ctx: { alias: "sample", graph: { request } } as unknown as ToolCtx };
}

describe("Microsoft suggested contacts", () => {
  it("reads an exact implicit person and creates one saved contact", async () => {
    const f = fake([{ value: [person] }, { id: "saved1", displayName: "Example Person", emailAddresses: [{ address: "example@example.test" }], businessPhones: ["0123456789"], homePhones: ["0211111111"], mobilePhone: "0411111111" }]);
    const result = await saveSuggestedContact(f.ctx, args);
    expect(result.contact).toMatchObject({ id: "saved1", source: "saved", emails: ["example@example.test"], phones: [{ type: "mobile", number: "0411111111" }, { type: "home", number: "0211111111" }, { type: "work", number: "0123456789" }] });
    expect(f.request.mock.calls[0][1]).toBe("people");
    expect(f.request.mock.calls[1][1]).toBe("contacts");
    expect(f.request.mock.calls[1][2]).toMatchObject({ noRetry: true, body: { displayName: "Example Person", businessPhones: ["0123456789"], homePhones: ["0211111111"], mobilePhone: "0411111111" } });
  });
  it.each([
    { ...person, id: "different" },
    { ...person, personType: { class: "Person", subclass: "PersonalContact" } },
    { ...person, personType: { class: "Person", subclass: "OrganizationUser" } },
  ])("refuses a different or non-suggested person before writing", async candidate => {
    const f = fake([{ value: [candidate] }]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow("not a suggested contact");
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("does not discard phone numbers that do not fit Outlook", async () => {
    const f = fake([{ value: [{ ...person, phones: Array.from({ length: 3 }, (_, i) => ({ type: "business", number: `555000${i}` })) }] }]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow("at most");
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("reports unconfirmed writes without repeating them", async () => {
    const f = fake([{ value: [person] }, new GraphError(503, "unavailable")]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow("Check your contacts before retrying");
    expect(f.request).toHaveBeenCalledTimes(2);
  });
  it("does not create a contact when the person lookup is denied", async () => {
    const f = fake([new GraphError(403, "denied")]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow("denied");
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("finds an exact ID on the second bounded page", async () => {
    const f = fake([{ value: [{ ...person, id: "other" }], "@odata.nextLink": "https://graph.example.test/opaque" }, { value: [person] }, { id: "saved1" }]);
    await saveSuggestedContact(f.ctx, args);
    expect(f.request.mock.calls[1][2]).toMatchObject({ query: { $skip: 1 }, noRetry: true });
    expect(f.request.mock.calls[2][1]).toBe("contacts");
  });
  it.each([
    { ...person, phones: [{ type: "BusinessFax", number: "555" }] },
    { ...person, phones: [{ type: "Mobile" }] },
    { ...person, phones: undefined },
    { ...person, scoredEmailAddresses: [{ address: "" }] },
  ])("refuses contact details that would be omitted or misclassified", async candidate => {
    const f = fake([{ value: [candidate] }]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow();
    expect(f.request).toHaveBeenCalledOnce();
  });
  it("does not write when the bounded list does not contain the person", async () => {
    const f = fake([{ value: [{ ...person, id: "other" }], "@odata.nextLink": "next" }, { value: [], "@odata.nextLink": "next" }]);
    await expect(saveSuggestedContact(f.ctx, args)).rejects.toThrow("invalid people list");
    expect(f.request).toHaveBeenCalledTimes(2);
  });
});
