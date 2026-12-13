import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { boundContactSearch, type Contact, type ContactGroupsResult, type ContactResult, type CreateContactArgs, type DeleteContactArgs, type GetContactArgs, type ListContactGroupsArgs, type SearchContactsArgs } from "./contacts-tools";

type Row = Record<string, unknown>;
const details = "emails,phones,address,categories";
const value = (x: unknown): string | null => typeof x === "string" && x.trim() ? x : null;
const rows = (x: unknown): Row[] => Array.isArray(x) ? x.filter((v): v is Row => !!v && typeof v === "object" && !Array.isArray(v)) : [];
const idOf = (x: unknown): string => {
  const id = typeof x === "string" ? x : "";
  if (!/^\d{1,128}$/.test(id)) throw new ToolError("Not a valid Zoho contact id. Use an id from search_contacts.");
  return id;
};
const client = (ctx: ToolCtx) => {
  if (!ctx.zoho) throw new ToolError("This tool needs a Zoho account");
  return ctx.zoho;
};

function toContact(ctx: ToolCtx, row: Row): Contact {
  const id = idOf(row.contact_id);
  const given = value(row.first_name), family = value(row.last_name);
  const name = [given, value(row.middle_name), family].filter(Boolean).join(" ") || null;
  const dateParts = [row.birth_year, row.birth_month, row.birth_day].map((v) => typeof v === "number" || typeof v === "string" ? String(v) : "");
  const birthday = /^\d{4}$/.test(dateParts[0]) && /^\d{1,2}$/.test(dateParts[1]) && /^\d{1,2}$/.test(dateParts[2])
    ? `${dateParts[0]}-${dateParts[1].padStart(2, "0")}-${dateParts[2].padStart(2, "0")}` : null;
  const time = Number(row.updated_time);
  const updated = Number.isFinite(time) && time > 0 && time <= 8640000000000000 ? new Date(time).toISOString() : null;
  const notes = value(row.notes);
  return {
    id, account: ctx.alias, source: "saved", name, given_name: given, family_name: family,
    emails: rows(row.emails).map((e) => value(e.email_id)).filter((e): e is string => !!e),
    phones: rows(row.phones).flatMap((p) => { const number = value(p.number); return number ? [{ number, type: value(p.type) ?? "other" }] : []; }),
    company: value(row.company), job_title: value(row.job_title),
    addresses: rows(row.address).map((a) => [a.street_addr, a.street_addr1, a.city, a.state, a.postal_code, a.country].map(value).filter(Boolean).join(", ")).filter(Boolean),
    birthday, notes: notes ? untrusted(ctx.alias, id, notes) : null,
    groups: rows(row.categories).flatMap((c) => typeof c.category_id === "string" && /^\d{1,128}$/.test(c.category_id) ? [c.category_id] : []),
    updated, writable: false,
  };
}

export async function searchContacts(ctx: ToolCtx, a: SearchContactsArgs) {
  const response = await client(ctx).request<{ contacts?: unknown; has_more?: boolean }>("contacts", "GET", "/accounts/self/contacts", {
    query: { q: a.query, include: details, page: 1, per_page: a.max_results },
  });
  if (!Array.isArray(response.contacts)) throw new ToolError("Zoho did not return a contact list.");
  const page = response.contacts.slice(0, a.max_results);
  const contacts = rows(page).map((row) => toContact(ctx, row));
  if (page.length !== contacts.length) throw new ToolError("Zoho returned an invalid contact.");
  return { account: ctx.alias, ...boundContactSearch(contacts), ...(response.has_more || response.contacts.length > a.max_results ? { more: true as const } : {}),
    ...(a.include_suggested ? { note: "Zoho searches saved contacts only. Suggested contacts were skipped." } : {}) };
}

export async function getContact(ctx: ToolCtx, a: GetContactArgs): Promise<ContactResult> {
  const id = idOf(a.contact_id);
  const response = await client(ctx).request<{ contacts?: unknown }>("contacts", "GET", `/accounts/self/contacts/${encodeURIComponent(id)}`, { query: { include: details } });
  if (!response.contacts || typeof response.contacts !== "object" || Array.isArray(response.contacts)) throw new ToolError("Zoho did not return a contact.");
  const contact = toContact(ctx, response.contacts as Row);
  if (contact.id !== id) throw new ToolError("Zoho returned a different contact.");
  return { account: ctx.alias, contact };
}

export async function listContactGroups(ctx: ToolCtx, _a: ListContactGroupsArgs): Promise<ContactGroupsResult> {
  const response = await client(ctx).request<{ categories?: unknown }>("contacts", "GET", "/accounts/self/categories");
  if (!Array.isArray(response.categories)) throw new ToolError("Zoho did not return contact groups.");
  const groups = rows(response.categories).flatMap((c) => {
    const name = value(c.category_name);
    return typeof c.category_id === "string" && /^\d{1,128}$/.test(c.category_id) && name ? [{ id: c.category_id, name }] : [];
  });
  return { account: ctx.alias, groups };
}

export async function createContact(ctx: ToolCtx, a: CreateContactArgs): Promise<ContactResult> {
  if (a.groups !== undefined) throw new ToolError("Zoho contact categories cannot be set when creating a contact.");
  if (a.name !== undefined && (a.given_name !== undefined || a.family_name !== undefined)) throw new ToolError("For Zoho contacts, give a full name or separate given and family names, not both.");
  const birthday = a.birthday?.split("-");
  const contact = {
    ...(a.name !== undefined || a.given_name !== undefined ? { first_name: a.given_name ?? a.name } : {}),
    ...(a.family_name !== undefined ? { last_name: a.family_name } : {}),
    ...(a.emails !== undefined ? { emails: a.emails.map((email_id, i) => ({ email_id, ...(i === 0 ? { is_primary: true } : {}) })) } : {}),
    ...(a.phones !== undefined ? { phones: a.phones } : {}),
    ...(a.company !== undefined ? { company: a.company } : {}),
    ...(a.job_title !== undefined ? { job_title: a.job_title } : {}),
    ...(a.addresses !== undefined ? { address: a.addresses.map((street_addr) => ({ street_addr })) } : {}),
    ...(birthday ? { birth_year: birthday[0], birth_month: birthday[1], birth_day: birthday[2] } : {}),
    ...(a.notes !== undefined ? { notes: a.notes } : {}),
  };
  const response = await client(ctx).request<{ contacts?: { contact_id?: unknown } }>("contacts", "POST", "/accounts/self/contacts", { body: { contacts: [contact] }, once: true });
  let id: string;
  try { id = idOf(response.contacts?.contact_id); } catch { throw new ToolError("Zoho did not confirm the new contact's id. Check contacts before trying again."); }
  try { return await getContact(ctx, { account: a.account, contact_id: id }); }
  catch { throw new ToolError(`Zoho created contact ${id}, but it could not be read back. Check the contact before trying again.`); }
}

export async function deleteContact(ctx: ToolCtx, a: DeleteContactArgs) {
  const id = idOf(a.contact_id);
  const response = await client(ctx).request<{ status_code?: unknown }>("contacts", "DELETE", `/accounts/self/contacts/${encodeURIComponent(id)}`, { once: true });
  if (response.status_code !== 204) throw new ToolError("Zoho did not confirm that the contact was deleted. Check before trying again.");
  return { account: ctx.alias, contact_id: id, deleted: true as const };
}
