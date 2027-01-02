import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";
import { ZohoError, ZohoNothingFound } from "./zoho-client";
import { boundContactSearch, type Contact, type ContactGroupsResult, type ContactResult, type CreateContactArgs, type DeleteContactArgs, type GetContactArgs, type ListContactGroupsArgs, type SearchContactsArgs, type UpdateContactArgs } from "./contacts-tools";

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

const listOrNothing = <T>(request: Promise<T>, empty: T): Promise<T> => request.catch((e) => {
  if (e instanceof ZohoNothingFound) return empty;
  throw e;
});

/** For a request that names one contact. */
const found = <T>(request: Promise<T>): Promise<T> => request.catch((e) => {
  if (e instanceof ZohoError && e.status === 404) throw new ToolError("No such contact in this account.");
  throw e;
});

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
    updated, writable: row.is_writable === true,
  };
}

export async function searchContacts(ctx: ToolCtx, a: SearchContactsArgs) {
  const response = await listOrNothing(client(ctx).request<{ contacts?: unknown; has_more?: boolean }>("contacts", "GET", "/accounts/self/contacts", {
    query: { q: a.query, include: details, page: 1, per_page: a.max_results },
  }), { contacts: [] });
  if (!Array.isArray(response.contacts)) throw new ToolError("Zoho did not return a contact list.");
  const page = response.contacts.slice(0, a.max_results);
  const contacts = rows(page).map((row) => toContact(ctx, row));
  if (page.length !== contacts.length) throw new ToolError("Zoho returned an invalid contact.");
  return { account: ctx.alias, ...boundContactSearch(contacts), ...(response.has_more || response.contacts.length > a.max_results ? { more: true as const } : {}),
    ...(a.include_suggested ? { note: "Zoho searches saved contacts only. Suggested contacts were skipped." } : {}) };
}

export async function getContact(ctx: ToolCtx, a: GetContactArgs): Promise<ContactResult> {
  const id = idOf(a.contact_id);
  const response = await found(client(ctx).request<{ contacts?: unknown }>("contacts", "GET", `/accounts/self/contacts/${encodeURIComponent(id)}`, { query: { include: details } }));
  if (!response.contacts || typeof response.contacts !== "object" || Array.isArray(response.contacts)) throw new ToolError("Zoho did not return a contact.");
  const contact = toContact(ctx, response.contacts as Row);
  if (contact.id !== id) throw new ToolError("Zoho returned a different contact.");
  return { account: ctx.alias, contact };
}

export async function listContactGroups(ctx: ToolCtx, _a: ListContactGroupsArgs): Promise<ContactGroupsResult> {
  const response = await listOrNothing(client(ctx).request<{ categories?: unknown }>("contacts", "GET", "/accounts/self/categories"), { categories: [] });
  if (!Array.isArray(response.categories)) throw new ToolError("Zoho did not return contact groups.");
  const groups = rows(response.categories).flatMap((c) => {
    const name = value(c.category_name);
    return typeof c.category_id === "string" && /^\d{1,128}$/.test(c.category_id) && name ? [{ id: c.category_id, name }] : [];
  });
  return { account: ctx.alias, groups };
}

export async function createContact(ctx: ToolCtx, a: CreateContactArgs): Promise<ContactResult> {
  if (a.groups !== undefined) throw new ToolError("Zoho contact categories cannot be set when creating a contact.");
  if (a.job_title !== undefined) throw new ToolError("Zoho contact job titles cannot be set reliably.");
  if (a.name !== undefined && (a.given_name !== undefined || a.family_name !== undefined)) throw new ToolError("For Zoho contacts, give a full name or separate given and family names, not both.");
  const birthday = a.birthday?.split("-");
  const contact = {
    ...(a.name !== undefined || a.given_name !== undefined ? { first_name: a.given_name ?? a.name } : {}),
    ...(a.family_name !== undefined ? { last_name: a.family_name } : {}),
    ...(a.emails !== undefined ? { emails: a.emails.map((email_id, i) => ({ email_id, ...(i === 0 ? { is_primary: true } : {}) })) } : {}),
    ...(a.phones !== undefined ? { phones: a.phones } : {}),
    ...(a.company !== undefined ? { company: a.company } : {}),
    ...(a.addresses !== undefined ? { address: a.addresses.map((street_addr) => ({ street_addr })) } : {}),
    ...(birthday ? { birth_year: birthday[0], birth_month: birthday[1], birth_day: birthday[2] } : {}),
    ...(a.notes !== undefined ? { notes: a.notes } : {}),
  };
  const response = await client(ctx).request<{ contacts?: { contact_id?: unknown } }>("contacts", "POST", "/accounts/self/contacts", { query: { source: "postie" }, body: { contacts: [contact] }, once: true });
  let id: string;
  try { id = idOf(response.contacts?.contact_id); } catch { throw new ToolError("Zoho did not confirm the new contact's id. Check contacts before trying again."); }
  let saved: ContactResult;
  try { saved = await getContact(ctx, { account: a.account, contact_id: id }); }
  catch { throw new ToolError(`Zoho created contact ${id}, but it could not be read back. Check the contact before trying again.`); }
  const expected = { given_name: a.given_name ?? a.name, family_name: a.family_name, company: a.company,
    birthday: a.birthday, emails: a.emails, phones: a.phones, addresses: a.addresses,
    notes: a.notes ? untrusted(ctx.alias, id, a.notes) : undefined };
  for (const [key, value] of Object.entries(expected)) {
    if (value !== undefined && JSON.stringify(saved.contact[key as keyof Contact]) !== JSON.stringify(value)) {
      throw new ToolError(`Zoho created contact ${id}, but ${key} did not match on read-back. Check it before trying again.`);
    }
  }
  return saved;
}

const absent = (v: unknown): boolean => v === undefined || v === null || v === "" || (Array.isArray(v) && v.length === 0);
const unsafe = (): never => { throw new ToolError("Zoho contact has unsupported data or fields that cannot safely be preserved; no change was made."); };
const metadata = new Set(["contact_id", "is_writable", "created_time", "updated_time", "is_active", "contact_type", "primary_email_id", "own_org", "zid", "photo_url", "contact_zuid", "status"]);
const scalars = ["first_name", "last_name", "company", "notes"] as const;

function project(row: Row): Row {
  const out: Row = {};
  for (const [key, v] of Object.entries(row)) {
    // "N" is what Zoho fills in when no gender was given.
    if (metadata.has(key) || (key === "gender" && v === "N")) continue;
    if ((scalars as readonly string[]).includes(key)) {
      if (!absent(v)) { if (typeof v !== "string") return unsafe(); out[key] = v; }
      continue;
    }
    if (key === "emails" || key === "phones") {
      if (absent(v)) continue;
      if (!Array.isArray(v) || v.length > 1) return unsafe();
      out[key] = v.map(item => {
        if (!item || typeof item !== "object" || Array.isArray(item)) return unsafe();
        const entry = item as Row, allowed = key === "emails" ? ["email_id", "is_primary"] : ["number", "type"];
        for (const [field, data] of Object.entries(entry)) if (!allowed.includes(field) && !absent(data)) return unsafe();
        if (key === "emails") {
          if (typeof entry.email_id !== "string" || !entry.email_id.trim() || (entry.is_primary !== undefined && typeof entry.is_primary !== "boolean")) return unsafe();
          return { email_id: entry.email_id, ...(entry.is_primary !== undefined ? { is_primary: entry.is_primary } : {}) };
        }
        if (typeof entry.number !== "string" || !entry.number.trim() || typeof entry.type !== "string" || !entry.type.trim()) return unsafe();
        return { number: entry.number, type: entry.type };
      });
      continue;
    }
    if (!absent(v)) return unsafe();
  }
  return out;
}

async function readRaw(ctx: ToolCtx, id: string): Promise<Row> {
  const result = await found(client(ctx).request<{ contacts?: unknown }>("contacts", "GET", `/accounts/self/contacts/${encodeURIComponent(id)}`, { query: { include: details } }));
  if (!result.contacts || typeof result.contacts !== "object" || Array.isArray(result.contacts)) throw new ToolError("Zoho did not return a contact.");
  const row = result.contacts as Row;
  if (row.contact_id !== id || row.is_writable !== true) throw new ToolError("Zoho did not confirm this exact contact is writable; no change was made.");
  return row;
}

export async function updateContact(ctx: ToolCtx, a: UpdateContactArgs): Promise<ContactResult> {
  const id = idOf(a.contact_id);
  if (a.name !== undefined || a.job_title !== undefined || a.addresses !== undefined || a.birthday !== undefined || a.groups !== undefined) return unsafe();
  for (const v of [a.given_name, a.family_name, a.company, a.notes]) if (v !== undefined && !v.trim()) return unsafe();
  if (a.emails !== undefined && a.emails.length !== 1 || a.phones !== undefined && a.phones.length !== 1) return unsafe();
  const before = await readRaw(ctx, id), projected = project(before);
  if (a.given_name !== undefined) projected.first_name = a.given_name;
  if (a.family_name !== undefined) projected.last_name = a.family_name;
  if (a.company !== undefined) projected.company = a.company;
  if (a.notes !== undefined) projected.notes = a.notes;
  if (a.emails !== undefined) projected.emails = a.emails.map((email_id, i) => ({ email_id, ...(i === 0 ? { is_primary: true } : {}) }));
  if (a.phones !== undefined) projected.phones = a.phones;
  const path = `/accounts/self/contacts/${encodeURIComponent(id)}`;
  const result = await client(ctx).request<{ status_code?: unknown; contacts?: { contact_id?: unknown } }>("contacts", "PUT", path, { body: { contacts: projected }, once: true });
  if (result.status_code !== 200 || result.contacts?.contact_id !== id) throw new ToolError(`Zoho did not confirm the change to contact ${id}. Check it before trying again.`);
  let after: Row;
  try { after = await readRaw(ctx, id); }
  catch { throw new ToolError(`Zoho accepted the change to contact ${id}, but it could not be verified. Check it before trying again.`); }
  try {
    const actual = project(after);
    if (JSON.stringify(Object.fromEntries(Object.entries(projected).sort())) !== JSON.stringify(Object.fromEntries(Object.entries(actual).sort()))) throw new Error();
  } catch { throw new ToolError(`Zoho accepted the change to contact ${id}, but the read-back differed. Check it before trying again.`); }
  return { account: ctx.alias, contact: toContact(ctx, after) };
}

export async function deleteContact(ctx: ToolCtx, a: DeleteContactArgs) {
  const id = idOf(a.contact_id);
  const response = await found(client(ctx).request<{ status_code?: unknown }>("contacts", "DELETE", `/accounts/self/contacts/${encodeURIComponent(id)}`, { once: true }));
  if (response.status_code !== 204) throw new ToolError("Zoho did not confirm that the contact was deleted. Check before trying again.");
  return { account: ctx.alias, contact_id: id, deleted: true as const };
}
