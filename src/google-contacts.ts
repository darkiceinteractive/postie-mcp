// Google handlers for the contact tools (rows in contacts-tools.ts), written against the People API.
// Every function maps People API resources to the one Contact shape and sends requests through GoogleApiClient (google-api.ts).
// Whether a tool may run at all is decided in hub.ts; this file only does the work.

import { GoogleApiError, type GoogleApiClient } from "./google-api";
import { boundContactSearch } from "./contacts-tools";
import type {
  Contact,
  ContactDeleteResult,
  ContactGroup,
  ContactGroupsResult,
  ContactPhone,
  ContactResult,
  ContactSearchResult,
  CreateContactArgs,
  DeleteContactArgs,
  GetContactArgs,
  ListContactGroupsArgs,
  SaveSuggestedContactArgs,
  SearchContactsArgs,
  UpdateContactArgs,
} from "./contacts-tools";
import { ToolError, untrusted } from "./tool-common";
import type { ToolCtx } from "./tools";

/** The People API host. A constant, never built from request input. */
export const GOOGLE_PEOPLE_HOST = "https://people.googleapis.com";

const PERSON_FIELDS = "names,emailAddresses,phoneNumbers,organizations,addresses,birthdays,biographies,memberships,metadata";
// otherContacts:search accepts only these.
const OTHER_FIELDS = "names,emailAddresses,phoneNumbers,metadata";
const MY_CONTACTS = "contactGroups/myContacts";
// One page of groups holds up to 1000; five pages is far past what an address book has.
const GROUP_PAGE_SIZE = 200;
const GROUP_MAX_PAGES = 5;

interface Meta {
  primary?: boolean;
  // Per field: where the value comes from. Only CONTACT values belong to the contact; PROFILE and DOMAIN_PROFILE are merged in for reading.
  source?: { type?: string; id?: string };
  sources?: { type?: string; id?: string; etag?: string; updateTime?: string }[];
}
interface GPerson {
  resourceName?: string;
  etag?: string;
  metadata?: Meta;
  names?: { metadata?: Meta; displayName?: string; givenName?: string; familyName?: string }[];
  emailAddresses?: { metadata?: Meta; value?: string }[];
  phoneNumbers?: { metadata?: Meta; value?: string; type?: string }[];
  organizations?: { metadata?: Meta; name?: string; title?: string }[];
  addresses?: { metadata?: Meta; formattedValue?: string; streetAddress?: string; city?: string; region?: string; postalCode?: string; country?: string }[];
  birthdays?: { metadata?: Meta; date?: { year?: number; month?: number; day?: number } }[];
  biographies?: { metadata?: Meta; value?: string }[];
  memberships?: { contactGroupMembership?: { contactGroupResourceName?: string } }[];
}

// The Hub puts the client on the context as `google`. It is read through this type so this file does not depend on ToolCtx declaring it.
const clientOf = (ctx: ToolCtx): GoogleApiClient => {
  const google = (ctx as ToolCtx & { google?: GoogleApiClient }).google;
  if (!google) throw new ToolError("Google contacts are not available for this account");
  return google;
};

const isStale = (e: GoogleApiError) => e.status === 400 && /failed.?precondition|etag/i.test(`${e.reason ?? ""} ${e.message}`);

function explain(e: GoogleApiError): string {
  if (e.status === 403 && /accessNotConfigured|SERVICE_DISABLED/i.test(`${e.reason ?? ""} ${e.message}`)) return "Google refused the request: the People API is not enabled in the Google project this server uses";
  if (e.status === 403) return "Google refused the request: this account has not granted the contacts permission. Add the account again with Contacts ticked";
  if (e.status === 404) return "Google could not find that contact";
  if (e.status === 429) return "Google is rate limiting contact requests. Try again shortly";
  return `Google contacts error ${e.status}: ${e.message}`;
}

async function call<T = any>(g: GoogleApiClient, method: string, path: string, opts: { query?: Record<string, string | number | undefined>; body?: unknown } = {}): Promise<T> {
  try {
    return await g.request<T>(method, path, { ...opts, host: GOOGLE_PEOPLE_HOST });
  } catch (e) {
    if (e instanceof GoogleApiError) throw new ToolError(explain(e));
    throw e;
  }
}

/** The path segment after `people/` or `otherContacts/`, percent-encoded. Anything else is refused, so an id cannot reach another endpoint. */
function segment(id: string, kind: "people" | "otherContacts"): string {
  const m = new RegExp(`^${kind}/([A-Za-z0-9_=+-]{1,256})$`).exec(id);
  if (!m) throw new ToolError(kind === "people" ? `Not a saved Google contact id: ${id}. Saved contact ids look like people/c123` : `Not a suggested Google contact id: ${id}. Suggested contact ids look like otherContacts/c123`);
  return encodeURIComponent(m[1]);
}

const primary = <T extends { metadata?: Meta }>(list: T[] | undefined): T | undefined => list?.find((x) => x.metadata?.primary) ?? list?.[0];
const clean = (s: string | undefined) => (s && s.trim() ? s : null);

const isOwn = (x: { metadata?: Meta }) => x.metadata?.source?.type === "CONTACT";

/**
 * The entry of a merged list (names, organisations) that is shown and edited: the contact's own primary, else its first own entry,
 * else the primary across all sources (a linked profile) when the contact has none of its own. Read and update both use it.
 */
function shown<T extends { metadata?: Meta }>(list: T[] | undefined): T | undefined {
  const own = (list ?? []).filter(isOwn);
  return own.find((x) => x.metadata?.primary) ?? own[0] ?? primary(list);
}

/**
 * For an update: the entry shown, then the contact's other own entries, metadata dropped. Other profile entries are left out, so they
 * are never written back as contact data. When the contact has no entry of its own, the shown profile entry seeds the new one, so the
 * parts the caller does not name keep the values the caller saw. A clear never seeds from a profile.
 */
function toEdit<T extends { metadata?: Meta }>(list: T[] | undefined): [Omit<T, "metadata"> | undefined, Omit<T, "metadata">[]] {
  const edit = shown(list);
  const strip = ({ metadata: _m, ...x }: T) => x;
  return [edit && strip(edit), (list ?? []).filter((x) => isOwn(x) && x !== edit).map(strip)];
}

/** The contact's own entry that is unchanged, without its metadata, so its label and other parts are sent back with it. */
function unchanged<T extends { metadata?: Meta }>(list: T[] | undefined, same: (x: T) => boolean) {
  const hit = list?.find((x) => isOwn(x) && same(x));
  if (!hit) return undefined;
  const { metadata: _m, ...rest } = hit;
  return rest;
}

function addressText(a: NonNullable<GPerson["addresses"]>[number]): string | null {
  if (clean(a.formattedValue)) return a.formattedValue!.replace(/\s*\n\s*/g, ", ");
  const parts = [a.streetAddress, a.city, a.region, a.postalCode, a.country].filter((p): p is string => !!clean(p));
  return parts.length ? parts.join(", ") : null;
}

function toContact(ctx: ToolCtx, p: GPerson): Contact {
  const id = p.resourceName ?? "";
  const saved = id.startsWith("people/");
  const name = shown(p.names);
  const org = shown(p.organizations);
  const date = primary(p.birthdays)?.date;
  const note = clean(primary(p.biographies)?.value);
  const phones: ContactPhone[] = (p.phoneNumbers ?? []).filter((x) => clean(x.value)).map((x) => ({ number: x.value!, type: (x.type || "other").toLowerCase() }));
  return {
    id,
    account: ctx.alias,
    source: saved ? "saved" : "suggested",
    name: clean(name?.displayName),
    given_name: clean(name?.givenName),
    family_name: clean(name?.familyName),
    emails: (p.emailAddresses ?? []).map((x) => x.value).filter((v): v is string => !!clean(v)),
    phones,
    company: clean(org?.name),
    job_title: clean(org?.title),
    addresses: (p.addresses ?? []).map(addressText).filter((v): v is string => !!v),
    // A birthday without a year has no YYYY-MM-DD form, so it is left out.
    birthday: date?.year && date.month && date.day ? `${String(date.year).padStart(4, "0")}-${String(date.month).padStart(2, "0")}-${String(date.day).padStart(2, "0")}` : null,
    notes: note ? untrusted(ctx.alias, id, note) : null,
    groups: (p.memberships ?? []).map((m) => m.contactGroupMembership?.contactGroupResourceName).filter((v): v is string => !!v),
    updated: p.metadata?.sources?.find((s) => s.updateTime)?.updateTime ?? null,
    writable: saved,
  };
}

/** Google asks for an empty-query request before the first search so its cache is warm. Without it a search can come back empty. */
async function searchPeople(g: GoogleApiClient, path: string, query: string, pageSize: number, readMask: string): Promise<GPerson[]> {
  await call(g, "GET", path, { query: { query: "", readMask: "names" } });
  const res = await call<{ results?: { person?: GPerson }[] }>(g, "GET", path, { query: { query, readMask, pageSize } });
  return (res.results ?? []).map((r) => r.person).filter((p): p is GPerson => !!p?.resourceName);
}

export async function searchContacts(ctx: ToolCtx, a: SearchContactsArgs): Promise<ContactSearchResult & { note?: string; truncated?: true }> {
  const g = clientOf(ctx);
  const seen = new Set<string>();
  const contacts: Contact[] = [];
  const add = (people: GPerson[]) => {
    for (const p of people) {
      if (seen.has(p.resourceName!) || contacts.length >= a.max_results) continue;
      seen.add(p.resourceName!);
      contacts.push(toContact(ctx, p));
    }
  };
  add(await searchPeople(g, "/v1/people:searchContacts", a.query, a.max_results, PERSON_FIELDS));
  let note: string | undefined;
  if (a.include_suggested && contacts.length < a.max_results) {
    try {
      add(await searchPeople(g, "/v1/otherContacts:search", a.query, a.max_results - contacts.length, OTHER_FIELDS));
    } catch (e) {
      // The account may not have granted the other-contacts permission. The saved results still stand.
      if (!(e instanceof ToolError) || !/not granted|not enabled/i.test(e.message)) throw e;
      note = `Suggested contacts were skipped: ${e.message}`;
    }
  }
  return { account: ctx.alias, ...boundContactSearch(contacts), ...(note ? { note } : {}) };
}

export async function getContact(ctx: ToolCtx, a: GetContactArgs): Promise<ContactResult> {
  if (a.contact_id.startsWith("otherContacts/")) throw new ToolError("Google cannot read a suggested contact by id. Use the entry search_contacts returned, or save it with save_suggested_contact first");
  const p = await call<GPerson>(clientOf(ctx), "GET", `/v1/people/${segment(a.contact_id, "people")}`, { query: { personFields: PERSON_FIELDS } });
  return { account: ctx.alias, contact: toContact(ctx, p) };
}

export async function listContactGroups(ctx: ToolCtx, _a: ListContactGroupsArgs): Promise<ContactGroupsResult> {
  const g = clientOf(ctx);
  const groups: ContactGroup[] = [];
  let pageToken: string | undefined;
  for (let page = 0; page < GROUP_MAX_PAGES; page++) {
    const res = await call<{ contactGroups?: { resourceName?: string; name?: string; formattedName?: string }[]; nextPageToken?: string }>(g, "GET", "/v1/contactGroups", {
      query: { pageSize: GROUP_PAGE_SIZE, pageToken },
    });
    for (const x of res.contactGroups ?? []) if (x.resourceName) groups.push({ id: x.resourceName, name: x.formattedName || x.name || x.resourceName });
    pageToken = res.nextPageToken;
    if (!pageToken) break;
  }
  return { account: ctx.alias, groups };
}

type Fields = Partial<Pick<CreateContactArgs, "name" | "given_name" | "family_name" | "emails" | "phones" | "company" | "job_title" | "addresses" | "birthday" | "notes" | "groups">>;

function membershipsOf(groups: string[]) {
  for (const id of groups) if (!/^contactGroups\/[A-Za-z0-9_=+-]{1,256}$/.test(id)) throw new ToolError(`Not a Google contact group id: ${id}. Use an id from list_contact_groups`);
  // Google refuses a contact with no membership, and myContacts is what keeps it in the address book.
  return [...new Set([MY_CONTACTS, ...groups])].map((g) => ({ contactGroupMembership: { contactGroupResourceName: g } }));
}

/**
 * Builds the Person fields for the given arguments and the People API field mask that names them.
 * `current` is the contact as read (undefined on create); fields not given are not in the body or the mask.
 */
function personBody(f: Fields, current?: GPerson): { body: GPerson & Record<string, unknown>; mask: string[]; notes: string[] } {
  const body: Record<string, unknown> = {};
  const mask: string[] = [];
  const notes: string[] = [];
  const set = (field: string, value: unknown) => {
    body[field] = value;
    mask.push(field);
  };
  const hasValue = (fields: Record<string, unknown>) => Object.values(fields).some((value) => value !== undefined && value !== null && value !== "");
  const profileFallback = (clearing: boolean, remaining: number, entries: { metadata?: Meta }[] | undefined, fields: string) => {
    if (clearing && !remaining && entries?.some((entry) => !isOwn(entry))) {
      const hadOwn = entries.some(isOwn);
      notes.push(`${hadOwn ? "Cleared your saved value." : "There was no saved value to clear."} ${fields} may still show values from the linked Google profile.`);
    }
  };

  if (f.name !== undefined || f.given_name !== undefined || f.family_name !== undefined) {
    // A contact holds one name of its own.
    const clearing = f.name === "" || f.given_name === "" || f.family_name === "";
    const hasOwn = current?.names?.some(isOwn) ?? false;
    const [selected] = toEdit(current?.names);
    const now = clearing && !hasOwn ? undefined : selected;
    if (f.given_name === undefined && f.family_name === undefined) {
      const { displayName: _d, displayNameLastFirst: _l, unstructuredName: _u, givenName: _g, familyName: _f, ...kept } = (now ?? {}) as Record<string, unknown>;
      const retain = f.name === "" && hasValue(kept);
      profileFallback(f.name === "", f.name || retain ? 1 : 0, current?.names, "Name, given name and family name");
      if (f.name || hasOwn || !current) set("names", f.name ? [{ unstructuredName: f.name }] : retain ? [kept] : []);
    } else {
      if (f.name !== undefined) throw new ToolError("Give either name, or given_name and family_name, not both");
      const givenName = f.given_name ?? now?.givenName ?? "";
      const familyName = f.family_name ?? now?.familyName ?? "";
      // Middle name, prefix, suffix and phonetic parts are kept; the derived and free-form names are dropped so Google rebuilds them.
      const { displayName: _d, displayNameLastFirst: _l, unstructuredName: _u, givenName: _g, familyName: _f, ...kept } = (now ?? {}) as Record<string, unknown>;
      const retain = !!(givenName || familyName) || hasValue(kept);
      profileFallback(clearing, retain ? 1 : 0, current?.names, "Name, given name and family name");
      if (retain || hasOwn || !current) set("names", retain ? [{ ...kept, givenName, familyName }] : []);
    }
  }
  if (f.emails !== undefined) set("emailAddresses", f.emails.map((value) => ({ ...unchanged(current?.emailAddresses, (x) => x.value?.toLowerCase() === value.toLowerCase()), value })));
  if (f.phones !== undefined) set("phoneNumbers", f.phones.map((p) => ({ value: p.number, type: p.type })));
  if (f.company !== undefined || f.job_title !== undefined) {
    let [now, others] = toEdit(current?.organizations);
    const hasOwn = current?.organizations?.some(isOwn) ?? false;
    const clearing = f.company === "" || f.job_title === "";
    if (!hasOwn && clearing) now = undefined;
    else if (!hasOwn && now) now = { name: now.name, title: now.title };
    const name = f.company ?? now?.name ?? "";
    const title = f.job_title ?? now?.title ?? "";
    const { name: _n, title: _t, ...kept } = (now ?? {}) as Record<string, unknown>;
    const retain = !!(name || title) || hasValue(kept);
    profileFallback(clearing, (retain ? 1 : 0) + others.length, current?.organizations, "Company and job title");
    // Only name and title of the organisation shown change; its other fields and the contact's other organisations stay.
    if (retain || others.length || hasOwn || !current) set("organizations", [...(retain ? [{ ...now, name, title }] : []), ...others]);
  }
  if (f.addresses !== undefined) set("addresses", f.addresses.map((text) => unchanged(current?.addresses, (x) => addressText(x) === text) ?? { formattedValue: text }));
  if (f.birthday !== undefined) {
    const [year, month, day] = f.birthday.split("-").map(Number);
    set("birthdays", [{ date: { year, month, day } }]);
  }
  if (f.notes !== undefined) set("biographies", f.notes ? [{ value: f.notes, contentType: "TEXT_PLAIN" }] : []);
  if (f.groups !== undefined) set("memberships", membershipsOf(f.groups));
  return { body, mask, notes };
}

export async function createContact(ctx: ToolCtx, a: CreateContactArgs): Promise<ContactResult> {
  const { body } = personBody(a);
  if (!("memberships" in body)) body.memberships = membershipsOf([]);
  const p = await call<GPerson>(clientOf(ctx), "POST", "/v1/people:createContact", { query: { personFields: PERSON_FIELDS }, body });
  return { account: ctx.alias, contact: toContact(ctx, p) };
}

export async function updateContact(ctx: ToolCtx, a: UpdateContactArgs): Promise<ContactResult> {
  if (a.contact_id.startsWith("otherContacts/")) throw new ToolError("A suggested contact cannot be changed. Save it with save_suggested_contact first, then change the saved copy");
  const g = clientOf(ctx);
  const seg = segment(a.contact_id, "people");
  // The change is sent with the etag from the read. If the contact changed in between, Google refuses it: read again and retry once.
  for (let attempt = 0; ; attempt++) {
    const current = await call<GPerson>(g, "GET", `/v1/people/${seg}`, { query: { personFields: PERSON_FIELDS } });
    const source = current.metadata?.sources?.find((s) => s.type === "CONTACT") ?? current.metadata?.sources?.[0];
    if (!source?.etag) throw new ToolError("Google did not return a version for that contact, so it cannot be changed safely");
    const { body, mask, notes } = personBody(a, current);
    if (!mask.length) return { account: ctx.alias, contact: toContact(ctx, current), ...(notes.length ? { note: notes.join(" ") } : {}) };
    body.metadata = { sources: [{ type: source.type, id: source.id, etag: source.etag }] };
    try {
      const p = await g.request<GPerson>("PATCH", `/v1/people/${seg}:updateContact`, {
        host: GOOGLE_PEOPLE_HOST,
        query: { updatePersonFields: mask.join(","), personFields: PERSON_FIELDS },
        body,
      });
      return { account: ctx.alias, contact: toContact(ctx, p), ...(notes.length ? { note: notes.join(" ") } : {}) };
    } catch (e) {
      if (!(e instanceof GoogleApiError)) throw e;
      if (isStale(e)) {
        if (attempt === 0) continue;
        throw new ToolError("The contact changed since you read it, so nothing was changed. Read it again and retry");
      }
      throw new ToolError(explain(e));
    }
  }
}

export async function saveSuggestedContact(ctx: ToolCtx, a: SaveSuggestedContactArgs): Promise<ContactResult> {
  const seg = segment(a.contact_id, "otherContacts");
  const p = await call<GPerson>(clientOf(ctx), "POST", `/v1/otherContacts/${seg}:copyOtherContactToMyContactsGroup`, {
    body: { copyMask: "names,emailAddresses,phoneNumbers" },
  });
  return { account: ctx.alias, contact: toContact(ctx, p) };
}

export async function deleteContact(ctx: ToolCtx, a: DeleteContactArgs): Promise<ContactDeleteResult> {
  if (a.contact_id.startsWith("otherContacts/")) throw new ToolError("A suggested contact cannot be deleted; it is not in the address book");
  await call(clientOf(ctx), "DELETE", `/v1/people/${segment(a.contact_id, "people")}:deleteContact`);
  return { account: ctx.alias, contact_id: a.contact_id, deleted: true };
}
