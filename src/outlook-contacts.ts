// Microsoft Graph versions of the contact tools. Each is wired to its row in contacts-tools.ts as `outlook`.
// Saved contacts are /me/contacts; groups are Outlook contact folders; suggested contacts are /me/people (People.Read).
// Whether a tool may run is decided in hub.ts. Notes go through untrusted(); names, addresses and numbers do not.
// Graph has no contact move and no etag on PATCH, so a change here is one PATCH and never retried.
import type { GraphClient } from "./graph";
import { GraphError } from "./graph";
import { boundContactSearch } from "./contacts-tools";
import { ToolError, untrusted } from "./tool-common";
import type {
  Contact,
  ContactDeleteResult,
  ContactGroupsResult,
  ContactPhone,
  ContactResult,
  ContactSearchResult,
  CreateContactArgs,
  DeleteContactArgs,
  GetContactArgs,
  ListContactGroupsArgs,
  SearchContactsArgs,
  SaveSuggestedContactArgs,
  UpdateContactArgs,
} from "./contacts-tools";
import type { ToolCtx } from "./tools";

type GAddress = { street?: string | null; city?: string | null; state?: string | null; countryOrRegion?: string | null; postalCode?: string | null };
type GContact = {
  id: string;
  displayName?: string | null;
  givenName?: string | null;
  surname?: string | null;
  emailAddresses?: { name?: string; address?: string }[];
  mobilePhone?: string | null;
  homePhones?: string[];
  businessPhones?: string[];
  companyName?: string | null;
  jobTitle?: string | null;
  homeAddress?: GAddress | null;
  businessAddress?: GAddress | null;
  otherAddress?: GAddress | null;
  birthday?: string | null;
  personalNotes?: string | null;
  parentFolderId?: string;
  lastModifiedDateTime?: string;
};
type GPerson = {
  id: string;
  displayName?: string | null;
  givenName?: string | null;
  surname?: string | null;
  scoredEmailAddresses?: { address?: string }[];
  phones?: { type?: string; number?: string }[];
  companyName?: string | null;
  jobTitle?: string | null;
  personType?: { class?: string; subclass?: string };
};
type List<T> = { value?: T[]; "@odata.nextLink"?: string };

const enc = encodeURIComponent;
const FIELDS =
  "id,displayName,givenName,surname,emailAddresses,mobilePhone,homePhones,businessPhones,companyName,jobTitle,homeAddress,businessAddress,otherAddress,birthday,personalNotes,parentFolderId,lastModifiedDateTime";
const PEOPLE_FIELDS = "id,displayName,givenName,surname,scoredEmailAddresses,phones,companyName,jobTitle,personType";
// Name search lists contacts and filters them here, so it reads at most PAGES pages of PAGE contacts.
// Two pages keeps one account to about 4 provider calls (refresh, 2 lists, people), which the Hub's fan-out budget has to allow for.
const PAGE = 250;
const PAGES = 2;

// The handlers here run only for Microsoft accounts, where hub.ts sets ctx.graph.
const graph = (ctx: ToolCtx): GraphClient => {
  if (!ctx.graph) throw new ToolError("This tool needs a Microsoft account");
  return ctx.graph;
};

async function found<T>(p: Promise<T>): Promise<T> {
  try {
    return await p;
  } catch (e) {
    if (e instanceof GraphError && e.status === 404) throw new ToolError("No such contact in this account. Suggested contacts cannot be read or changed here.");
    throw e;
  }
}

// ---- mapping

const clean = (s: string | null | undefined) => (s && s.trim() ? s.trim() : null);

function formatAddress(a: GAddress | null | undefined): string | null {
  if (!a) return null;
  const s = [a.street, a.city, a.state, a.postalCode, a.countryOrRegion].map(clean).filter(Boolean).join(", ");
  return s || null;
}

// Outlook stores a birthday without a year as year 1604 (or 0001); that is not a date a caller can use.
function birthdayOf(v: string | null | undefined): string | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v ?? "");
  return m && m[1] !== "1604" && m[1] !== "0001" ? `${m[1]}-${m[2]}-${m[3]}` : null;
}

function toContact(alias: string, g: GContact): Contact {
  const phones: ContactPhone[] = [
    ...(clean(g.mobilePhone) ? [{ number: g.mobilePhone!.trim(), type: "mobile" }] : []),
    ...(g.homePhones ?? []).filter((n) => clean(n)).map((number) => ({ number, type: "home" })),
    ...(g.businessPhones ?? []).filter((n) => clean(n)).map((number) => ({ number, type: "work" })),
  ];
  const notes = clean(g.personalNotes);
  return {
    id: g.id,
    account: alias,
    source: "saved",
    name: clean(g.displayName),
    given_name: clean(g.givenName),
    family_name: clean(g.surname),
    emails: (g.emailAddresses ?? []).map((e) => e.address?.trim() ?? "").filter(Boolean),
    phones,
    company: clean(g.companyName),
    job_title: clean(g.jobTitle),
    addresses: [g.homeAddress, g.businessAddress, g.otherAddress].map(formatAddress).filter((s): s is string => !!s),
    birthday: birthdayOf(g.birthday),
    notes: notes ? untrusted(alias, g.id, notes) : null,
    groups: g.parentFolderId ? [g.parentFolderId] : [],
    updated: g.lastModifiedDateTime ?? null,
    writable: true,
  };
}

function personToContact(alias: string, p: GPerson): Contact {
  return {
    id: p.id,
    account: alias,
    source: "suggested",
    name: clean(p.displayName),
    given_name: clean(p.givenName),
    family_name: clean(p.surname),
    emails: (p.scoredEmailAddresses ?? []).map((e) => e.address?.trim() ?? "").filter(Boolean),
    phones: (p.phones ?? []).filter((x) => clean(x.number)).map((x) => ({ number: x.number!.trim(), type: ({ business: "work", home: "home", mobile: "mobile" } as Record<string, string>)[(x.type ?? "").trim().toLowerCase()] ?? "other" })),
    company: clean(p.companyName),
    job_title: clean(p.jobTitle),
    addresses: [],
    birthday: null,
    notes: null,
    groups: [],
    updated: null,
    writable: false,
  };
}

// ---- writing

type Fields = Pick<CreateContactArgs, "name" | "given_name" | "family_name" | "emails" | "phones" | "company" | "job_title" | "addresses" | "birthday" | "notes">;

// Graph holds one mobile number, up to two home and two business numbers, and has no "other". A number typed
// "other" takes the first free slot (mobile, then home, then work), so it comes back typed by the slot it landed in.
function phoneSlots(phones: ContactPhone[]): { mobilePhone: string | null; homePhones: string[]; businessPhones: string[] } {
  const slots = { mobile: [] as string[], home: [] as string[], work: [] as string[] };
  const cap = { mobile: 1, home: 2, work: 2 };
  const place = (n: string, order: (keyof typeof slots)[]) => {
    const k = order.find((x) => slots[x].length < cap[x]);
    if (!k) throw new ToolError("Outlook contacts hold at most 1 mobile, 2 home and 2 work phone numbers");
    slots[k].push(n);
  };
  for (const p of phones.filter((x) => x.type !== "other")) place(p.number, [p.type as "mobile" | "home" | "work"]);
  for (const p of phones.filter((x) => x.type === "other")) place(p.number, ["mobile", "home", "work"]);
  return { mobilePhone: slots.mobile[0] ?? null, homePhones: slots.home, businessPhones: slots.work };
}

// Free-text addresses go whole into the street line of home, business and other, in that order.
// Graph merges a structured property on PATCH, so every part is sent, null where unused, or an old city would survive.
function addressSlots(addresses: string[]) {
  if (addresses.length > 3) throw new ToolError("Outlook contacts hold at most 3 postal addresses (home, business, other)");
  const slot = (street?: string): GAddress => ({ street: street ?? null, city: null, state: null, postalCode: null, countryOrRegion: null });
  return { homeAddress: slot(addresses[0]), businessAddress: slot(addresses[1]), otherAddress: slot(addresses[2]) };
}

/** Only the fields given. A structured field (phones, addresses, emails) is sent whole, so it replaces what was there. */
function graphBody(a: Fields): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if (a.name !== undefined) out.displayName = a.name;
  if (a.given_name !== undefined) out.givenName = a.given_name;
  if (a.family_name !== undefined) out.surname = a.family_name;
  if (a.company !== undefined) out.companyName = a.company;
  if (a.job_title !== undefined) out.jobTitle = a.job_title;
  if (a.notes !== undefined) out.personalNotes = a.notes;
  if (a.birthday !== undefined) out.birthday = `${a.birthday}T00:00:00Z`;
  if (a.emails !== undefined) out.emailAddresses = a.emails.map((address) => ({ address }));
  if (a.phones !== undefined) Object.assign(out, phoneSlots(a.phones));
  if (a.addresses !== undefined) Object.assign(out, addressSlots(a.addresses));
  return out;
}

// ---- search

const norm = (s: string) => s.toLowerCase();
const digits = (s: string) => s.replace(/\D/g, "");
const looksLikePhone = (q: string) => /^[\d+\-() .]+$/.test(q) && digits(q).length >= 3;

function matches(c: Contact, q: string): boolean {
  if (looksLikePhone(q)) return c.phones.some((p) => digits(p.number).includes(digits(q)));
  const hay = norm([c.name, c.given_name, c.family_name, c.company, ...c.emails].filter(Boolean).join(" "));
  return norm(q)
    .split(/\s+/)
    .every((t) => hay.includes(t));
}

const isAddress = (q: string) => /^[^\s@'"]+@[^\s@'"]+$/.test(q);

async function savedMatches(g: GraphClient, alias: string, a: SearchContactsArgs): Promise<{ contacts: Contact[]; more: boolean }> {
  if (isAddress(a.query)) {
    const res = await g.request<List<GContact>>("GET", "contacts", {
      query: { $select: FIELDS, $top: a.max_results, $filter: `emailAddresses/any(a:a/address eq '${a.query.replace(/'/g, "''")}')` },
      retryOnThrottle: !a.budgeted,
    });
    return { contacts: (res.value ?? []).map((c) => toContact(alias, c)), more: !!res["@odata.nextLink"] };
  }
  const out: Contact[] = [];
  let skip = 0;
  let more = false;
  for (let page = 0; page < PAGES; page++) {
    const res = await g.request<List<GContact>>("GET", "contacts", { query: { $select: FIELDS, $top: PAGE, ...(skip ? { $skip: skip } : {}) }, retryOnThrottle: !a.budgeted });
    const got = res.value ?? [];
    skip += got.length;
    for (const c of got) {
      const mapped = toContact(alias, c);
      if (matches(mapped, a.query)) out.push(mapped);
    }
    more = !!res["@odata.nextLink"];
    // Enough matches, or the whole address book read.
    if (out.length >= a.max_results || !more) break;
  }
  return { contacts: out.slice(0, a.max_results), more: more || out.length > a.max_results };
}

// Ranked people from mail. A personal contact is already in the saved search and a directory entry is out of scope
// for the first build, so only implicit contacts are kept. Without People.Read Graph answers 403 and this part is skipped.
async function suggested(g: GraphClient, alias: string, a: SearchContactsArgs): Promise<{ contacts: Contact[]; note?: string }> {
  let res: List<GPerson>;
  try {
    res = await g.request<List<GPerson>>("GET", "people", {
      query: { $search: `"${a.query.replace(/"/g, " ")}"`, $top: Math.min(30, a.max_results * 3), $select: PEOPLE_FIELDS },
      retryOnThrottle: !a.budgeted,
    });
  } catch (e) {
    if (e instanceof GraphError && e.status === 403) return { contacts: [], note: "Suggested contacts were skipped: Microsoft refused the people search for this account" };
    throw e;
  }
  return { contacts: (res.value ?? []).filter((p) => p.personType?.subclass === "ImplicitContact").map((p) => personToContact(alias, p)) };
}

export async function searchContacts(ctx: ToolCtx, a: SearchContactsArgs): Promise<ContactSearchResult & { more?: true; note?: string; truncated?: true }> {
  const g = graph(ctx);
  const [saved, extra] = await Promise.all([savedMatches(g, ctx.alias, a), a.include_suggested ? suggested(g, ctx.alias, a) : Promise.resolve({ contacts: [] as Contact[], note: undefined })]);
  const known = new Set(saved.contacts.flatMap((c) => c.emails.map(norm)));
  const fresh = extra.contacts.filter((c) => !c.emails.some((e) => known.has(norm(e))));
  const contacts = [...saved.contacts, ...fresh.slice(0, Math.max(0, a.max_results - saved.contacts.length))];
  return { account: ctx.alias, ...boundContactSearch(contacts), ...(saved.more ? { more: true as const } : {}), ...(extra.note ? { note: extra.note } : {}) };
}

// ---- the other tools

export async function getContact(ctx: ToolCtx, a: GetContactArgs): Promise<ContactResult> {
  const g = graph(ctx);
  const c = await found(g.request<GContact>("GET", `contacts/${enc(a.contact_id)}`, { query: { $select: FIELDS } }));
  // A deleted contact moves to Deleted Items and its immutable id still reads it. That folder is not a contact folder.
  if (c.parentFolderId) await found(g.request("GET", `contactFolders/${enc(c.parentFolderId)}`, { query: { $select: "id" } }));
  return { account: ctx.alias, contact: toContact(ctx.alias, c) };
}

export async function listContactGroups(ctx: ToolCtx, _a: ListContactGroupsArgs): Promise<ContactGroupsResult> {
  const res = await graph(ctx).request<List<{ id: string; displayName?: string }>>("GET", "contactFolders", { query: { $select: "id,displayName", $top: 100 } });
  return { account: ctx.alias, groups: (res.value ?? []).map((f) => ({ id: f.id, name: f.displayName ?? "" })) };
}

export async function createContact(ctx: ToolCtx, a: CreateContactArgs): Promise<ContactResult> {
  if ((a.groups?.length ?? 0) > 1) throw new ToolError("An Outlook contact lives in one contact folder; give one group");
  const body = graphBody(a);
  const path = a.groups?.length ? `contactFolders/${enc(a.groups[0])}/contacts` : "contacts";
  const c = await found(graph(ctx).request<GContact>("POST", path, { body }));
  return { account: ctx.alias, contact: toContact(ctx.alias, c) };
}

export async function saveSuggestedContact(ctx: ToolCtx, a: SaveSuggestedContactArgs): Promise<ContactResult> {
  if (ctx.callBudget !== undefined && ctx.callBudget < 3) throw new ToolError("Request budget exceeded");
  const g = graph(ctx);
  let p: GPerson | undefined, skip = 0;
  const pages = Math.min(PAGES, (ctx.callBudget ?? PAGES + 2) - 2);
  for (let i = 0; i < pages; i++) {
    const result = await g.request<List<GPerson>>("GET", "people", { query: { $select: PEOPLE_FIELDS, $top: PAGE, ...(skip ? { $skip: skip } : {}) }, maxJsonBytes: 1_000_000, noRetry: true });
    if (!Array.isArray(result.value) || result.value.length > PAGE) throw new ToolError("Microsoft returned an invalid people list.");
    const matches = result.value.filter(person => person?.id === a.contact_id);
    if (matches.length > 1) throw new ToolError("Microsoft returned ambiguous suggested contacts.");
    if (matches.length === 1) { p = matches[0]; break; }
    if (!result["@odata.nextLink"]) break;
    if (!result.value.length) throw new ToolError("Microsoft returned an invalid people list.");
    skip += result.value.length;
  }
  if (!p || p.personType?.subclass !== "ImplicitContact" || (p.personType.class && p.personType.class !== "Person")) throw new ToolError("The suggested contact was not found in the bounded people list, or is not a suggested contact. Search again.");
  if (!Array.isArray(p.phones) || !Array.isArray(p.scoredEmailAddresses)) throw new ToolError("Microsoft omitted contact details needed for a safe copy.");
  if (p.scoredEmailAddresses.some(email => typeof email?.address !== "string" || !email.address.trim())) throw new ToolError("Microsoft returned an email that cannot be copied safely.");
  const phoneTypes: Record<string, "work" | "home" | "mobile"> = { business: "work", home: "home", mobile: "mobile" };
  const phones = p.phones.map(phone => {
    const type = typeof phone?.type === "string" ? phoneTypes[phone.type.trim().toLowerCase()] : undefined;
    if (typeof type !== "string" || typeof phone?.number !== "string" || !phone.number.trim()) throw new ToolError("A phone number has no safe Outlook contact slot; nothing was saved.");
    return { number: phone.number.trim(), type };
  });
  const contact = personToContact(ctx.alias, p);
  if (!(contact.name || contact.given_name || contact.family_name || contact.company || contact.emails.length)) throw new ToolError("The suggested contact has no name, company or email to save.");
  const body = graphBody({
    ...(contact.name ? { name: contact.name } : {}), ...(contact.given_name ? { given_name: contact.given_name } : {}),
    ...(contact.family_name ? { family_name: contact.family_name } : {}), ...(contact.company ? { company: contact.company } : {}),
    ...(contact.job_title ? { job_title: contact.job_title } : {}), emails: contact.emails, phones,
  });
  let saved: GContact;
  try { saved = await g.request<GContact>("POST", "contacts", { body, noRetry: true }); }
  catch (e) {
    if (e instanceof GraphError && e.status >= 400 && e.status < 500) throw e;
    throw new ToolError("Microsoft did not confirm the contact was saved. Check your contacts before retrying.");
  }
  if (!saved || typeof saved.id !== "string" || !saved.id.trim()) throw new ToolError("Microsoft did not confirm the contact was saved. Check your contacts before retrying.");
  return { account: ctx.alias, contact: toContact(ctx.alias, saved), note: "Copied available name, email, phone, company and job title fields." };
}

export async function updateContact(ctx: ToolCtx, a: UpdateContactArgs): Promise<ContactResult> {
  const g = graph(ctx);
  const id = `contacts/${enc(a.contact_id)}`;
  const body = graphBody(a);
  if (a.groups !== undefined) {
    // Graph cannot move a contact between folders. Naming the folder it is already in is accepted, so a client can send back what it read.
    const now = await found(g.request<GContact>("GET", id, { query: { $select: FIELDS } }));
    if (a.groups.length !== 1 || a.groups[0] !== now.parentFolderId) throw new ToolError("An Outlook contact cannot be moved to another contact folder; create it there instead");
    if (Object.keys(body).length === 0) return { account: ctx.alias, contact: toContact(ctx.alias, now) };
  }
  const c = await found(g.request<GContact>("PATCH", id, { body }));
  return { account: ctx.alias, contact: toContact(ctx.alias, c) };
}

export async function deleteContact(ctx: ToolCtx, a: DeleteContactArgs): Promise<ContactDeleteResult> {
  await found(graph(ctx).request("DELETE", `contacts/${enc(a.contact_id)}`));
  return { account: ctx.alias, contact_id: a.contact_id, deleted: true };
}
