import { CONTACT_SCOPES, CONTACT_TOOLS } from "../contacts-tools";
import type { Area } from "../areas";
import { availableInRegion } from "../zoho-client";

export const contacts: Area = {
  id: "contacts",
  eligible: availableInRegion("contacts"),
  label: "Contacts",
  description: "Search, read, add and change contacts, including people mailed but not saved. Needed for the Contacts switches.",
  scopes: { google: [CONTACT_SCOPES.google.write, CONTACT_SCOPES.google.other], microsoft: [CONTACT_SCOPES.microsoft.write, CONTACT_SCOPES.microsoft.people], zoho: [CONTACT_SCOPES.zoho.read] },
  services: {
    contacts_zoho_changes: { label: "Zoho contact changes", description: "Add and delete Zoho contacts.", scopes: { google: [], microsoft: [], zoho: [CONTACT_SCOPES.zoho.create, CONTACT_SCOPES.zoho.delete] } },
    contacts_zoho_update: { label: "Edit Zoho contacts", description: "Change simple contacts. A simultaneous edit in another app may be lost.", scopes: { google: [], microsoft: [], zoho: [CONTACT_SCOPES.zoho.update] } },
  },
  groups: [
    { id: "contacts", label: "Contacts", description: "Search and read contacts", defaultOn: true },
    { id: "contacts_edit", label: "Contact changes", description: "Create and change contacts", defaultOn: true },
    { id: "contacts_delete", label: "Delete contacts", description: "Delete contacts", defaultOn: false },
  ],
  tools: CONTACT_TOOLS,
};
