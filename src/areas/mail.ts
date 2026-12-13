import { BASE_SCOPES, MAIL_TOOLS, SCOPES } from "../mail-tools";
import { MS_BASE_SCOPES, MS_SCOPES } from "../microsoft";
import { ZOHO_BASE_SCOPES } from "../zoho";
import type { Area } from "../areas";

export const mail: Area = {
  id: "mail",
  label: "Mail",
  description: "Read, organise and draft mail",
  included: true,
  scopes: { google: BASE_SCOPES, microsoft: MS_BASE_SCOPES, zoho: ZOHO_BASE_SCOPES },
  groups: [
    { id: "read", label: "Read", description: "Search, open threads, attachments, labels", defaultOn: true },
    { id: "organise", label: "Organise", description: "Archive, mark read, star, label, trash", defaultOn: true },
    { id: "draft", label: "Draft", description: "Write, reply and forward as drafts", defaultOn: true },
    { id: "send", label: "Send", description: "Send a draft you have reviewed", defaultOn: false },
    { id: "settings", label: "Settings", description: "Filters or inbox rules, send-as addresses", defaultOn: false },
    { id: "accounts", label: "Accounts", description: "Hand out the link to this page", defaultOn: true, hidden: true },
  ],
  tools: MAIL_TOOLS,
  services: {
    settings: {
      label: "Mail settings",
      description: "Filters, inbox rules and send-as addresses. Needed for the Settings switch.",
      scopes: { google: [SCOPES.settings], microsoft: [MS_SCOPES.settingsWrite], zoho: [] },
    },
  },
};
