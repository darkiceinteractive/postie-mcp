// The Microsoft Entra part of setup: the Graph permissions and the portal steps for a server URL.
// Used by `microsoft-steps`. The client ID and secret are entered on the accounts page, never through the CLI.
// Keep in step with MS_LINK_SCOPES in src/microsoft-link.ts and the `settings` entry of SERVICES in src/providers.ts.
export const MICROSOFT_SCOPES = ["openid", "email", "offline_access", "User.Read", "Mail.ReadWrite", "Mail.Send", "MailboxSettings.Read"];
/** The scopes of the `settings` service in SERVICES (src/providers.ts), asked for only when the person ticks Mail settings or presses Allow on the accounts page. */
export const MICROSOFT_OPTIONAL_SCOPES = ["MailboxSettings.ReadWrite"];
/** The scopes of the `calendar` service in SERVICES (src/providers.ts), asked for only when the person ticks Calendar or presses Allow. */
export const MICROSOFT_CALENDAR_SCOPES = ["Calendars.Read", "Calendars.ReadWrite"];
/** The scopes of the `files` service in SERVICES (src/providers.ts): OneDrive, asked for only when the person ticks Files or presses Allow on the accounts page. */
export const MICROSOFT_FILES_SCOPES = ["Files.ReadWrite"];
/** The scopes of the `contacts` service in SERVICES (src/providers.ts), asked for only when the person ticks Contacts or presses Allow on the accounts page. */
export const MICROSOFT_CONTACTS_SCOPES = ["Contacts.ReadWrite", "People.Read"];
/** The scope of the `tasks` service in SERVICES (src/providers.ts), asked for only when the person ticks Tasks or presses Allow on the accounts page. */
export const MICROSOFT_TASKS_SCOPES = ["Tasks.ReadWrite"];

/** Portal steps and the redirect URI for a server at `url`. */
export function microsoftSteps(url) {
  const redirect = `${url}/microsoft/callback`;
  const steps = [
    { n: 1, title: "Open App registrations in the Microsoft Entra admin center and choose New registration",
      console: "https://entra.microsoft.com",
      detail: "Entra ID, then App registrations. You need a Microsoft Entra tenant: any work account has one, and a free Azure account creates one for a personal Microsoft account." },
    { n: 2, title: "Register the app for every account type, with a Web redirect URI",
      values: { Name: "Postie", "Supported account types": "Accounts in any organizational directory and personal Microsoft accounts", "Redirect URI platform": "Web", "Redirect URI": redirect } },
    { n: 3, title: "Copy the Application (client) ID from the Overview page" },
    { n: 4, title: "Create a client secret under Certificates and secrets and copy its Value",
      detail: "Copy the Value column, not the Secret ID. Microsoft shows it once, and secrets expire (24 months at most). Note the Expires date and enter it on the accounts page too, to be warned from 30 days before. Then add a new one there." },
    { n: 5, title: "Add Microsoft Graph delegated permissions under API permissions",
      values: { "Delegated permissions": [...MICROSOFT_SCOPES], "Optional permission (only for the Mail settings service)": [...MICROSOFT_OPTIONAL_SCOPES],
        "Optional permissions (only for the Calendar service)": [...MICROSOFT_CALENDAR_SCOPES], "Optional permission (only for the Files service)": [...MICROSOFT_FILES_SCOPES], "Optional permissions (only for the Contacts service)": [...MICROSOFT_CONTACTS_SCOPES], "Optional permission (only for the Tasks service)": [...MICROSOFT_TASKS_SCOPES] },
      detail: "Personal accounts need no admin approval. A work organisation may require its administrator to approve the app first." },
  ];
  return { redirect, steps };
}
