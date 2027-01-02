// The Zoho API console part of setup: the scopes and the console steps for a server URL.
// Used by `zoho-steps`. The client ID and secret are entered on the accounts page, never through the CLI.
// Keep in step with the base scopes in src/zoho.ts and the zoho entries of SERVICES in src/providers.ts.
export const ZOHO_SCOPES = [
  "ZohoMail.accounts.READ",
  "ZohoMail.folders.READ",
  "ZohoMail.tags.READ",
  "ZohoMail.tags.CREATE",
  "ZohoMail.messages.READ",
  "ZohoMail.messages.UPDATE",
  "ZohoMail.messages.CREATE",
  "ZohoMail.messages.DELETE",
];
/** Scopes of the services in SERVICES (src/providers.ts) for Zoho. None yet, so the accounts page shows no tick boxes. */
export const ZOHO_OPTIONAL_SCOPES = [];

/** Console steps and the redirect URI for a server at `url`. */
export function zohoSteps(url) {
  const redirect = `${url}/zoho/callback`;
  const steps = [
    { n: 1, title: "Open the Zoho API console and choose Add Client, then Server-based Applications",
      console: "https://api-console.zoho.com",
      detail: "Sign in with the Zoho account that owns the mailbox, or any Zoho account: one client serves every mailbox you link." },
    { n: 2, title: "Fill in the client details",
      values: { "Client Name": "Postie", "Homepage URL": url, "Authorized Redirect URIs": redirect },
      detail: "Create the client and copy the Client ID and Client Secret." },
    { n: 3, title: "Turn on the data centres and use the same credentials for all",
      values: { Setting: "In the client's Settings tab, tick Use the same OAuth credentials for all data centers, and turn on the US data centre (zoho.com) plus every region where you have mailboxes" },
      detail: "Postie sends every sign-in to the US page first, and Zoho then moves it to the mailbox's own data centre (US, EU, IN, AU, JP, CA, SA, AE). " +
        "Do this even if all your mailboxes are in one region. Without it a mailbox outside the US fails to link." },
    { n: 4, title: "Know the scopes Postie asks for",
      values: { Scopes: [...ZOHO_SCOPES] },
      detail: "Zoho has no scope list to fill in: Postie asks for them when you add a mailbox, and the sign-in screen shows them." },
  ];
  return { redirect, steps };
}
