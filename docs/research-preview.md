# Local research preview

Run from this checkout with its existing dependencies installed:

```sh
node scripts/research-preview.mjs
```

Open [http://127.0.0.1:8791/](http://127.0.0.1:8791/). The combined MCP endpoint is `http://127.0.0.1:8791/mcp`; area-specific endpoints use `/mcp/<area>`. The preview binds to loopback only and requires ports 8791 and 8792 to be free. It stops if either port is occupied. Stop it with Ctrl+C.

The preview creates fresh local state for each run and removes it on normal shutdown. It uses synthetic Google and Microsoft accounts and fake providers, with no real account credentials. It checks the accounts page, area catalog, MCP tools and one synthetic read for each of mail, calendar, files, contacts, tasks, chat, sheets, slides and docs on both fake accounts before reporting success. A passing check does not establish that every operation or provider is implemented. Zoho is not included in this preview.

Delivery, sharing and calendar changes are disabled in this preview. Other supported changes affect only disposable synthetic data. The preview is local research software, separate from the stable installation. A forced termination may leave a `.wrangler/research-preview-*` directory behind. Do not connect it to real accounts or expose it beyond loopback.

## Choose how much the client sees

| Address | Discovery |
| --- | --- |
| `/mcp/smart` | Three tools, `list_accounts`, `postie_status` and `find_person`. |
| `/mcp/mail`, `/mcp/sheets`, or another installed area | One area plus account lookup. |
| `/mcp` and `/mcp/all` | All installed tools plus status and person search. |

All addresses use the same server. A client chooses an address. This changes which tools it sees. The Hub checks installed areas, account permissions and switches again for every operation. Discovery alone does not grant access. An address is not a separate security boundary.

**Try a search.** Ask for information about John Smith in the synthetic preview. Start with `find_person` and `{"name":"John Smith"}`. The sample includes a saved contact, messages, an appointment, a document and a spreadsheet. The result links a candidate to its account and includes the next read tool or setup guidance. Ask only for files with `{"name":"John Smith","area":"files"}`. This narrower request skips Contacts, Mail and Calendar.

A broad search checks contact matches first. If it finds several plausible addresses it waits for an exact email before combining messages or appointments. A name alone can produce unverified candidates. A search uses at most five accounts, three concurrent operations and twenty logical reads under one provider request and byte budget. The calendar defaults to fifteen days either side of now. Ask for another window of at most 31 days to go further. Files use the provider's index. This cannot prove that every owned file, word or cell was searched. Only open selected files or ranges as a follow-up from an appropriate area or combined address.

**Check access.** Use `postie_status` with no arguments for an overview or with `{"account":"google","area":"calendar"}` for individual switches. It uses saved state without contacting a provider. A linked account can still need a new sign-in. The server can distinguish a missing area, provider setup, account link, missing consent, disabled switch and an unsupported provider or region. It cannot see which other connectors a client has installed. The connection-check skill can offer the relevant address if the client has no Postie tools.

The research wizard starts with Mail and lets the owner review the full selection. Noninteractive deployment requires explicit `--areas` (for example `mail,contacts,calendar` or `all`). The setting `POSTIE_AREAS` controls server availability. An existing research installation without a value keeps all areas. Invalid selections fail closed. The release installer is separate. Never point a research deployment at the stable Worker.

The preview does not register watches, link accounts or make external deliveries. See [calendar changes](events.md#calendar-changes) for server behaviour outside the synthetic preview.
