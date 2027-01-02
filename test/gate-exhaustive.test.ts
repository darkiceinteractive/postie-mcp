// Property: a tool reaches its provider only when its group switch is on, its own switch is on and every scope it needs is granted.
// Every other combination is refused with zero provider requests. Tools and providers are read from the registry.
import { abortAllDurableObjects, reset } from "cloudflare:test";
import { beforeAll, beforeEach, describe, expect, it } from "vitest";
import { AREAS } from "../src/areas";
import { statusInput } from "../src/discovery";
import { personInput } from "../src/person-search";
import { PROVIDERS } from "../src/providers";
import { fake } from "./fake-google";
import { msFake } from "./fake-microsoft";
import { zohoFake } from "./fake-zoho";
import { stub } from "./helpers";
import {
  ALIAS, BASE_URL, apiRequests, argumentVariants, catalog, installCounter, link, providers, requests, requiredScopes, saveClients, seedGuestEvent, subsets, supports,
  universe, writeRequests,
} from "./gate-fixture";

const totals = { pairs: 0, states: 0, calls: 0, allowed: 0, unsupported: 0 };

async function call(name: string, args: unknown) {
  requests.length = 0;
  totals.calls++;
  return stub().callTool(name, args, BASE_URL);
}

beforeAll(installCounter);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  zohoFake.reset();
  await reset();
  await abortAllDurableObjects();
  await saveClients();
});
const tools = AREAS.flatMap((area) => area.tools.map((def) => ({ area, def })));

describe.each(providers)("gate, exhaustive: %s", (provider) => {
  const granted = universe(provider);
  const has = PROVIDERS[provider].hasScope;

  it("reaches the provider only with group on, tool on and every scope granted", { timeout: 600_000 }, async () => {
    const account = await link(provider, granted);
    const hub = stub();
    for (const group of Object.keys(catalog.groups)) await hub.setSwitch(account.sub, { group }, true);
    const unexercised: string[] = [];
    const failures: string[] = [];

    for (const { area, def } of tools) {
      if (def.noAccount) {
        for (const groupOn of [true, false]) {
          for (const toolOn of [true, false]) {
            await hub.setSwitch(account.sub, { group: def.group }, groupOn);
            await hub.setSwitch(account.sub, { tool: def.name }, toolOn);
            const result = await call(def.name, {});
            totals.states++;
            const allowed = groupOn && toolOn;
            if (result.ok !== allowed || requests.length) failures.push(`${def.name} group=${groupOn} tool=${toolOn}: ok=${result.ok}, ${requests.length} requests`);
          }
        }
        totals.pairs++;
        await hub.setSwitch(account.sub, { group: def.group }, true);
        await hub.setSwitch(account.sub, { tool: def.name }, true);
        continue;
      }

      const variants = argumentVariants(def, provider, ALIAS);
      if (!supports(area, def, provider)) {
        totals.unsupported++;
        if (!variants.length) {
          failures.push(`${def.name} unsupported: no argument set passes its input schema`);
          continue;
        }
        const result = await call(def.name, variants[0]);
        if (result.ok || requests.length || !/not available/.test(result.text))
          failures.push(`${def.name} unsupported: ok=${result.ok}, ${requests.length} requests, ${result.text}`);
        continue;
      }
      totals.pairs++;

      // One argument set per distinct scope requirement, each proven to reach the provider when everything is allowed.
      const reaching = new Map<string, Record<string, unknown>>();
      const tried = new Map<string, string>();
      for (const args of variants) {
        const key = requiredScopes(def, provider, args).sort().join(" ");
        if (reaching.has(key)) continue;
        await link(provider, granted);
        const result = await call(def.name, args);
        if (apiRequests().length) reaching.set(key, args);
        else tried.set(key, `${JSON.stringify(args)} -> ${result.text.slice(0, 200)}`);
      }
      for (const [key, why] of tried) if (!reaching.has(key)) unexercised.push(`${def.name} [${key}] ${why}`);
      if (!variants.length) unexercised.push(`${def.name}: no argument set passes its input schema`);

      for (const args of reaching.values()) {
        const needs = requiredScopes(def, provider, args);
        for (const withheld of subsets(needs)) {
          const grants = granted.filter((scope) => !withheld.some((need) => has([scope], need)));
          const missing = needs.filter((need) => !has(grants, need));
          await link(provider, grants);
          for (const groupOn of [true, false]) {
            for (const toolOn of [true, false]) {
              await hub.setSwitch(account.sub, { group: def.group }, groupOn);
              await hub.setSwitch(account.sub, { tool: def.name }, toolOn);
              const allowed = groupOn && toolOn && missing.length === 0;
              const reason = !groupOn || !toolOn ? /switched off/ : /needs_scopes/;
              const refs = def.allowAll ? [ALIAS, "all"] : [ALIAS];
              totals.states++;
              for (const ref of refs) {
                const result = await call(def.name, { ...args, account: ref });
                const where = `${def.name} account=${ref} group=${groupOn} tool=${toolOn} missing=[${missing}] args=${JSON.stringify(args)}`;
                if (allowed) {
                  totals.allowed++;
                  if (!apiRequests().length) failures.push(`${where}: allowed but no provider request: ${result.text}`);
                } else if (result.ok || requests.length || !reason.test(result.text)) {
                  failures.push(`${where}: ok=${result.ok}, ${requests.length} requests, ${result.text.slice(0, 200)}`);
                }
              }
            }
          }
        }
      }
      await hub.setSwitch(account.sub, { group: def.group }, true);
      await hub.setSwitch(account.sub, { tool: def.name }, true);
    }

    expect(unexercised, "tools that could not be driven to a provider request").toEqual([]);
    expect(failures).toEqual([]);
  });

  it("needs the Invites switch before a change that involves other people", { timeout: 300_000 }, async () => {
    const account = await link(provider, granted);
    const hub = stub();
    const setInvite = async (on: boolean) => {
      for (const group of Object.keys(catalog.groups)) await hub.setSwitch(account.sub, { group }, group !== "invite" || on);
    };
    // The registry marks a tool either with withAttendees or by putting it in the Invites group.
    const needing = tools.filter((t) => (t.def.withAttendees || t.def.group === "invite") && supports(t.area, t.def, provider));
    const checked = new Set<string>();
    const storedOnly = new Set<string>();
    const failures: string[] = [];

    for (const { def } of needing) {
      const { eventId, calendarId } = seedGuestEvent(provider);
      const cases = argumentVariants(def, provider, ALIAS)
        .map((args) => ({
          ...args,
          ...("event_id" in args ? { event_id: eventId } : {}),
          ...("calendar_id" in args ? { calendar_id: calendarId } : {}),
        }) as Record<string, unknown>)
        // Without a stored event, the guests can only come from the arguments.
        .filter((args) => "event_id" in args || (Array.isArray(args.attendees) && args.attendees.length > 0));
      if (!cases.length) continue;

      await setInvite(false);
      const reason = def.group === "invite" ? /the Invites switch is off/ : /needs the Invites switch/;
      for (const args of cases) {
        seedGuestEvent(provider);
        const result = await call(def.name, args);
        checked.add(def.name);
        if ("event_id" in args && !("attendees" in args)) storedOnly.add(def.name);
        // Reading the stored event to learn about its guests is allowed; changing anything is not.
        const writes = writeRequests();
        if (result.ok || writes.length || !reason.test(result.text) || (!("event_id" in args) && requests.length))
          failures.push(`${def.name} ${JSON.stringify(args)}: ok=${result.ok}, writes=[${writes.map((w) => w.method)}], ${result.text.slice(0, 200)}`);
      }

      // Control: the same first case changes something once Invites is on, so the refusal above was the switch.
      await setInvite(true);
      seedGuestEvent(provider);
      const result = await call(def.name, cases[0]);
      if (!result.ok || !writeRequests().length) failures.push(`${def.name} with Invites on: ok=${result.ok}, ${writeRequests().length} writes, ${result.text.slice(0, 200)}`);
    }

    const names = needing.map((t) => t.def.name);
    expect(names).toEqual(expect.arrayContaining(["create_event", "update_event", "delete_event", "respond_event"]));
    expect([...checked], "tools needing Invites that were not checked").toEqual(names);
    const onStored = needing.filter((t) => "event_id" in argumentVariants(t.def, provider, ALIAS)[0]).map((t) => t.def.name);
    expect([...storedOnly], "tools not checked against guests held only on the stored event").toEqual(onStored);
    expect(failures).toEqual([]);
  });

  it("keeps find_person away from an area whose gate refuses it", { timeout: 300_000 }, async () => {
    const account = await link(provider, granted);
    const hub = stub();
    for (const group of Object.keys(catalog.groups)) await hub.setSwitch(account.sub, { group }, true);
    const window = { start: "2026-12-15T00:00:00Z", end: "2026-12-20T00:00:00Z" };
    const person = { name: "Sample Person", email: "person@example.test", account: ALIAS, ...window };
    // The read tool behind each area, with the arguments find_person gives it (they decide which scopes it needs).
    const stages: Record<string, { tool: string; args: Record<string, unknown> }> = {
      contacts: { tool: "search_contacts", args: { account: ALIAS, query: person.email, include_suggested: false, max_results: 20 } },
      mail: { tool: "search", args: { account: ALIAS, query: person.email, max_results: 10 } },
      calendar: { tool: "list_events", args: { account: ALIAS, ...window, max_results: 50 } },
      files: { tool: "search_files", args: { account: ALIAS, query: person.name, max_results: 20 } },
    };
    expect(Object.keys(stages).sort()).toEqual(personInput.shape.area.unwrap().options.filter((a) => a !== "all").sort());
    const listing = catalog.toolByName.get("list_accounts")!;
    const failures: string[] = [];
    const run = async (area: string, state: string, allowed: boolean) => {
      const result = await call("find_person", { ...person, area });
      if (allowed ? !apiRequests().length : requests.length)
        failures.push(`area=${area} ${state}: ${allowed ? "no provider request" : `${requests.length} requests`}, ${result.text.slice(0, 200)}`);
    };

    for (const [area, { tool, args }] of Object.entries(stages)) {
      const def = catalog.toolByName.get(tool)!;
      const supported = supports(catalog.areaByToolName.get(tool)!, def, provider);
      const needs = supported ? requiredScopes(def, provider, def.input.parse(args)) : [];
      for (const withheld of subsets(needs)) {
        const grants = granted.filter((scope) => !withheld.some((need) => has([scope], need)));
        const missing = needs.filter((need) => !has(grants, need));
        await link(provider, grants);
        for (const groupOn of [true, false]) {
          for (const toolOn of [true, false]) {
            await hub.setSwitch(account.sub, { group: def.group }, groupOn);
            await hub.setSwitch(account.sub, { tool }, toolOn);
            await run(area, `group=${groupOn} tool=${toolOn} missing=[${missing}]`, supported && groupOn && toolOn && !missing.length);
          }
        }
      }
      await hub.setSwitch(account.sub, { group: def.group }, true);
      await hub.setSwitch(account.sub, { tool }, true);
      await link(provider, granted);
    }

    // An account hidden from list_accounts is not searched at all.
    for (const target of [{ group: listing.group }, { tool: listing.name }]) {
      await hub.setSwitch(account.sub, target, false);
      for (const area of ["all", ...Object.keys(stages)]) await run(area, `${JSON.stringify(target)} off`, false);
      await hub.setSwitch(account.sub, target, true);
    }

    for (const { tool } of Object.values(stages)) await hub.setSwitch(account.sub, { tool }, false);
    await run("all", "every read tool unticked", false);
    expect(failures).toEqual([]);
  });

  it("never reaches the provider from postie_status", { timeout: 300_000 }, async () => {
    const account = await link(provider, granted);
    const hub = stub();
    const areas = [undefined, ...statusInput.shape.area.unwrap().options];
    const failures: string[] = [];
    for (const grants of [granted, PROVIDERS[provider].baseScopes, []]) {
      await link(provider, grants);
      for (const on of [true, false]) {
        for (const group of Object.keys(catalog.groups)) await hub.setSwitch(account.sub, { group }, on);
        for (const area of areas) {
          for (const ref of [undefined, ALIAS, "all"]) {
            const result = await call("postie_status", { area, account: ref });
            if (!result.ok || requests.length)
              failures.push(`grants=${grants.length} groups=${on} area=${area} account=${ref}: ok=${result.ok}, ${requests.length} requests`);
          }
        }
      }
    }
    expect(failures).toEqual([]);
  });

  it("starts a freshly linked account with the delivering, sharing and destructive groups off", async () => {
    const account = await link(provider, granted);
    const off = AREAS.flatMap((area) => area.groups).filter((g) => !g.defaultOn).map((g) => g.id);
    // Guards against a delivering or destructive group being switched to default on.
    const known = ["send", "settings", "calendar_edit", "invite", "share", "chat_send", ...Object.keys(catalog.groups).filter((g) => /_(replace|delete)$/.test(g))];
    expect(off).toEqual(expect.arrayContaining(known));
    expect(off.filter((g) => account.groups[g] !== false), "groups on by default").toEqual([]);
    const enabled = await stub().listEnabledTools();
    for (const { area, def } of tools.filter((t) => off.includes(t.def.group) && supports(t.area, t.def, provider))) {
      expect(enabled, def.name).not.toContain(def.name);
      const variants = argumentVariants(def, provider, ALIAS);
      expect(variants.length, `${area.id}.${def.name}`).toBeGreaterThan(0);
      const result = await call(def.name, variants[0]);
      expect(result.ok, def.name).toBe(false);
      expect(result.text, def.name).toMatch(/switched off/);
      expect(requests, def.name).toEqual([]);
    }
  });
});

// One line per tool and provider: each distinct set of scopes its arguments can require. Update on purpose only.
const PINNED_SCOPES = [
    "google search: gmail.readonly",
    "google check_new_mail: gmail.readonly",
    "google get_thread: gmail.readonly",
    "google get_attachment: gmail.readonly",
    "google list_labels: gmail.readonly",
    "google archive: gmail.modify",
    "google mark_read: gmail.modify",
    "google star: gmail.modify",
    "google modify_labels: gmail.modify",
    "google create_label: gmail.modify",
    "google trash: gmail.modify",
    "google untrash: gmail.modify",
    "google create_draft: gmail.compose",
    "google reply_draft: gmail.compose",
    "google forward_draft: gmail.compose",
    "google update_draft: gmail.compose",
    "google delete_draft: gmail.compose",
    "google send_draft: gmail.compose",
    "google list_filters: gmail.settings.basic",
    "google create_filter: gmail.settings.basic",
    "google list_send_as: gmail.settings.basic",
    "google list_calendars: calendar.readonly",
    "google list_events: calendar.readonly",
    "google get_event: calendar.readonly",
    "google find_free_time: calendar.readonly",
    "google create_event: calendar.events",
    "google update_event: calendar.events",
    "google delete_event: calendar.events",
    "google respond_event: calendar.events",
    "google search_files: drive drive.readonly",
    "google list_folder: drive drive.readonly",
    "google get_file: drive drive.readonly",
    "google read_file: drive drive.readonly",
    "google create_folder: drive",
    "google upload_file: drive",
    "google rename_file: drive",
    "google move_file: drive",
    "google trash_file: drive",
    "google share_file: drive",
    "google search_contacts: contacts.readonly",
    "google get_contact: contacts.readonly",
    "google list_contact_groups: contacts.readonly",
    "google create_contact: contacts",
    "google update_contact: contacts",
    "google save_suggested_contact: contacts contacts.other.readonly",
    "google delete_contact: contacts",
    "google list_task_lists: tasks.readonly",
    "google list_tasks: tasks.readonly",
    "google get_task: tasks.readonly",
    "google create_task: tasks",
    "google update_task: tasks",
    "google complete_task: tasks",
    "google create_task_list: tasks",
    "google rename_task_list: tasks",
    "google delete_task: tasks",
    "google delete_task_list: tasks",
    "google get_document: documents.readonly",
    "google read_document: documents.readonly",
    "google create_document: documents",
    "google append_document_text: documents",
    "google replace_document_text: documents",
    "google export_document: documents documents.readonly drive.readonly",
    "google get_workbook: spreadsheets.readonly",
    "google read_range: spreadsheets.readonly",
    "google create_workbook: spreadsheets",
    "google append_rows: spreadsheets",
    "google write_range: spreadsheets",
    "google export_workbook: drive.readonly spreadsheets spreadsheets.readonly",
    "google get_presentation: presentations.readonly",
    "google read_slides: presentations.readonly",
    "google create_presentation: presentations",
    "google append_slide: presentations",
    "google replace_slide_text: presentations",
    "google export_presentation: drive.readonly presentations presentations.readonly",
    "google list_chat_spaces: chat.spaces.readonly",
    "google get_chat_space: chat.spaces.readonly",
    "google list_chat_messages: chat.messages.readonly",
    "google get_chat_message: chat.messages.readonly",
    "google send_chat_message: chat.messages.create chat.spaces.readonly",
    "google reply_chat_message: chat.messages.create chat.spaces.readonly",
    "microsoft search: Mail.Read",
    "microsoft check_new_mail: Mail.Read",
    "microsoft get_thread: Mail.Read",
    "microsoft get_attachment: Mail.Read",
    "microsoft list_labels: MailboxSettings.Read",
    "microsoft archive: Mail.ReadWrite",
    "microsoft mark_read: Mail.ReadWrite",
    "microsoft star: Mail.ReadWrite",
    "microsoft modify_labels: Mail.ReadWrite",
    "microsoft create_label: MailboxSettings.ReadWrite",
    "microsoft trash: Mail.ReadWrite",
    "microsoft untrash: Mail.ReadWrite",
    "microsoft create_draft: Mail.ReadWrite",
    "microsoft reply_draft: Mail.ReadWrite",
    "microsoft forward_draft: Mail.ReadWrite",
    "microsoft update_draft: Mail.ReadWrite",
    "microsoft delete_draft: Mail.ReadWrite",
    "microsoft send_draft: Mail.Send",
    "microsoft list_filters: MailboxSettings.Read",
    "microsoft create_filter: MailboxSettings.ReadWrite",
    "microsoft list_calendars: Calendars.Read",
    "microsoft list_events: Calendars.Read",
    "microsoft get_event: Calendars.Read",
    "microsoft find_free_time: Calendars.Read",
    "microsoft create_event: Calendars.ReadWrite",
    "microsoft update_event: Calendars.ReadWrite",
    "microsoft delete_event: Calendars.ReadWrite",
    "microsoft respond_event: Calendars.ReadWrite",
    "microsoft search_files: Files.Read Files.ReadWrite",
    "microsoft list_folder: Files.Read Files.ReadWrite",
    "microsoft get_file: Files.Read Files.ReadWrite",
    "microsoft read_file: Files.Read Files.ReadWrite",
    "microsoft create_folder: Files.ReadWrite",
    "microsoft upload_file: Files.ReadWrite",
    "microsoft rename_file: Files.ReadWrite",
    "microsoft move_file: Files.ReadWrite",
    "microsoft trash_file: Files.ReadWrite",
    "microsoft share_file: Files.ReadWrite",
    "microsoft search_contacts: Contacts.Read",
    "microsoft get_contact: Contacts.Read",
    "microsoft list_contact_groups: Contacts.Read",
    "microsoft create_contact: Contacts.ReadWrite",
    "microsoft update_contact: Contacts.ReadWrite",
    "microsoft save_suggested_contact: Contacts.ReadWrite People.Read",
    "microsoft delete_contact: Contacts.ReadWrite",
    "microsoft list_task_lists: Tasks.Read",
    "microsoft list_tasks: Tasks.Read",
    "microsoft get_task: Tasks.Read",
    "microsoft create_task: Tasks.ReadWrite",
    "microsoft update_task: Tasks.ReadWrite",
    "microsoft complete_task: Tasks.ReadWrite",
    "microsoft create_task_list: Tasks.ReadWrite",
    "microsoft rename_task_list: Tasks.ReadWrite",
    "microsoft delete_task: Tasks.ReadWrite",
    "microsoft delete_task_list: Tasks.ReadWrite",
    "microsoft get_document: Files.Read",
    "microsoft read_document: Files.Read",
    "microsoft create_document: Files.Read Files.ReadWrite",
    "microsoft append_document_text: Files.Read Files.ReadWrite",
    "microsoft replace_document_text: Files.Read Files.ReadWrite",
    "microsoft export_document: Files.Read",
    "microsoft get_workbook: Files.Read Files.ReadWrite",
    "microsoft read_range: Files.Read Files.ReadWrite",
    "microsoft create_workbook: Files.Read Files.ReadWrite",
    "microsoft append_rows: Files.Read Files.ReadWrite",
    "microsoft write_range: Files.Read Files.ReadWrite",
    "microsoft export_workbook: Files.Read Files.ReadWrite",
    "microsoft get_presentation: Files.Read",
    "microsoft read_slides: Files.Read",
    "microsoft create_presentation: Files.Read Files.ReadWrite",
    "microsoft append_slide: Files.Read Files.ReadWrite",
    "microsoft replace_slide_text: Files.Read Files.ReadWrite",
    "microsoft export_presentation: Files.Read",
    "microsoft list_chat_spaces: Channel.ReadBasic.All Team.ReadBasic.All | Chat.Read",
    "microsoft get_chat_space: Channel.ReadBasic.All | Chat.Read",
    "microsoft list_chat_messages: ChannelMessage.Read.All | Chat.Read",
    "microsoft get_chat_message: ChannelMessage.Read.All | Chat.Read",
    "microsoft send_chat_message: Channel.ReadBasic.All ChannelMessage.Send | Chat.Read ChatMessage.Send",
    "microsoft reply_chat_message: Channel.ReadBasic.All ChannelMessage.Read.All ChannelMessage.Send",
    "zoho search: ZohoMail.messages.READ",
    "zoho check_new_mail: ZohoMail.messages.READ",
    "zoho get_thread: ZohoMail.messages.READ",
    "zoho get_attachment: ZohoMail.messages.READ",
    "zoho list_labels: ZohoMail.tags.READ",
    "zoho archive: ZohoMail.messages.UPDATE",
    "zoho mark_read: ZohoMail.messages.UPDATE",
    "zoho star: ZohoMail.messages.UPDATE",
    "zoho modify_labels: ZohoMail.messages.UPDATE",
    "zoho create_label: ZohoMail.tags.CREATE",
    "zoho trash: ZohoMail.messages.UPDATE",
    "zoho untrash: ZohoMail.messages.UPDATE",
    "zoho create_draft: ZohoMail.messages.CREATE",
    "zoho reply_draft: ZohoMail.messages.CREATE",
    "zoho forward_draft: ZohoMail.messages.CREATE",
    "zoho update_draft: ZohoMail.messages.CREATE",
    "zoho delete_draft: ZohoMail.messages.DELETE",
    "zoho send_draft: ZohoMail.messages.CREATE",
    "zoho list_send_as: ZohoMail.accounts.READ",
    "zoho list_calendars: ZohoCalendar.calendar.READ",
    "zoho list_events: ZohoCalendar.calendar.READ ZohoCalendar.event.READ | ZohoCalendar.event.READ",
    "zoho get_event: ZohoCalendar.calendar.READ ZohoCalendar.event.READ | ZohoCalendar.event.READ",
    "zoho find_free_time: ZohoCalendar.freebusy.READ",
    "zoho create_event: ZohoCalendar.calendar.READ ZohoCalendar.event.CREATE | ZohoCalendar.event.CREATE",
    "zoho update_event: ZohoCalendar.calendar.READ ZohoCalendar.event.READ ZohoCalendar.event.UPDATE | ZohoCalendar.event.READ ZohoCalendar.event.UPDATE",
    "zoho delete_event: ZohoCalendar.calendar.READ ZohoCalendar.event.DELETE ZohoCalendar.event.READ | ZohoCalendar.event.DELETE ZohoCalendar.event.READ",
    "zoho respond_event: ZohoCalendar.calendar.READ ZohoCalendar.event.READ ZohoCalendar.event.UPDATE | ZohoCalendar.event.READ ZohoCalendar.event.UPDATE",
    "zoho search_files: WorkDrive.team.READ WorkDrive.users.READ ZohoSearch.securesearch.READ",
    "zoho list_folder: WorkDrive.files.READ | WorkDrive.files.READ WorkDrive.team.READ WorkDrive.users.READ",
    "zoho get_file: WorkDrive.files.READ",
    "zoho read_file: WorkDrive.files.READ ZohoFiles.files.READ",
    "zoho create_folder: WorkDrive.files.CREATE WorkDrive.files.READ | WorkDrive.files.CREATE WorkDrive.files.READ WorkDrive.team.READ WorkDrive.users.READ",
    "zoho upload_file: WorkDrive.files.CREATE WorkDrive.files.READ | WorkDrive.files.CREATE WorkDrive.files.READ WorkDrive.team.READ WorkDrive.users.READ",
    "zoho rename_file: WorkDrive.files.UPDATE",
    "zoho move_file: WorkDrive.files.READ WorkDrive.files.UPDATE",
    "zoho trash_file: WorkDrive.files.UPDATE",
    "zoho share_file: WorkDrive.files.READ WorkDrive.files.sharing.CREATE",
    "zoho search_contacts: zohocontacts.contactapi.READ",
    "zoho get_contact: zohocontacts.contactapi.READ",
    "zoho list_contact_groups: zohocontacts.contactapi.READ",
    "zoho create_contact: zohocontacts.contactapi.CREATE zohocontacts.contactapi.READ",
    "zoho update_contact: zohocontacts.contactapi.READ zohocontacts.contactapi.UPDATE",
    "zoho delete_contact: zohocontacts.contactapi.DELETE",
    "zoho list_task_lists: ZohoMail.tasks.READ",
    "zoho list_tasks: ZohoMail.tasks.READ",
    "zoho get_task: ZohoMail.tasks.READ",
    "zoho create_task: ZohoMail.tasks.CREATE",
    "zoho update_task: ZohoMail.tasks.READ ZohoMail.tasks.UPDATE",
    "zoho complete_task: ZohoMail.tasks.READ ZohoMail.tasks.UPDATE",
    "zoho delete_task: ZohoMail.tasks.DELETE ZohoMail.tasks.READ",
    "zoho get_document: WorkDrive.files.ALL WorkDrive.organization.ALL WorkDrive.workspace.ALL ZohoWriter.documentEditor.ALL",
    "zoho read_document: WorkDrive.files.ALL WorkDrive.organization.ALL WorkDrive.workspace.ALL ZohoWriter.documentEditor.ALL",
    "zoho create_document: WorkDrive.files.ALL WorkDrive.organization.ALL WorkDrive.workspace.ALL ZohoWriter.documentEditor.ALL",
    "zoho export_document: WorkDrive.files.ALL WorkDrive.organization.ALL WorkDrive.workspace.ALL ZohoWriter.documentEditor.ALL",
    "zoho get_workbook: ZohoSheet.dataAPI.READ",
    "zoho read_range: ZohoSheet.dataAPI.READ",
    "zoho create_workbook: ZohoSheet.dataAPI.UPDATE",
    "zoho append_rows: ZohoSheet.dataAPI.UPDATE",
    "zoho write_range: ZohoSheet.dataAPI.UPDATE",
    "zoho export_workbook: ZohoSheet.dataAPI.READ",
    "zoho get_presentation: ZohoShow.showdocslist.READ",
    "zoho read_slides: ZohoShow.showdocslist.READ",
    "zoho create_presentation: ZohoShow.showdocslist.CREATE",
    "zoho append_slide: ZohoShow.showdocslist.CREATE",
    "zoho list_chat_spaces: ZohoCliq.Chats.READ",
    "zoho get_chat_space: ZohoCliq.Chats.READ",
    "zoho list_chat_messages: ZohoCliq.Messages.READ",
    "zoho get_chat_message: ZohoCliq.Messages.READ",
    "zoho send_chat_message: ZohoCliq.Chats.READ ZohoCliq.Webhooks.CREATE",
    "zoho reply_chat_message: ZohoCliq.Chats.READ ZohoCliq.Messages.READ ZohoCliq.Webhooks.CREATE",
];

// A scope dropped from a tool row would still pass the properties above, which read the requirement from that row.
it("requires the pinned scopes for every tool and provider", () => {
  const pinned = providers.flatMap((provider) =>
    tools
      .filter(({ area, def }) => !def.noAccount && supports(area, def, provider))
      .map(({ def }) => {
        const sets = argumentVariants(def, provider, ALIAS).map((args) =>
          requiredScopes(def, provider, args).map((scope) => scope.replace("https://www.googleapis.com/auth/", "")).sort().join(" "),
        );
        return `${provider} ${def.name}: ${[...new Set(sets)].sort().join(" | ")}`;
      }),
  );
  expect(pinned).toEqual(PINNED_SCOPES);
});

// Last, so it counts every run above. A hook's output can be lost; a test's is kept.
it("reports the combinations that ran", () => {
  console.log(
    `gate: ${totals.pairs} tool x provider pairs, ${totals.states} tool x provider x state combinations (${totals.allowed} allowed calls), ${totals.unsupported} unsupported pairs, ${totals.calls} calls`,
  );
  expect(totals.states).toBeGreaterThan(totals.pairs * 4 - 1);
});
