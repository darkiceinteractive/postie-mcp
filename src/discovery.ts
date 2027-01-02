import { z } from "zod";
import { version } from "../package.json";
import type { ToolDef } from "./mail-tools";
import type { Env } from "./env";
import type { AccountView } from "./hub";
import { AREAS } from "./areas";
import { UNREADABLE_TEXT } from "./gmail";
import { installedAreas } from "./features";
import { personInput } from "./person-search";

const local = { group: "read", scope: null, noAccount: true, readOnly: true,
  handler: async () => { throw new Error("Run discovery through Hub"); } } as const;

export const statusInput = z.object({
  account: z.string().min(1).max(320).optional().describe("Optional linked alias, email or default"),
  area: z.enum(["mail", "calendar", "contacts", "files", "tasks", "docs", "sheets", "slides", "chat"]).optional().describe("Optional area for tool-level detail"),
}).strict();

export const DISCOVERY: ToolDef[] = [
  { ...local, name: "postie_status", title: "Check connections",
    description: "Check installed features, linked accounts, allowed tools and setup steps without reading any provider data. Ask for one area for tool-level detail. Never grants permission.",
    input: statusInput },
  { ...local, name: "find_person", title: "Find a person across accounts",
    description: "Find information about a person across enabled contacts, mail, appointments and indexed files including documents and spreadsheets. Read-only, bounded. Resolve namesakes before combining. Report gaps. Use narrower tools for details.",
    input: personInput },
];

const probes: Record<string, string> = {mail:"search", calendar:"list_events", contacts:"search_contacts", files:"search_files",
  tasks:"list_tasks", docs:"read_document", sheets:"get_workbook", slides:"get_presentation", chat:"list_chat_spaces"};
const labels: Record<string, string> = {
  link_account: "Link an account on the accounts page or review account visibility.",
  configure_provider: "Ask the owner to configure this provider on the accounts page.",
  ready: "Ready for the indicated read. Other actions have separate checks.",
  sign_in: "Sign in again on the accounts page.",
  unreadable: UNREADABLE_TEXT,
  permission: "Choose Allow for this area and review the provider consent.",
  off: "Review the account's group and individual tool switches.",
  unavailable: "Unsupported for this provider, account type or region.",
  not_installed: "Ask the server owner to add the area in setup. A separate server is unnecessary.",
  preview_only: "External delivery and calendar changes are off in the preview.",
};
function classify(reason: string | null) {
  if (reason === null) return "ready";
  if (reason.includes("reauth_needed")) return "sign_in";
  if (reason.includes("(unreadable)")) return "unreadable";
  if (reason.includes("switched off")) return "off";
  if (reason.includes("needs_scopes")) return "permission";
  if (reason.includes("local preview")) return "preview_only";
  return "unavailable";
}
export function setupStep(env: Env, base: string, area: string, reason: string | null) {
  const installed = installedAreas(env).some(a => a.id === area);
  const state = installed ? classify(reason) : "not_installed";
  if (state === "ready") return { area, state, connector: base + "/mcp/" + area };
  return { area, state, next: labels[state], manage_url: base + "/" };
}

export function connectionReport(env: Env, base: string, input: z.infer<typeof statusInput>, visible: AccountView[],
  gate: (account: AccountView, def: ToolDef) => string | null, configured: Record<AccountView["provider"], boolean>,
  warnings: Partial<Record<AccountView["provider"], string>> = {}) {
  const installed = new Set(installedAreas(env).map(area => area.id));
  const wanted = input.account?.toLowerCase();
  const accounts = visible.filter(a => !wanted || wanted === "all" || (wanted === "default" && a.isDefault) || a.alias.toLowerCase() === wanted || a.email.toLowerCase() === wanted);
  const actions = new Set<string>();
  const providers = (["google", "microsoft", "zoho"] as const).filter(provider =>
    !wanted || wanted === "all" || accounts.some(a => a.provider === provider)).map(provider => {
    const linked = accounts.filter(a => a.provider === provider);
    const state = linked.length ? (linked.every(a => a.status === "reauth_needed") ? "sign_in" : linked.every(a => a.status === "reauth_needed" || a.status === "unreadable") ? "unreadable" : "linked")
      : configured[provider] ? "link_account" : "configure_provider";
    if (state !== "linked") actions.add(state);
    return { provider, state, accounts: linked.map(a => a.alias), ...(warnings[provider] ? { warning: warnings[provider] } : {}) };
  });
  const selected = AREAS.filter(area => !input.area || input.area === area.id);
  const areas = selected.map(area => {
    if (!installed.has(area.id)) { actions.add("not_installed"); return { area: area.id, installed: false, state: "not_installed" }; }
    const probe = area.tools.find(tool => tool.name === probes[area.id]);
    const links = accounts.map(a => {
      const state = probe ? classify(gate(a, probe)) : "unavailable";
      actions.add(state);
      const tools = input.area ? Object.fromEntries(area.tools.filter(t => !t.noAccount).map(t => {
        const result = classify(gate(a, t));
        actions.add(result);
        return [t.name, result];
      })) : undefined;
      return { account: a.alias, provider: a.provider, state, tools };
    });
    return { area: area.id, installed: true, connector: base + "/mcp/" + area.id, probe: probe?.name, accounts: links };
  });
  return {
    version, server_connected: true, connected: accounts.length > 0, providers,
    source: "Server configuration and saved grants. No provider was contacted.", manage_url: base + "/",
    ...(accounts.length ? {} : { next: "No matching visible account. Link one or review Read and list_accounts in your browser." }),
    ...(env.DEMO_MODE === "1" ? { preview: "Synthetic accounts. Live setup is disabled." } : {}),
    areas, actions: Object.fromEntries([...actions].map(k => [k, labels[k]])),
  };
}
