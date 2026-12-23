import { readFileSync, writeFileSync } from "node:fs";
import { build } from "esbuild";
import pkg from "../package.json" with { type: "json" };

const { version } = pkg;

const bundle = await build({
  stdin: {
    contents: 'export { AREAS } from "./src/areas"; export { DISCOVERY } from "./src/discovery"; export { PROVIDERS } from "./src/providers"; export { describeOnce } from "./src/tools";',
    resolveDir: process.cwd(),
  },
  bundle: true, write: false, platform: "node", format: "esm",
});
const { AREAS, DISCOVERY, PROVIDERS, describeOnce } = await import(
  "data:text/javascript;base64," + Buffer.from(bundle.outputFiles[0].contents).toString("base64")
);

function emit(path, contents) {
  if (process.argv.includes("--check")) {
    if (readFileSync(path, "utf8") !== contents) throw new Error(path + " is out of date. Run npm run build:help.");
  } else writeFileSync(path, contents);
}

const esc = s => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
const inline = s => esc(s).replace(/`([^`]+)`/g, "<code>$1</code>");
const tick = s => "`" + s + "`";
const names = {
  mail: "Gmail · Outlook · Zoho Mail", calendar: "Google Calendar · Outlook Calendar · Zoho Calendar",
  files: "Drive · OneDrive · WorkDrive", contacts: "Google Contacts · Outlook People · Zoho Contacts",
  tasks: "Google Tasks · To Do · Zoho personal tasks", docs: "Docs · Word · Writer", sheets: "Sheets · Excel · Zoho Sheet",
  slides: "Slides · PowerPoint · Show", chat: "Google Chat · Teams · Cliq", smart: "Access and person search",
};
const areas = [{ id: "smart", label: "Smart", tools: DISCOVERY }, ...AREAS];
const intro = "This reference lists the full installation. Provider support indicates which tools have handlers. Grants, switches, account type, region and file format can limit access. Use postie_status for saved permissions and tools/list for exact input schemas.";
const md = ["# Tool reference for Postie " + version, intro, "See the [handbook](handbook.md) for examples and [connection coverage](provider-coverage.md) for provider limits."];
const articles = [];
const sections = readFileSync("docs/handbook.md", "utf8").trim().split(/^## /m).slice(1);
for (const section of sections) {
  const [title, ...body] = section.trim().split(/\n\n/);
  const id = title.toLowerCase().replace(/[^a-z0-9]+/g, "-");
  articles.push(`<details data-area="guide" id="${id}"><summary>${esc(title)}</summary>${body.map(p => "<p>" + inline(p) + "</p>").join("")}</details>`);
}
const tools = new Set();
const actions = {
  send_draft: "Send mail to recipients", share_file: "Give others file access",
  send_chat_message: "Send a message", reply_chat_message: "Reply in a thread",
};
for (const area of areas) {
  const route = "/mcp/" + area.id;
  md.push("## " + area.label + " · " + route, names[area.id]);
  if (area.id === "smart") md.push("Also includes `list_accounts`. Both discovery tools are available on the combined addresses.");
  else if (area.id !== "mail") md.push("Also includes `list_accounts`.");
  for (const tool of area.tools) {
    if (tools.has(tool.name)) throw new Error("Duplicate tool " + tool.name);
    tools.add(tool.name);
    const shared = tool.name === "list_accounts";
    const providers = Object.values(PROVIDERS).filter(p => tool.noAccount || p.handlerFor(tool)).map(p => p.label);
    const group = area.groups?.find(g => g.id === tool.group);
    const schema = describeOnce(tool).inputSchema;
    const fields = Object.keys(schema.properties ?? {});
    const required = schema.required ?? [];
    const optional = fields.filter(k => !required.includes(k));
    const access = area.id === "smart" ? "Smart and combined connectors" : shared ? "Every installed connector" : route + " and combined connectors";
    const rows = [
      ["Providers", providers.join(", ")], ["Address", access],
      ["Action", actions[tool.name] ?? (tool.noAccount || tool.readOnly ? "Read or lookup" : "Change" + (tool.destructive ? " · can remove or replace data" : ""))],
      ...(group && !group.hidden ? [["Group", group.label + (group.defaultOn ? " · initially on" : " · initially off")]] : []),
      ["Required", required.map(tick).join(", ") || "None"],
      ...(optional.length ? [["Optional", optional.map(tick).join(", ")]] : []),
    ];
    md.push("### " + tool.name, tool.description, rows.map(([label,value]) => "- **" + label + "** " + value).join("\n"));
    const searchTerms = area.id === "smart" ? names.smart : names[area.id].split(" · ").filter((_,i) => tool.noAccount || Object.values(PROVIDERS)[i].handlerFor(tool)).join(" ");
    articles.push(`<details data-area="${area.id}" data-services="${esc(searchTerms)}" id="${tool.name}"><summary>${esc(tool.title)} <code>${tool.name}</code></summary><p>${inline(tool.description)}</p><dl>${rows.map(([label, value]) => "<dt>" + label + "</dt><dd>" + inline(value) + "</dd>").join("")}</dl></details>`);
  }
}
emit("docs/tools.md", md.join("\n\n") + "\n");
emit("public/help.html", `<!doctype html>
<html lang="en-AU">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="color-scheme" content="light dark">
<title>Postie help and tool search</title>
<link rel="stylesheet" href="help.css">
<script defer src="help.js"></script>
</head>
<body>
<header><a href="./">Postie</a><span>Help · ${esc(version)}</span></header>
<main>
<h1>Find an answer</h1>
<p>Search ${sections.length} guides and ${tools.size} tools. Try “Zoho contacts”, “OneDrive” or “send_draft”.</p>
<form hidden role="search">
<label>Search help<input type="search" autocomplete="off" id="query" placeholder="Search guides, tools and inputs"></label>
<label>Browse<select id="area"><option value="">All topics</option><option value="guide">Guides</option>${areas.map(area => '<option value="' + area.id + '">' + esc(area.label) + '</option>').join("")}</select></label>
<button type="reset">Clear</button>
</form>
<p role="status"></p>
<noscript>Open a section to read it. Enable JavaScript to filter results.</noscript>
<h2 id="guide">Guides</h2>
${articles.slice(0,sections.length).join("\n")}
<section><h2>Tool reference</h2><p>${esc(intro)}</p>
${articles.slice(sections.length).join("\n")}</section>
</main>
</body>
</html>
`);
console.log(`Postie ${version} · ${sections.length} guides · ${tools.size} tools · ${AREAS.length} areas`);
