// Browser tests for the account page (public/), run against the canned API in stub-server.mjs.
// Usage: npm run test:ui   (node --test test/ui/)
//
// Needs Chrome or Chromium. It is found on the usual macOS paths and on PATH; set CHROME_PATH to override.
// Without a browser the whole suite is skipped (not failed). In CI, install one before the run, for example
// on GitHub Actions the ubuntu runners already ship google-chrome, or use `browser-actions/setup-chrome`
// and export its path as CHROME_PATH.
import { after, before, describe, test } from "node:test";
import assert from "node:assert/strict";
import { connect, describeEvent, findChrome, launchChrome, pageEndpoint, sleep } from "./cdp.mjs";
import { STUB_SETUP_CODE, STUB_SIGN_IN, STUB_TOO_MANY, requests, start, starts, stop } from "./stub-server.mjs";

const chromePath = findChrome();
const skip = chromePath ? false : "Chrome or Chromium not found: install one or set CHROME_PATH to run the browser tests";

const SCENARIOS = ["signedout", "missing", "zero", "three", "twelve", "error", "setup", "setupshort"];
// Requests the page makes that are meant to fail in a scenario, and so log a network error in the console.
const EXPECTED_FAILURES = { signedout: 401, missing: 401, error: 500, setup: 401, setupshort: 401 };

const PAGE_HELPERS = `window.__t = {
  rows: () => [...document.querySelectorAll('tbody.berth')],
  alias: (r) => r.querySelector('td.sw input').getAttribute('aria-label').split(' for ')[1],
  row: (alias) => __t.rows().find((r) => __t.alias(r) === alias),
  sw: (alias, label) => document.querySelector('input[aria-label="' + label + ' for ' + alias + '"]'),
  info: () => __t.rows().map((r) => ({
    alias: __t.alias(r),
    address: r.querySelector('.address').textContent,
    status: r.querySelector('.lamp').textContent,
    isDefault: !!r.querySelector('.default-tag'),
    switches: Object.fromEntries([...r.querySelectorAll('td.sw input')].map((i) => [i.getAttribute('aria-label').split(' for ')[0].toLowerCase(), i.checked])),
  })),
  msg: (alias) => { const m = __t.row(alias).querySelector('.row-msg'); return { text: m.textContent, cls: m.className }; },
};`;

const CSP_PROBE = `window.__csp = [];
document.addEventListener('securitypolicyviolation', (e) => window.__csp.push(e.violatedDirective + ' ' + e.blockedURI));`;

describe("account page in headless Chrome", { skip }, () => {
  let base;
  let chrome;
  let cdp;
  let events = [];
  let dialogs = [];
  let dialogAnswer = false;

  const send = (method, params) => cdp.send(method, params);

  async function ev(expression) {
    const r = await send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (r.exceptionDetails) throw new Error(`page error: ${r.exceptionDetails.exception?.description || r.exceptionDetails.text}`);
    return r.result.value;
  }

  async function waitUntil(fn, what, ms = 5000) {
    const end = Date.now() + ms;
    let last;
    while (Date.now() < end) {
      try {
        last = await fn();
        if (last) return last;
      } catch (e) {
        last = e;
      }
      await sleep(40);
    }
    throw new Error(`timed out waiting for ${what}${last instanceof Error ? `: ${last.message}` : ""}`);
  }

  const waitFor = (expression, what, ms) => waitUntil(() => ev(expression), what, ms);

  async function visit(scenario, { width = 1280, height = 900, query = "", overview = false } = {}) {
    await fetch(`${base}/__reset`, { redirect: "manual" });
    requests.length = 0;
    starts.length = 0;
    dialogs = [];
    dialogAnswer = false;
    await send("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: 1, mobile: width < 720 });
    await send("Page.navigate", { url: "about:blank" });
    events = [];
    const path = `/s/${scenario}/${query}`;
    await send("Page.navigate", { url: `${base}${path}` });
    await waitFor(`location.pathname === '/s/${scenario}/' && document.readyState === 'complete' && !!document.getElementById('app') && document.getElementById('app').textContent.trim() !== 'Loading'`, `${scenario} to render`);
    await ev(PAGE_HELPERS);
    // Exercise the full comparison table for the existing switch and permissions suite.
    await ev(`{ const b = document.getElementById("account-view"); if (b && (b.textContent === "Show all switches") !== ${overview}) b.click(); }`);
  }

  const info = () => ev("JSON.stringify(__t.info())").then(JSON.parse);
  const bodyText = () => ev("document.body.innerText");
  const settle = () => sleep(250);
  const click = (selector) => ev(`document.querySelector(${JSON.stringify(selector)}).click()`);
  const fkSel = (value) => `[data-fk="${value}"]`;

  // Opens the add-account wizard and picks a kind of account.
  async function startWizard(provider) {
    await click(fkSel("add-account"));
    await waitFor("document.getElementById('wiz-h')?.textContent === 'Which kind of account?'", "the account type step");
    await click(fkSel(`wiz-p:${provider}`));
  }

  // Presses Next through the one-time setup parts until the form shows, and returns the code and text seen on the way.
  async function walkSetup() {
    const codes = [];
    const text = [];
    for (let i = 0; i < 12; i++) {
      const r = await ev(`JSON.stringify({ form: !!document.querySelector('.wizard form.setup-form'), codes: [...document.querySelectorAll('.wiz-card code')].map((c) => c.textContent), text: document.querySelector('.wiz-card').textContent })`).then(JSON.parse);
      codes.push(...r.codes);
      text.push(r.text);
      if (r.form) return { codes, text: text.join("\n") };
      await click(fkSel("wiz-next"));
    }
    throw new Error("the setup steps never reached the form");
  }

  // Moves from the access step to the sign-in step and returns the sign-in link.
  async function signinHref() {
    await click(fkSel("wiz-next"));
    await waitFor("document.getElementById('wiz-h')?.textContent === 'Ready to sign in'", "the sign-in step");
    return ev(`document.querySelector('a[data-fk="wiz-go"]').getAttribute('href')`);
  }

  async function problems(scenario) {
    await settle();
    const expected = EXPECTED_FAILURES[scenario];
    const lines = events
      .filter((m) => m.method === "Log.entryAdded" ? m.params.entry.level === "error" || m.params.entry.level === "warning" : true)
      .filter((m) => !(m.method === "Log.entryAdded" && expected && m.params.entry.source === "network" && m.params.entry.text.includes(String(expected)) && m.params.entry.url?.endsWith("/api/state")))
      .map(describeEvent)
      .filter(Boolean)
      .filter((l) => !l.startsWith("console.log") && !l.startsWith("console.info") && !l.startsWith("console.debug"));
    const csp = await ev("JSON.stringify(window.__csp || [])").then(JSON.parse);
    return [...lines, ...csp.map((c) => `csp: ${c}`)];
  }

  before(async () => {
    base = `http://127.0.0.1:${await start(0)}`;
    chrome = await launchChrome(chromePath);
    cdp = await connect(await pageEndpoint(chrome.port));
    cdp.on((m) => {
      if (m.method === "Page.javascriptDialogOpening") {
        dialogs.push(m.params.message);
        send("Page.handleJavaScriptDialog", { accept: dialogAnswer }).catch(() => {});
      } else if (["Log.entryAdded", "Runtime.consoleAPICalled", "Runtime.exceptionThrown"].includes(m.method)) events.push(m);
    });
    await send("Page.enable");
    await send("Runtime.enable");
    await send("Log.enable");
    await send("Page.addScriptToEvaluateOnNewDocument", { source: CSP_PROBE });
  });

  after(async () => {
    cdp?.close();
    await chrome?.close();
    await stop();
  });

  test("help searches local guides, service names and tool inputs without sending the query", async () => {
    await visit("three", { width: 320, height: 700 });
    assert.equal(await ev("document.querySelector('a[href=\"/help.html\"]').textContent"), "Help and tool search");
    await send("Page.navigate", { url: base + "/help.html" });
    await waitFor("document.querySelector('form[role=search]')?.hidden === false", "help search");
    const count = await ev("document.querySelectorAll('details').length");
    const outgoing = [];
    await send("Network.enable");
    const unsubscribe = cdp.on(event => {
      // Chrome asks for the icon by itself, sometimes only now.
      if (event.method === "Network.requestWillBeSent" && event.params.request.url !== base + "/favicon.ico") outgoing.push(event.params.request.url);
    });
    const filter = (query, area) => ev(`(() => {
      document.getElementById("area").value = ${JSON.stringify(area)};
      const q = document.getElementById("query");
      q.value = ${JSON.stringify(query)};
      q.dispatchEvent(new Event("input", {bubbles: true}));
      return [...document.querySelectorAll("details:not([hidden])")].map(node => node.id);
    })()`);
    assert.deepEqual(await filter("", "smart"), ["postie_status", "find_person", "list_accounts"]);
    assert.deepEqual(await filter("Excel read_range", "sheets"), ["read_range"]);
    assert.deepEqual(await filter("Zoho append_sheet_end", "sheets"), ["append_rows"]);
    assert.ok((await filter("OneDrive", "files")).includes("get_file"));
    assert.ok((await filter("redirect_uri_mismatch", "guide")).length);
    assert.deepEqual(await filter("unmatched example", ""), []);
    assert.match(await ev("document.querySelector('[role=status]').textContent"), /No results/);
    await ev("document.querySelector('button[type=reset]').click()");
    assert.equal(await ev("document.querySelectorAll('details:not([hidden])').length"), count);
    await ev("location.hash = 'append_rows'");
    await waitFor("document.getElementById('append_rows').open", "direct link");
    assert.equal(await ev("document.documentElement.scrollWidth"), 320);
    assert.deepEqual(await problems("three"), []);
    unsubscribe();
    await send("Network.disable");
    assert.deepEqual(outgoing, []);
  });

  describe("states", () => {
    test("signed out shows the sign-in control and no account table", async () => {
      await visit("signedout");
      const r = await ev(`JSON.stringify({ link: document.querySelector('#app a.button[href="/login"]')?.textContent, table: !!document.querySelector('table'), who: document.getElementById('who').textContent, version: document.getElementById('version') })`).then(JSON.parse);
      assert.equal(r.version, null);
      assert.equal(r.link, "Sign in with Google");
      assert.equal(r.table, false);
      assert.equal(r.who, "");
    });

    test("zero accounts shows the empty state and an Add account control", async () => {
      await visit("zero");
      const r = await ev(`JSON.stringify({ empty: document.querySelector('.empty-row')?.textContent, add: document.querySelector('button[data-fk="add-account"]')?.textContent, rows: __t.rows().length, tally: document.getElementById('tally').textContent })`).then(JSON.parse);
      assert.match(r.empty, /No accounts yet/);
      assert.match(r.add, /Add an account/);
      assert.equal(r.rows, 0);
      assert.equal(r.tally, "None linked yet");
      await click(fkSel("add-account"));
      await waitFor("document.getElementById('wiz-h')?.textContent === 'Which kind of account?'", "the wizard");
      assert.deepEqual(await ev("JSON.stringify([...document.querySelectorAll('.choice')].map((c) => c.dataset.fk))").then(JSON.parse), ["wiz-p:google", "wiz-p:microsoft", "wiz-p:zoho"]);
    });

    test("three accounts render with addresses, status, default badge and switches", async () => {
      await visit("three");
      const rows = await info();
      assert.deepEqual(
        rows.map(({ alias, address, status, isDefault }) => ({ alias, address, status, isDefault })),
        [
          { alias: "personal", address: "morgan.reyes@example.test", status: "Working", isDefault: true },
          { alias: "studio", address: "morgan@studio-harbour.example.test", status: "Needs permissions", isDefault: false },
          { alias: "work", address: "m.reyes@northwind.example.test", status: "Sign in again", isDefault: false },
        ],
      );
      assert.deepEqual(rows.map((r) => r.switches.send), [false, true, false]);
      assert.deepEqual(rows.map((r) => r.switches.settings), [false, false, false]);
      assert.deepEqual(rows.map((r) => [r.switches.contacts, r.switches["contact changes"], r.switches["delete contacts"]]), [[true, true, false], [true, true, false], [true, true, false]]);
      assert.deepEqual(rows.map((r) => [r.switches.tasks, r.switches["task changes"], r.switches["delete tasks"]]), [[true, true, false], [true, true, false], [true, true, false]]);
      assert.deepEqual(rows.map((r) => [r.switches.read, r.switches.organise, r.switches.draft]), [[true, true, true], [true, true, true], [true, true, true]]);
      const tally = await ev("document.getElementById('tally').textContent");
      assert.equal(tally, "3 linked, 2 need attention");
      assert.equal(await ev("document.getElementById('version').textContent"), "Postie 9.8.7");
      // The same gap as between the sections.
      const gap = await ev("(() => { const dash = document.querySelector('.dash'); return [document.getElementById('version').getBoundingClientRect().top - dash.getBoundingClientRect().bottom, parseFloat(getComputedStyle(dash).rowGap)]; })()");
      assert.deepEqual(gap, [20, 20]);
      const defaults = await ev("document.querySelectorAll('.default-tag').length");
      assert.equal(defaults, 1);
    });

    test("the switches match what the API reports", async () => {
      await visit("three");
      const state = await ev("fetch('/api/state').then((r) => r.json())");
      const rows = await info();
      state.accounts.forEach((a, i) => {
        for (const [g, label] of [["read", "read"], ["organise", "organise"], ["draft", "draft"], ["send", "send"], ["settings", "settings"], ["contacts", "contacts"], ["contacts_edit", "contact changes"], ["contacts_delete", "delete contacts"], ["tasks", "tasks"], ["tasks_edit", "task changes"], ["tasks_delete", "delete tasks"]]) assert.equal(rows[i].switches[label], a.groups[g], `${a.alias} ${g}`);
      });
    });

    test("the error scenario shows an error and never prints [object or undefined", async () => {
      await visit("error");
      const r = await ev(`JSON.stringify({ alert: document.querySelector('.errorblock[role="alert"]')?.textContent, retry: [...document.querySelectorAll('button')].some((b) => b.textContent === 'Try again'), table: !!document.querySelector('table') })`).then(JSON.parse);
      assert.match(r.alert, /Could not load/);
      assert.equal(r.retry, true);
      assert.equal(r.table, false);
      assert.doesNotMatch(await bodyText(), /\[object|undefined/);
    });

    test("no scenario prints [object, undefined or NaN", async () => {
      for (const s of SCENARIOS) {
        await visit(s);
        assert.doesNotMatch(await bodyText(), /\[object|undefined|NaN/, s);
      }
    });

    test("twelve long-named accounts render and do not overflow a phone screen", async () => {
      await visit("twelve", { width: 390, height: 844 });
      assert.equal((await info()).length, 12);
      const m = await ev("JSON.stringify({ sw: document.documentElement.scrollWidth, iw: innerWidth })").then(JSON.parse);
      assert.equal(m.iw, 390);
      assert.ok(m.sw <= m.iw, `page is ${m.sw}px wide in a ${m.iw}px viewport`);
    });

    test("twelve accounts also fit a desktop screen", async () => {
      await visit("twelve");
      assert.equal((await info()).length, 12);
      const m = await ev("JSON.stringify({ sw: document.documentElement.scrollWidth, iw: innerWidth })").then(JSON.parse);
      assert.ok(m.sw <= m.iw, `page is ${m.sw}px wide in a ${m.iw}px viewport`);
    });

    for (const s of SCENARIOS) {
      test(`no console errors or CSP violations: ${s}`, async () => {
        await visit(s);
        assert.deepEqual(await problems(s), []);
      });
    }
  });

  describe("connector address", () => {
    test("shows enabled area tool counts and estimated token use", async () => {
      await visit("three");
      const details = await ev(`JSON.stringify({ text: document.querySelector('#connect-h')?.closest('section').textContent, address: document.querySelector('button[aria-label="Copy mail connector address"]')?.parentElement.querySelector('code')?.textContent })`).then(JSON.parse);
      assert.match(details.text, /18 tools/);
      assert.match(details.text, /about 3,400 tokens \(estimate, varies by client\)/);
      assert.match(details.text, /Listed tools stay the same; switch changes apply on the next call without reconnecting/);
      assert.match(details.text, /Provider permissions are still required/);
      assert.equal(details.address, `${base}/mcp/mail`);
    });
    test("is shown ending in /mcp with a copy button", async () => {
      await visit("three");
      const r = await ev(`JSON.stringify({ code: document.querySelector('#connect-h')?.closest('section').querySelector('.copy code')?.textContent, label: document.querySelector('button[aria-label="Copy connector address"]')?.textContent })`).then(JSON.parse);
      assert.equal(r.code, `${base}/mcp`);
      assert.match(r.code, /\/mcp$/);
      assert.equal(r.label, "Copy");
    });

    test("the copy button gives feedback when pressed", async () => {
      await visit("three");
      await ev(`document.querySelector('button[aria-label="Copy connector address"]').click()`);
      const label = await waitFor(`(() => { const t = document.querySelector('button[aria-label="Copy connector address"]').textContent; return t !== 'Copy' ? t : false; })()`, "copy feedback");
      assert.ok(["Copied", "Select and copy"].includes(label), label);
    });
  });

  describe("account and area navigation", () => {
    test("a Sheets-only server can restore account lookup without changing Sheets or installing Mail", async () => {
      await visit("sheets", { overview: true });
      await ev("document.querySelector('button[aria-controls=areas-0]').click()");
      const lookup = `document.querySelector('input[data-fk$="|t:list_accounts"]')`;
      const read = "__t.sw('tables','Read')";
      assert.deepEqual(await ev("[...document.querySelectorAll('[data-area]')].map(b => b.dataset.area)"), ["sheets"]);
      assert.deepEqual(await ev(`[${read}?.checked, ${lookup}?.checked, __t.sw('tables','Sheets').checked]`), [false, false, true]);
      await ev(`window.__before = ${read}; __before.click()`);
      await waitFor(`${read} !== __before && ${read}?.checked`, "Read saved");
      assert.equal(await ev(`${lookup}.checked`), false);
      await ev("document.getElementById('account-view').click(); document.querySelector('button[aria-controls=tools-0]').click()");
      assert.deepEqual(await ev(`[${read}.checked, ${lookup}.checked, ${lookup}.getClientRects().length > 0]`), [true, false, true]);
      await ev(`window.__before = ${lookup}; __before.click()`);
      await waitFor(`${lookup} !== __before && ${lookup}?.checked`, "account lookup saved");
      assert.deepEqual(requests.map(r => r.body), [{ group: "read", on: true }, { tool: "list_accounts", on: true }]);
      await ev("document.getElementById('account-view').click()");
      assert.deepEqual(await ev(`[${read}.checked, ${lookup}.checked, __t.sw('tables','Sheets').checked]`), [true, true, true]);
      assert.equal(await ev(`document.querySelectorAll('input[data-fk$="|t:list_accounts"]').length`), 1);
    });

    test("the focused skip link is above the sticky header", async () => {
      await visit("three", { overview: true });
      for (const type of ["keyDown", "keyUp"]) await send("Input.dispatchKeyEvent", { type, key: "Tab", code: "Tab", windowsVirtualKeyCode: 9 });
      await waitFor(`(() => {
        const link = document.querySelector('.skip');
        const r = link.getBoundingClientRect();
        return document.activeElement === link && document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2) === link;
      })()`, "visible keyboard focus on the skip link");
    });

    test("comparison keeps the address clear of switches and the short name visible while scrolling", async () => {
      for (const width of [768, 1024, 1440]) {
        await visit("twelve", { width });
        const result = await ev(`(() => {
          const wrap = document.querySelector('.board-wrap');
          const rows = [...document.querySelectorAll('tr.main')];
          const readable = rows.every(row => {
            const account = row.querySelector('.acct').getBoundingClientRect();
            const address = row.querySelector('.address').getBoundingClientRect();
            const first = row.querySelector('.sw').getBoundingClientRect();
            return account.width >= 240 && address.right <= first.left;
          });
          const alias = rows[0].querySelector('.berth-input');
          wrap.scrollLeft = wrap.scrollWidth;
          return { readable, scrolled: wrap.scrollLeft > 0, visible: alias.getBoundingClientRect().left >= wrap.getBoundingClientRect().left };
        })()`);
        assert.deepEqual(result, { readable: true, scrolled: true, visible: true }, "comparison at " + width);
      }
    });

    test("area controls stay inside the board at 320px with larger text", async () => {
      await visit("three", { overview: true, width: 320, height: 740 });
      await ev("document.querySelector('input[name=pref-text][value=\"2\"]').click()");
      try {
        await ev("document.querySelector('button[aria-controls=areas-0]').click()");
        for (const area of ["mail", "contacts", "calendar"]) {
          await ev(`document.querySelector('[data-area=${area}]').click()`);
          const sizing = await ev(`(() => {
            const wrap = document.querySelector('.board-wrap');
            return [wrap.scrollWidth, wrap.clientWidth];
          })()`);
          assert.equal(sizing[0], sizing[1], area + " must fit without sideways scrolling");
        }
      } finally {
        await ev("document.querySelector('input[name=pref-text][value=\"0\"]').click()");
      }
    });

    test("provider-specific permissions appear only for matching accounts in both views", async () => {
      await visit("providers", { overview: true });
      for (const [index, provider] of ["google", "microsoft", "zoho"].entries()) {
        await ev(`document.querySelector('button[aria-controls=areas-${index}]').click(); document.querySelector('#areas-${index} [data-area=calendar]').click()`);
        const names = await ev(`[...document.querySelectorAll('#areas-${index} .perm-name')].map(n => n.textContent)`);
        assert.deepEqual(names, provider === "zoho" ? ["Calendar", "Zoho event creation"] : ["Calendar"], provider);
      }
      await ev("document.getElementById('account-view').click()");
      const matching = await ev(`__t.rows().filter(row => row.querySelector('.perms-row').textContent.includes("Zoho event creation")).map(__t.alias)`);
      assert.deepEqual(matching, ["zoho"]);
    });

    test("opens only the selected account and area, retains selection and focus after saving", async () => {
      await visit("three", { overview: true });
      assert.equal(await ev("document.querySelectorAll('.c-sw').length"), 0);
      await ev("document.querySelector('button[aria-controls=areas-0]').click()");
      assert.equal(await ev("document.querySelectorAll('.area-picker').length"), 1);
      await ev("document.querySelector('[data-area=calendar]').click()");
      assert.equal(await ev("document.querySelector('.area-detail h3').textContent"), "Calendar for personal");
      assert.equal(await ev("document.querySelectorAll('.area-detail .perm-allow').length"), 1);
      assert.match(await ev("document.querySelector('.area-detail .perm-allow').href"), /services=calendar/);
      assert.equal(await ev("!!document.querySelector('.area-detail input[data-fk$=\"|t:search\"]')"), false);
      await ev("document.querySelector('[data-area=mail]').click()");
      await ev("window.__old = __t.sw('personal', 'Read'); __old.focus(); __old.click()");
      await waitFor("__t.sw('personal','Read') && __t.sw('personal','Read') !== __old && !__t.sw('personal','Read').checked", "saved read switch");
      assert.equal(await ev("document.activeElement === __t.sw('personal', 'Read')"), true);
      assert.equal(requests.at(-1).alias, "personal");
      assert.deepEqual(requests.at(-1).body, { group: "read", on: false });
      await ev("document.querySelector('#account-view').click()");
      assert.equal(await ev("document.querySelectorAll('.area-picker').length"), 0);
      assert.equal(await ev("__t.sw('personal','Read').checked"), false);
    });

    test("fits the area controls on a phone and disables unavailable Chat", async () => {
      await visit("chat", { overview: true, width: 390, height: 844 });
      await ev("document.querySelector('button[aria-controls=areas-0]').click()");
      assert.equal(await ev("document.querySelector('[data-area=chat]').disabled"), true);
      await ev("document.querySelector('[data-area=tasks]').click()");
      assert.equal(await ev("document.documentElement.scrollWidth <= innerWidth && document.querySelector('.area-browser').getBoundingClientRect().right <= innerWidth"), true);
      assert.equal(await ev("document.querySelector('.area-picker button[aria-pressed=true]').dataset.area"), "tasks");
      await ev("document.querySelector('button[aria-controls=areas-0]').click()");
      assert.equal(await ev("document.querySelector('#areas-0').hidden"), true);
    });
  });

  describe("switches", () => {
    test("disables unavailable Chat controls for the affected account only", async () => {
      await visit("chat");
      for (const [alias, disabled] of [["personal", true], ["studio", false]]) {
        assert.equal(await ev(`__t.sw('${alias}', 'Chat send').disabled`), disabled);
        assert.equal(await ev(`__t.row('${alias}').querySelector('input[data-fk$="|t:send_chat_message"]').disabled`), disabled);
      }
    });

    test("turning a switch off and on sends the request and the page shows the result", async () => {
      await visit("three");
      const sub = (await ev("fetch('/api/state').then((r) => r.json())")).accounts[1].sub;

      await ev(`window.__old = __t.sw('studio', 'Send'); __old.click()`);
      await waitUntil(() => requests.find((r) => r.method === "POST" && r.path === `/api/accounts/${sub}/switch`), "switch request");
      assert.deepEqual(requests.at(-1).body, { group: "send", on: false });
      await waitFor(`__t.sw('studio', 'Send') !== __old && __t.sw('studio', 'Send').checked === false`, "re-rendered switch off");

      requests.length = 0;
      await ev(`window.__old = __t.sw('studio', 'Send'); __old.click()`);
      await waitUntil(() => requests.length === 1, "second switch request");
      assert.deepEqual(requests[0].body, { group: "send", on: true });
      await waitFor(`__t.sw('studio', 'Send') !== __old && __t.sw('studio', 'Send').checked === true`, "re-rendered switch on");
      assert.equal(await ev("document.getElementById('notice').hidden"), true);
    });

    test("the file groups get switches with hints, and Share is off and drawn as careful", async () => {
      await visit("three");
      const r = await ev(`JSON.stringify({
        switches: __t.info().map((x) => [x.switches.files, x.switches.file_changes ?? x.switches['file changes'], x.switches.share]),
        careful: ['Share', 'Send', 'Settings', 'Files', 'File changes'].map((l) => __t.sw('personal', l).closest('label').classList.contains('careful')),
        hint: __t.sw('personal', 'Share').getAttribute('aria-describedby') && document.getElementById(__t.sw('personal', 'Share').getAttribute('aria-describedby')).textContent,
        hot: [...document.querySelectorAll('thead th.hot')].map((t) => t.textContent),
      })`).then(JSON.parse);
      assert.deepEqual(r.switches, [[true, true, false], [true, true, false], [true, true, false]]);
      assert.deepEqual(r.careful, [true, true, true, false, false]);
      assert.match(r.hint, /Share files/);
      assert.deepEqual(r.hot, ["Send", "Settings", "Calendar changes", "Invites", "Share", "Delete contacts", "Delete tasks"]);
    });

    test("a switch that is off in the stub can be turned on", async () => {
      await visit("three");
      await ev(`window.__old = __t.sw('personal', 'Settings'); __old.click()`);
      await waitUntil(() => requests.length === 1, "request");
      assert.deepEqual(requests[0].body, { group: "settings", on: true });
      assert.equal(requests[0].alias, "personal");
      await waitFor(`__t.sw('personal', 'Settings') !== __old && __t.sw('personal', 'Settings').checked`, "re-rendered switch on");
    });
  });

  describe("short name", () => {
    const type = (alias, value) => ev(`(() => { const i = __t.row('${alias}').querySelector('.berth-input'); i.focus(); i.value = ${JSON.stringify(value)}; i.dispatchEvent(new Event('input', { bubbles: true })); })()`);

    test("a new short name is saved and shown", async () => {
      await visit("three");
      assert.equal(await ev("__t.row('personal').querySelector('button.save').hidden"), true);
      await type("personal", "home");
      assert.equal(await ev("__t.row('personal').querySelector('button.save').hidden"), false);
      await ev("__t.row('personal').querySelector('button.save').click()");
      await waitUntil(() => requests.length === 1, "alias request");
      assert.equal(requests[0].method, "POST");
      assert.match(requests[0].path, /\/alias$/);
      assert.deepEqual(requests[0].body, { alias: "home" });
      await waitFor("!!__t.row('home') && !__t.row('personal') && __t.row('home').querySelector('button.save').hidden", "renamed row");
      assert.equal((await info()).find((r) => r.alias === "home").address, "morgan.reyes@example.test");
    });

    test("Enter saves too", async () => {
      await visit("three");
      await type("work", "office");
      await ev("__t.row('work').querySelector('.berth-input').dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }))");
      await waitUntil(() => requests.length === 1, "alias request");
      assert.deepEqual(requests[0].body, { alias: "office" });
      await waitFor("!!__t.row('office')", "renamed row");
    });

    test("an invalid short name shows an error and keeps what was typed", async () => {
      await visit("three");
      await type("personal", "not valid!");
      await ev("__t.row('personal').querySelector('button.save').click()");
      await waitFor("__t.msg('personal').cls.includes('bad') && __t.msg('personal').text !== ''", "error message");
      const r = await ev(`JSON.stringify({ msg: __t.msg('personal').text, invalid: __t.row('personal').querySelector('.berth-input').getAttribute('aria-invalid'), value: __t.row('personal').querySelector('.berth-input').value })`).then(JSON.parse);
      assert.match(r.msg, /Alias must be/);
      assert.equal(r.invalid, "true");
      assert.equal(r.value, "not valid!");
      assert.deepEqual(requests[0].body, { alias: "not valid!" });
    });

    test("a short name that is already used shows an error", async () => {
      await visit("three");
      await type("personal", "work");
      await ev("__t.row('personal').querySelector('button.save').click()");
      await waitFor("__t.msg('personal').cls.includes('bad')", "error message");
      assert.match(await ev("__t.msg('personal').text"), /already used/);
    });
  });

  describe("check", () => {
    test("a working account shows the result inline", async () => {
      await visit("three");
      await ev("__t.row('personal').querySelector('button[data-fk$=\"|check\"]').click()");
      await waitFor("/^Working, checked just now$/.test(__t.msg('personal').text)", "check result");
      assert.match(await ev("__t.msg('personal').cls"), /good/);
      assert.equal(requests[0].method, "POST");
      assert.match(requests[0].path, /\/check$/);
      assert.equal(await ev("__t.row('personal').querySelector('button[data-fk$=\"|check\"]').textContent"), "Check personal");
    });

    test("an account that cannot be reached shows the error inline", async () => {
      await visit("twelve");
      await ev("__t.row('flaky').querySelector('button[data-fk$=\"|check\"]').click()");
      await waitFor("__t.msg('flaky').text === 'Could not reach Google'", "check error");
      assert.match(await ev("__t.msg('flaky').cls"), /bad/);
    });

    test("an account that recovers is re-rendered as working", async () => {
      await visit("twelve");
      assert.equal((await info()).find((r) => r.alias === "support").status, "Sign in again");
      await ev("__t.row('support').querySelector('button[data-fk$=\"|check\"]').click()");
      await waitFor("(() => { const r = __t.row('support'); return r && r.querySelector('.lamp').textContent === 'Working'; })()", "status change");
      await waitFor("/checked just now/.test(__t.msg('support').text)", "message after re-render");
    });
  });

  describe("remove", () => {
    const clickRemove = (alias) => ev(`setTimeout(() => __t.row('${alias}').querySelector('button.danger').click(), 0)`);

    test("asks first, and deletes only after the owner agrees", async () => {
      await visit("three");

      dialogAnswer = false;
      await clickRemove("work");
      await waitUntil(() => dialogs.length === 1, "confirmation dialog");
      assert.match(dialogs[0], /m\.reyes@northwind\.example\.test/);
      await settle();
      assert.deepEqual(requests, []);
      assert.equal((await info()).length, 3);

      dialogAnswer = true;
      await clickRemove("work");
      await waitUntil(() => dialogs.length === 2, "second confirmation dialog");
      await waitUntil(() => requests.find((r) => r.method === "DELETE"), "delete request");
      assert.equal(requests[0].alias, "work");
      await waitFor("document.querySelectorAll('tbody.berth').length === 2", "row removed");
      assert.deepEqual((await info()).map((r) => r.alias), ["personal", "studio"]);
      assert.equal(await ev("document.getElementById('tally').textContent"), "2 linked, 1 needs attention");
    });

    test("warns when Google did not confirm the revoke", async () => {
      await visit("twelve");
      dialogAnswer = true;
      await clickRemove("stubborn");
      await waitFor("document.getElementById('notice').hidden === false", "notice");
      assert.match(await ev("document.getElementById('notice').textContent"), /Google did not confirm the revoke/);
      assert.equal((await info()).length, 11);
    });
  });

  describe("webhooks", () => {
    const items = () => ev("JSON.stringify([...document.querySelectorAll('[aria-labelledby=webhooks-h] li')].map((li) => li.innerText))").then(JSON.parse);

    test("lists what each one watches, where it sends and its state, and removes one after asking", async () => {
      await visit("three");
      const [mail, calendar] = await items();
      assert.match(mail, /New mail, work \(m\.reyes@northwind\.example\.test\)/);
      assert.match(mail, /Only mail from "bank"/);
      assert.match(mail, /Sends to hooks\.example\.test/);
      assert.match(mail, /Does not expire/);
      assert.match(mail, /Active\s+Last error: the receiver refused a message/);
      assert.match(calendar, /Calendar changes, personal/);
      assert.match(calendar, /Expires .*2026/);
      assert.match(calendar, /Paused: Calendar is not enabled on this server\./);

      const remove = () => ev(`setTimeout(() => document.querySelector('${fkSel("sub_00000000000000000000000a|remove")}').click(), 0)`);
      dialogAnswer = false;
      await remove();
      await waitUntil(() => dialogs.length === 1, "confirmation dialog");
      assert.match(dialogs[0], /hooks\.example\.test/);
      await settle();
      assert.deepEqual(requests, []);
      dialogAnswer = true;
      await remove();
      await waitFor("document.querySelectorAll('[aria-labelledby=webhooks-h] li').length === 2", "webhook removed");
      assert.deepEqual(requests, [{ method: "DELETE", path: "/api/webhooks/sub_00000000000000000000000a" }]);
    });

    test("every Remove button stays on screen beside a 200-character filter, and the list is absent when there are none", async () => {
      for (const width of [1280, 390, 320]) {
        await visit("three", { width, height: 800 });
        const m = await ev("JSON.stringify({ sw: document.documentElement.scrollWidth, iw: innerWidth, right: [...document.querySelectorAll('[aria-labelledby=webhooks-h] li button')].map((b) => b.getBoundingClientRect().right) })").then(JSON.parse);
        assert.ok(m.sw <= width && m.iw === width, `page is ${m.sw}px wide in a ${width}px viewport (innerWidth ${m.iw})`);
        assert.equal(m.right.length, 3);
        assert.ok(m.right.every((x) => x <= width), `Remove buttons end at ${m.right.join(", ")} in a ${width}px viewport`);
      }
      await visit("twelve");
      assert.equal(await ev("!!document.getElementById('webhooks-h')"), false);
    });
  });

  describe("first-run setup", () => {
    const VALID = { ownerEmail: "owner@example.test", clientId: "123456789-fakeclientid.apps.googleusercontent.com", clientSecret: "fake-client-secret-0001", code: STUB_SETUP_CODE };
    const fill = (values) =>
      ev(`(() => { const v = ${JSON.stringify(values)}; for (const [k, x] of Object.entries(v)) { const i = document.getElementById('setup-' + k); i.value = x; i.dispatchEvent(new Event('input', { bubbles: true })); } document.querySelector('.setup-form button[type="submit"]').click(); })()`);
    const fieldError = (name) => ev(`JSON.stringify({ text: document.getElementById('setup-${name}-error').textContent, hidden: document.getElementById('setup-${name}-error').hidden, invalid: document.getElementById('setup-${name}').getAttribute('aria-invalid') })`).then(JSON.parse);
    const fits = async () => {
      const m = await ev("JSON.stringify({ sw: document.documentElement.scrollWidth, iw: innerWidth })").then(JSON.parse);
      assert.ok(m.sw <= m.iw, `page is ${m.sw}px wide in a ${m.iw}px viewport`);
    };

    test("shows the steps with the server's values in copy fields, and the form", async () => {
      await visit("setup");
      const r = await ev(`JSON.stringify({
        title: document.getElementById('title').textContent,
        steps: document.querySelectorAll('ol.steps > li').length,
        codes: [...document.querySelectorAll('ol.steps .copy code')].map((c) => c.textContent),
        copies: [...document.querySelectorAll('ol.steps .copy button')].map((b) => b.getAttribute('aria-label')),
        labels: [...document.querySelectorAll('.setup-form input')].map((i) => [i.type, document.querySelector('label[for="' + i.id + '"]')?.textContent]),
        submit: document.querySelector('.setup-form button[type="submit"]')?.textContent,
        signin: !!document.querySelector('a[href="/login"]'),
        text: document.getElementById('app').innerText,
      })`).then(JSON.parse);
      assert.equal(r.title, "Finish setup");
      assert.equal(r.steps, 6);
      assert.deepEqual(r.codes, [
        base,
        `${base}/privacy`,
        "127.0.0.1",
        "openid, email, https://www.googleapis.com/auth/gmail.readonly, https://www.googleapis.com/auth/gmail.modify, https://www.googleapis.com/auth/gmail.compose",
        "https://www.googleapis.com/auth/gmail.settings.basic, https://www.googleapis.com/auth/calendar.readonly, https://www.googleapis.com/auth/calendar.events, https://www.googleapis.com/auth/drive, https://www.googleapis.com/auth/contacts, https://www.googleapis.com/auth/contacts.other.readonly, https://www.googleapis.com/auth/tasks",
        `${base}/login/callback`,
        `${base}/google/callback`,
      ]);
      assert.equal(r.copies.length, r.codes.length);
      assert.ok(r.copies.every((l) => /^Copy /.test(l)));
      assert.deepEqual(r.labels, [["text", "Owner Google address"], ["text", "Client ID"], ["password", "Client secret"], ["password", "Setup code"]]);
      assert.equal(r.submit, "Save and continue");
      assert.equal(r.signin, false);
      assert.match(r.text, /about 20 minutes/);
      assert.match(r.text, /In production/);
      assert.match(r.text, /7 days/);
      assert.match(r.text, /The setup code you chose when you deployed/);
      assert.doesNotMatch(r.text, /[–—!]|claude|anthropic|openai|chatgpt|gemini|copilot/i);
    });

    test("a copy button in the steps gives feedback", async () => {
      await visit("setup");
      await ev(`document.querySelector('button[aria-label="Copy privacy policy link"]').click()`);
      const label = await waitFor(`(() => { const t = document.querySelector('button[aria-label="Copy privacy policy link"]').textContent; return t !== 'Copy' ? t : false; })()`, "copy feedback");
      assert.ok(["Copied", "Select and copy"].includes(label), label);
    });

    test("empty fields are flagged without sending anything", async () => {
      await visit("setup");
      await fill({});
      for (const name of ["ownerEmail", "clientId", "clientSecret", "code"]) {
        assert.deepEqual(await fieldError(name), { text: "Fill in this field.", hidden: false, invalid: "true" }, name);
      }
      assert.equal(await ev("document.activeElement.id"), "setup-ownerEmail");
      await settle();
      assert.deepEqual(requests, []);
    });

    const fieldCases = [
      ["code", { code: "not-the-code-0001" }, /setup code is not right/],
      ["ownerEmail", { ownerEmail: "not an address" }, /Google addresses/],
      ["clientId", { clientId: "fake-client-id" }, /client ID/],
      ["clientSecret", { clientSecret: "short" }, /client secret/],
    ];
    for (const [name, patch, message] of fieldCases) {
      test(`shows the ${name} error inline next to its field`, async () => {
        await visit("setup");
        await fill({ ...VALID, ...patch });
        await waitFor(`!document.getElementById('setup-${name}-error').hidden`, `${name} error`);
        const e = await fieldError(name);
        assert.match(e.text, message);
        assert.equal(e.invalid, "true");
        assert.equal(await ev("document.activeElement.id"), `setup-${name}`);
        await waitFor(`document.getElementById('sr').textContent === ${JSON.stringify(e.text)}`, "announcement");
        const others = ["ownerEmail", "clientId", "clientSecret", "code"].filter((n) => n !== name);
        for (const o of others) assert.equal((await fieldError(o)).hidden, true, o);
        assert.equal(requests.at(-1).path, "/api/setup");
      });
    }

    test("shows too many attempts and sign-in required above the button", async () => {
      await visit("setup");
      await fill({ ...VALID, code: STUB_TOO_MANY });
      await waitFor("!document.querySelector('.form-error').hidden", "too-many message");
      assert.match(await ev("document.querySelector('.form-error').textContent"), /Too many wrong setup codes/);
      await fill({ ...VALID, code: STUB_SIGN_IN });
      await waitFor("/Sign in as the owner/.test(document.querySelector('.form-error').textContent)", "sign-in message");
      assert.equal(await ev("document.querySelector('.form-error a[href=\"/login\"]')?.textContent"), "Sign in");
      await fits();
    });

    test("a good save reloads into the sign-in view", async () => {
      await visit("setup");
      await fill(VALID);
      await waitFor("!!document.querySelector('#app a.button[href=\"/login\"]')", "sign-in view");
      assert.equal(await ev("!!document.querySelector('.setup-form')"), false);
      assert.match(await ev("document.getElementById('notice').textContent"), /Setup saved/);
      assert.deepEqual(requests.at(-1).body, VALID);
    });

    test("fits a phone screen, with and without errors showing", async () => {
      await visit("setup", { width: 390, height: 844 });
      await fits();
      await fill({ ...VALID, clientSecret: "short" });
      await waitFor("!document.getElementById('setup-clientSecret-error').hidden", "error");
      await fits();
      await visit("setupshort", { width: 390, height: 844 });
      await fits();
    });

    test("uses the dark palette for the form in dark mode", async () => {
      await send("Emulation.setEmulatedMedia", { features: [{ name: "prefers-color-scheme", value: "dark" }] });
      try {
        await visit("setup");
        const bg = await ev("getComputedStyle(document.getElementById('setup-code')).backgroundColor");
        const [r, g, b] = bg.match(/[\d.]+/g).map(Number);
        assert.ok(0.2126 * r + 0.7152 * g + 0.0722 * b < 60, `expected a dark field background, got ${bg}`);
      } finally {
        await send("Emulation.setEmulatedMedia", { features: [] });
      }
    });

    test("a setup code under 12 characters shows how to fix it instead of the form", async () => {
      await visit("setupshort");
      const r = await ev(`JSON.stringify({ form: !!document.querySelector('.setup-form'), alert: document.querySelector('.errorblock[role="alert"]')?.textContent, signin: !!document.querySelector('a[href="/login"]') })`).then(JSON.parse);
      assert.equal(r.form, false);
      assert.match(r.alert, /at least 12 characters/);
      assert.match(r.alert, /Variables and Secrets/);
      assert.equal(r.signin, false);
    });
  });

  describe("Microsoft accounts", () => {
    const fillMs = (values) =>
      ev(`(() => { const v = ${JSON.stringify(values)}; for (const [k, x] of Object.entries(v)) { const i = document.getElementById('ms-' + k); i.value = x; i.dispatchEvent(new Event('input', { bubbles: true })); } document.querySelector('#ms-clientId').form.querySelector('button[type="submit"]').click(); })()`);

    test("before the app is saved, shows the Entra steps with the redirect URI and the form", async () => {
      await visit("zero");
      await startWizard("microsoft");
      await waitFor("document.getElementById('wiz-h')?.textContent === 'Set up Microsoft once'", "the Microsoft setup step");
      const r = await walkSetup();
      assert.ok(r.codes.some((c) => c.endsWith("/microsoft/callback")), r.codes.join(" | "));
      assert.ok(r.codes.some((c) => c.includes("offline_access") && c.includes("Mail.Send")));
      assert.ok(r.codes.includes("MailboxSettings.ReadWrite"));
      assert.equal(await ev("!!document.querySelector('#app a.button[href=\"/microsoft/start\"]')"), false);
      assert.equal(await ev("!!document.getElementById('ms-clientId') && document.getElementById('ms-clientSecret').type"), "password");
      assert.deepEqual(await problems("zero"), []);
    });

    test("a wrong client ID is flagged on its field; a good one moves on to the access step", async () => {
      await visit("zero");
      await startWizard("microsoft");
      await walkSetup();
      await fillMs({ clientId: "not-a-guid", clientSecret: "fake-secret-value-0001" });
      await waitFor("document.getElementById('ms-clientId-error').hidden === false", "client id error");
      assert.match(await ev("document.getElementById('ms-clientId-error').textContent"), /client\) ID/);
      assert.equal(await ev("document.getElementById('ms-clientId').getAttribute('aria-invalid')"), "true");
      await fillMs({ clientId: "11111111-2222-3333-4444-555555555555", clientSecret: "fake-secret-value-0001" });
      await waitFor("document.getElementById('wiz-h')?.textContent === 'What may Postie use for this Microsoft account?'", "the access step");
      await waitFor("/Microsoft app saved/.test(document.getElementById('sr').textContent)", "the saved announcement");
      assert.equal(await signinHref(), "/microsoft/start");
      assert.ok(!requests.some((r) => JSON.stringify(r).includes("fake-secret-value-0001")), "stub never records the secret");
    });

    test("the page warns before the app secret expires and after, and otherwise says nothing", async () => {
      const shown = () => ev("JSON.stringify([document.getElementById('ms-secret')?.textContent, document.getElementById('ms-secret')?.className])").then(JSON.parse);
      await visit("expiring", { width: 390, height: 844 });
      let [text, cls] = await shown();
      assert.match(text, /app secret expires on 2027-01-20/);
      assert.match(cls, /\bwarn\b/);
      assert.ok(await ev("document.documentElement.scrollWidth <= innerWidth"), "fits a narrow screen");
      await visit("expired");
      [text, cls] = await shown();
      assert.match(text, /app secret expired on 2027-01-20/);
      assert.match(cls, /\berror\b/);
      assert.deepEqual(await problems("expired"), []);
      await visit("three");
      assert.deepEqual(await shown(), [null, null]);
    });

    test("saving a new secret clears the warning and the failed check, and the accounts stay", async () => {
      await visit("expired");
      await ev("[...__t.row('outlook').querySelectorAll('button')].find((b) => b.textContent.startsWith('Check')).click()");
      await waitFor("/app secret/.test(__t.msg('outlook').text)", "the failed check");
      await fillMs({ clientId: "11111111-2222-3333-4444-555555555555", clientSecret: "fake-secret-value-0001", secretExpires: "2099-12-31" });
      await waitFor("/Microsoft app saved/.test(document.getElementById('notice').textContent)", "the saved notice");
      assert.deepEqual(requests.at(-1), { method: "POST", path: "/api/microsoft", body: { clientId: "11111111-2222-3333-4444-555555555555", secretExpires: "2099-12-31" } });
      assert.equal(await ev("!!document.getElementById('ms-secret')"), false);
      assert.equal(await ev("__t.msg('outlook').text"), "");
      assert.deepEqual((await info()).map((r) => r.alias), ["outlook"]);
    });

    test("the expiry date is optional, and a date that is refused or half typed is flagged on its field", async () => {
      const details = { clientId: "11111111-2222-3333-4444-555555555555", clientSecret: "fake-secret-value-0001" };
      const flagged = "document.getElementById('ms-secretExpires-error').hidden === false && document.getElementById('ms-secretExpires').getAttribute('aria-invalid') === 'true'";
      await visit("three");
      assert.equal(await ev("document.getElementById('ms-secretExpires').required"), false);
      await ev("document.querySelector('#ms-clientId').closest('details').open = true");
      await fillMs({ ...details, secretExpires: "2020-01-31" });
      await waitFor(flagged, "the refused date");
      requests.length = 0;

      await ev("document.getElementById('ms-secretExpires').value = ''; document.getElementById('ms-secretExpires').focus()");
      for (const type of ["keyDown", "keyUp"]) await send("Input.dispatchKeyEvent", { type, key: "1", code: "Digit1", windowsVirtualKeyCode: 49, ...(type === "keyDown" ? { text: "1" } : {}) });
      await waitFor("document.getElementById('ms-secretExpires').validity.badInput", "a half typed date");
      await ev("document.querySelector('#ms-clientId').form.querySelector('button[type=\"submit\"]').click()");
      await waitFor(flagged, "the half typed date");
      assert.deepEqual(requests, []);

      await fillMs({ ...details, secretExpires: "" });
      await waitFor("/Microsoft app saved/.test(document.getElementById('notice').textContent)", "the saved notice");
      assert.equal(requests.at(-1).body.secretExpires, "");
    });

    test("an added Microsoft account shows a Microsoft tag and removing it says how to finish at Microsoft", async () => {
      await visit("three");
      await send("Page.navigate", { url: `${base}/microsoft/start` });
      await waitFor("location.pathname === '/' && !!document.querySelector('.provider-tag')", "Microsoft row");
      await ev(PAGE_HELPERS);
      const row = await info();
      assert.deepEqual(row.map((r) => r.alias), ["personal", "studio", "work", "outlook-1"]);
      assert.equal(row[3].isDefault, false);
      assert.equal(await ev("__t.row('outlook-1').querySelector('.provider-tag').textContent"), "Microsoft");
      assert.equal(await ev("__t.row('outlook-1').querySelector('.provider-tag img').getAttribute('src')"), "/icons/microsoft.svg");
      dialogAnswer = true;
      await ev("setTimeout(() => __t.row('outlook-1').querySelector('button.danger').click(), 0)");
      await waitFor("document.getElementById('notice').hidden === false", "notice");
      assert.match(dialogs.at(-1), /Remove outlook-1@contoso\.example\.test from this server/);
      assert.match(await ev("document.getElementById('notice').textContent"), /account\.microsoft\.com\/privacy\/app-access/);
    });
  });

  describe("Zoho accounts", () => {
    const fillZoho = (values) =>
      ev(`(() => { const v = ${JSON.stringify(values)}; for (const [k, x] of Object.entries(v)) { const i = document.getElementById('zoho-' + k); i.value = x; i.dispatchEvent(new Event('input', { bubbles: true })); } document.querySelector('#zoho-clientId').form.querySelector('button[type="submit"]').click(); })()`);

    test("before the client is saved, shows the API Console steps with homepage, redirect URI, scopes and the form", async () => {
      await visit("zero");
      await startWizard("zoho");
      await waitFor("document.getElementById('wiz-h')?.textContent === 'Set up Zoho once'", "the Zoho setup step");
      const r = await walkSetup();
      assert.ok(r.codes.some((c) => c.endsWith("/zoho/callback")), r.codes.join(" | "));
      assert.ok(r.codes.some((c) => c.startsWith("http://127.0.0.1")), "homepage URL is shown");
      assert.ok(r.codes.some((c) => c.includes("ZohoMail.messages.READ") && c.includes("ZohoMail.messages.DELETE")));
      assert.match(r.text, /Server-based Applications/);
      assert.match(r.text, /same OAuth credentials for all data centers/);
      assert.equal(await ev("!!document.querySelector('#app a.button[href=\"/zoho/start\"]')"), false);
      assert.equal(await ev("document.querySelectorAll('.wizard input[type=\"checkbox\"]').length"), 0);
      assert.equal(await ev("!!document.getElementById('zoho-clientId') && document.getElementById('zoho-clientSecret').type"), "password");
      assert.deepEqual(await problems("zero"), []);
    });

    test("a wrong client ID is flagged on its field; a good one moves on to an access step without tick boxes", async () => {
      await visit("zero");
      await startWizard("zoho");
      await walkSetup();
      await fillZoho({ clientId: "not-a-zoho-id", clientSecret: "fake-secret-value-0002" });
      await waitFor("document.getElementById('zoho-clientId-error').hidden === false", "client id error");
      assert.equal(await ev("document.getElementById('zoho-clientId').getAttribute('aria-invalid')"), "true");
      await fillZoho({ clientId: "1000.FAKECLIENTID0000000000001", clientSecret: "fake-secret-value-0002" });
      await waitFor("document.getElementById('wiz-h')?.textContent === 'What Postie gets for this Zoho account'", "the access step");
      await waitFor("/Zoho app saved/.test(document.getElementById('sr').textContent)", "the saved announcement");
      assert.equal(await ev("document.querySelectorAll('.wizard input[type=\"checkbox\"]').length"), 0);
      assert.match(await ev("document.querySelector('.wizard').textContent"), /After linking.*Allow for Calendar, Contacts where the region offers them/);
      assert.equal(await signinHref(), "/zoho/start");
      assert.ok(!requests.some((r) => JSON.stringify(r).includes("fake-secret-value-0002")), "stub never records the secret");
    });

    test("an added Zoho account shows unavailable areas and removal is confirmed", async () => {
      await visit("three");
      await send("Page.navigate", { url: `${base}/zoho/start?region=unsupported` });
      await waitFor("location.pathname === '/' && [...document.querySelectorAll('tbody.berth')].length === 4", "Zoho row");
      await ev(PAGE_HELPERS);
      assert.equal(await ev("__t.row('zoho-1').querySelector('.provider-tag').textContent"), "Zoho");
      assert.equal(await ev("__t.row('zoho-1').querySelector('.provider-tag img').getAttribute('src')"), "/icons/zoho.svg");
      const names = await ev("JSON.stringify([...__t.row('zoho-1').querySelector('.perms-row').querySelectorAll('.perms li .perm-name')].map((n) => n.textContent))").then(JSON.parse);
      assert.deepEqual(names, ["Mail", "Mail settings", "Calendar", "Files", "Contacts", "Tasks"]);
      assert.equal(await ev("[...__t.row('zoho-1').querySelectorAll('.perms-row .perm-state')].filter((n) => n.textContent === 'Unavailable').length"), 5);
      assert.equal(await ev("__t.sw('zoho-1', 'Calendar').disabled"), true);
      assert.equal(await ev("__t.sw('zoho-1', 'Read').disabled"), false);
      dialogAnswer = true;
      await ev("setTimeout(() => __t.row('zoho-1').querySelector('button.danger').click(), 0)");
      await waitFor("__t.row('zoho-1') == null", "row removed");
      assert.match(dialogs.at(-1), /Remove zoho-1@zoho\.example\.test and revoke its access at Zoho/);
    });

    test("supported Zoho accounts can allow read services without offering edits", async () => {
      await visit("three", { overview: true });
      await send("Page.navigate", { url: `${base}/zoho/start` });
      await waitFor("location.pathname === '/' && document.querySelectorAll('tbody.berth').length === 4", "Zoho row");
      await ev(PAGE_HELPERS);
      const before = (await ev("fetch('/api/state').then((r) => r.json())")).accounts.find((a) => a.alias === "zoho-1");
      assert.equal(before.areas.find((a) => a.id === "calendar").state, "needs_permission");
      assert.equal(before.areas.find((a) => a.id === "contacts").state, "needs_permission");
      assert.deepEqual(starts.at(-1), { path: "/zoho/start", services: [], account: null });
      await ev("document.querySelectorAll('tbody.berth')[3].querySelector('button[aria-controls^=areas-]').click()");
      for (const [area, expected] of [["calendar", ["list_calendars", "list_events", "get_event"]], ["contacts", ["search_contacts", "get_contact", "list_contact_groups"]]]) {
        await ev(`document.querySelectorAll('tbody.berth')[3].querySelector('[data-area=${area}]').click()`);
        const detail = await ev("JSON.stringify({ text: document.querySelectorAll('tbody.berth')[3].querySelector('.area-detail').textContent, names: [...document.querySelectorAll('tbody.berth')[3].querySelectorAll('.area-detail .tool-name')].map((x) => x.textContent), href: document.querySelectorAll('tbody.berth')[3].querySelector('.area-detail .perm-allow').getAttribute('href') })").then(JSON.parse);
        assert.deepEqual(detail.names, expected);
        assert.equal(detail.href, `/zoho/start?account=${before.sub}&services=${area}`);
        assert.doesNotMatch(detail.text, /Calendar changes|Contact changes|Delete contacts|Invites/);
        await send("Page.navigate", { url: `${base}${detail.href}` });
        await waitFor("location.pathname === '/' && document.querySelectorAll('tbody.berth').length === 4", "Zoho service allowed");
        await ev(PAGE_HELPERS);
        const after = (await ev("fetch('/api/state').then((r) => r.json())")).accounts.find((a) => a.alias === "zoho-1");
        assert.equal(after.areas.find((a) => a.id === area).state, "on");
        assert.deepEqual(starts.at(-1), { path: "/zoho/start", services: [area], account: before.sub });
        await ev("document.querySelectorAll('tbody.berth')[3].querySelector('button[aria-controls^=areas-]').click()");
      }
    });
  });

  describe("services and permissions", () => {
    // One entry per permission in the account's panel: its name, and either "Allowed" or the Allow link's address.
    const perms = (alias) =>
      ev(`JSON.stringify((() => {
        const row = __t.row(${JSON.stringify(alias)}).querySelector('.perms-row');
        return [...row.querySelectorAll('.perms li')].map((li) => ({ name: li.querySelector('.perm-name').textContent, state: li.querySelector('.perm-state')?.textContent ?? null, allow: li.querySelector('a.perm-allow')?.getAttribute('href') ?? null, allowName: li.querySelector('a.perm-allow')?.textContent ?? null }));
      })())`).then(JSON.parse);
    const openPerms = (alias) => ev(`__t.row(${JSON.stringify(alias)}).querySelector('button[aria-controls^="perms-"]').click()`);
    const subOf = async (alias) => (await ev("fetch('/api/state').then((r) => r.json())")).accounts.find((a) => a.alias === alias).sub;

    const wizTick = (id) => click(`#wiz-svc-${id}`);

    test("each provider lists one tick box per service the server offers, and ticks only change the link", async () => {
      await visit("three");
      await startWizard("google");
      await waitFor("document.getElementById('wiz-h')?.textContent === 'What may Postie use for this Google account?'", "the access step");
      const boxes = await ev(`JSON.stringify([...document.querySelectorAll('.wizard .opt-card:not(.locked)')].map((l) => ({ id: l.querySelector('input').dataset.fk, name: l.querySelector('.opt-name').textContent, hint: l.querySelector('small').textContent, inLabel: l.getAttribute('for') === l.querySelector('input').id, checked: l.querySelector('input').checked })))`).then(JSON.parse);
      assert.deepEqual(boxes.map((b) => [b.id, b.name]), [["wiz-svc:settings", "Mail settings"], ["wiz-svc:calendar", "Calendar"], ["wiz-svc:files", "Files"], ["wiz-svc:contacts", "Contacts"], ["wiz-svc:tasks", "Tasks"]]);
      assert.ok(boxes.every((b) => b.hint.length > 0 && b.inLabel && !b.checked));
      assert.match(await ev("document.querySelector('.opt-card.locked').textContent"), /Mail.*Always included/);
      assert.equal(await signinHref(), "/google/start");
      await click(fkSel("wiz-back"));
      await wizTick("settings");
      assert.equal(await signinHref(), "/google/start?services=settings");
      await click(fkSel("wiz-back"));
      assert.equal(await ev("document.getElementById('wiz-svc-settings').checked"), true, "a tick survives going back");
      await wizTick("calendar");
      assert.equal(await signinHref(), "/google/start?services=settings,calendar");
      await click(fkSel("wiz-back"));
      await wizTick("settings");
      assert.equal(await signinHref(), "/google/start?services=calendar");
      await click(fkSel("wiz-back"));
      await wizTick("calendar");
      assert.equal(await signinHref(), "/google/start");
      await click(fkSel("wiz-back"));
      await click(fkSel("wiz-back"));
      await click(fkSel("wiz-p:microsoft"));
      assert.equal(await ev("[...document.querySelectorAll('.wizard .opt-card input')].filter((i) => i.checked).length"), 0, "ticks do not carry over to another provider");
      assert.deepEqual(await ev("JSON.stringify([...document.querySelectorAll('.wizard .opt-card:not(.locked) input')].map((i) => i.dataset.fk))").then(JSON.parse), ["wiz-svc:settings", "wiz-svc:calendar", "wiz-svc:files", "wiz-svc:contacts", "wiz-svc:tasks"]);
      await wizTick("calendar");
      assert.equal(await signinHref(), "/microsoft/start?services=calendar");
      assert.equal(requests.length + starts.length, 0, "ticking sends nothing");
    });

    test("an account added with a tick shows that service as allowed", async () => {
      await visit("three");
      await startWizard("google");
      await wizTick("calendar");
      const href = await signinHref();
      assert.equal(href, "/google/start?services=calendar");
      await send("Page.navigate", { url: `${base}${href}` });
      await waitFor("location.pathname === '/' && !!document.querySelector('tbody.berth .address') && [...document.querySelectorAll('tbody.berth')].length === 4", "added account row");
      await ev(PAGE_HELPERS);
      assert.deepEqual(starts, [{ path: "/google/start", services: ["calendar"], account: null }]);
      const added = await perms("added-1");
      for (const [name, state] of [["Mail", "Included"], ["Mail settings", null], ["Calendar", "Allowed"], ["Files", null]]) assert.equal(added.find((p) => p.name === name)?.state, state);
    });

    test("the Permissions panel starts closed, opens from a labelled button, and lists Mail then each service", async () => {
      await visit("three");
      const r = await ev(`JSON.stringify((() => {
        const row = __t.row('personal');
        const b = row.querySelector('button[aria-controls^="perms-"]');
        const panel = document.getElementById(b.getAttribute('aria-controls'));
        return { label: b.textContent, expanded: b.getAttribute('aria-expanded'), hidden: panel.hidden, inRow: row.contains(panel), list: panel.querySelector('ul').getAttribute('aria-label'), note: panel.querySelector('.perm-note').textContent };
      })())`).then(JSON.parse);
      assert.equal(r.label, "Permissions for personal");
      assert.equal(r.expanded, "false");
      assert.equal(r.hidden, true);
      assert.equal(r.inRow, true);
      assert.equal(r.list, "Permissions for personal");
      assert.match(r.note, /Switches control access in Postie.*revoke it with the provider/);
      await openPerms("personal");
      assert.equal(await ev("__t.row('personal').querySelector('button[aria-controls^=\"perms-\"]').getAttribute('aria-expanded')"), "true");
      assert.equal(await ev("__t.row('personal').querySelector('.perms-row').hidden"), false);
      assert.equal(await ev("__t.row('studio').querySelector('.perms-row').hidden"), true, "other accounts stay closed");
    });

    test("granted services read Allowed and the rest offer Allow, which names the account and service", async () => {
      await visit("three");
      const [personal, studio] = [await subOf("personal"), await subOf("studio")];
      const personalPerms = await perms("personal");
      for (const permission of [
        { name: "Mail", state: "Included", allow: null, allowName: null },
        { name: "Mail settings", state: "Allowed", allow: null, allowName: null },
        { name: "Calendar", state: null, allow: `/google/start?account=${personal}&services=calendar`, allowName: "Allow Calendar for personal" },
        { name: "Files", state: null, allow: `/google/start?account=${personal}&services=files`, allowName: "Allow Files for personal" },
      ]) assert.deepEqual(personalPerms.find((p) => p.name === permission.name), permission);
      const studioPerms = await perms("studio");
      for (const permission of [
        { name: "Mail", state: "Included", allow: null, allowName: null },
        { name: "Mail settings", state: null, allow: `/google/start?account=${studio}&services=settings`, allowName: "Allow Mail settings for studio" },
        { name: "Calendar", state: null, allow: `/google/start?account=${studio}&services=calendar`, allowName: "Allow Calendar for studio" },
        { name: "Files", state: null, allow: `/google/start?account=${studio}&services=files`, allowName: "Allow Files for studio" },
      ]) assert.deepEqual(studioPerms.find((p) => p.name === permission.name), permission);
    });

    test("calendar adds three switches; Calendar changes and Invites are amber and off, and ungranted calendar groups say so with an add-again link", async () => {
      await visit("three");
      const r = await ev(`JSON.stringify((() => {
        const heads = [...document.querySelectorAll('.board thead th.c-sw')].map((h) => [h.textContent, h.classList.contains('hot')]);
        const sw = (alias, g) => { const i = __t.row(alias).querySelector('input[aria-label="' + g + ' for ' + alias + '"]'); return { checked: i.checked, careful: i.closest('.switch').classList.contains('careful'), missing: i.closest('.switch').classList.contains('not-granted'), hint: i.closest('.switch').querySelector('small').textContent }; };
        const groups = (alias) => [...__t.row(alias).querySelectorAll('.tool-group')].filter((g) => /Calendar|Invites/.test(g.querySelector('h3').textContent)).map((g) => ({ h: g.querySelector('h3').textContent, link: g.querySelector('.not-granted-link')?.getAttribute('href') || null }));
        return { heads, personalCal: sw('personal', 'Calendar'), personalEdit: sw('personal', 'Calendar changes'), personalInvite: sw('personal', 'Invites'), studioCal: sw('studio', 'Calendar'), personalGroups: groups('personal'), studioGroups: groups('studio'), legend: document.querySelector('.legend').textContent };
      })())`).then(JSON.parse);
      for (const [label, hot] of [["Calendar", false], ["Calendar changes", true], ["Invites", true]]) assert.deepEqual(r.heads.find((h) => h[0] === label), [label, hot]);
      for (const item of [r.personalEdit, r.personalInvite]) assert.deepEqual([item.checked, item.careful], [false, true]);
      assert.equal(r.personalCal.checked, true);
      assert.equal(r.personalCal.careful, false);
      assert.equal(r.personalCal.missing, true);
      assert.match(r.personalCal.hint, /Additional permissions are needed for full access to Calendar/);
      assert.match(r.legend, /Invites events with guests/);
      const personal = await subOf("personal");
      assert.deepEqual(r.personalGroups.map((g) => g.link), Array(3).fill(`/google/start?account=${personal}&services=calendar`));
      assert.ok(r.personalGroups.every((g) => /\(permissions needed\)/.test(g.h)));
      assert.ok(r.studioGroups.every((g) => g.link));
    });

    test("a calendar group of an account that has been given Calendar shows no not-granted state", async () => {
      await visit("three");
      const personal = await subOf("personal");
      await send("Page.navigate", { url: `${base}/google/start?account=${personal}&services=calendar` });
      await waitFor("location.pathname === '/' && !!document.querySelector('tbody.berth')", "page after Allow");
      await ev(PAGE_HELPERS);
      const r = await ev(`JSON.stringify({ sw: [...__t.row('personal').querySelectorAll('.switch.not-granted')].filter(x => /Calendar|Invites/.test(x.textContent)).length, links: [...__t.row('personal').querySelectorAll('.not-granted-link')].filter(x => x.href.includes('services=calendar')).length, other: [...__t.row('studio').querySelectorAll('.switch.not-granted')].filter(x => /Calendar|Invites/.test(x.textContent)).length })`).then(JSON.parse);
      assert.deepEqual(r, { sw: 0, links: 0, other: 3 });
    });

    test("a Microsoft account's Allow goes to the Microsoft start route", async () => {
      await visit("three");
      await send("Page.navigate", { url: `${base}/microsoft/start` });
      await waitFor("location.pathname === '/' && !!document.querySelector('.provider-tag')", "Microsoft row");
      await ev(PAGE_HELPERS);
      const sub = await subOf("outlook-1");
      const p = await perms("outlook-1");
      assert.equal(p.find((entry) => entry.name === "Mail settings").allow, `/microsoft/start?account=${sub}&services=settings`);
      assert.equal(p.find((entry) => entry.name === "Calendar").allow, `/microsoft/start?account=${sub}&services=calendar`);
      assert.equal(p.find((entry) => entry.name === "Files").allow, `/microsoft/start?account=${sub}&services=files`);
    });

    test("Allow keeps the account and its switches, adds the service, and says so", async () => {
      await visit("three");
      const before = (await ev("fetch('/api/state').then((r) => r.json())")).accounts.find((a) => a.alias === "studio");
      const href = (await perms("studio")).find((p) => p.name === "Calendar").allow;
      await send("Page.navigate", { url: `${base}${href}` });
      await waitFor("location.pathname === '/' && document.getElementById('notice').hidden === false && !!document.querySelector('tbody.berth')", "page after Allow");
      await ev(PAGE_HELPERS);
      assert.deepEqual(starts, [{ path: "/google/start", services: ["calendar"], account: before.sub }]);
      const after = (await ev("fetch('/api/state').then((r) => r.json())")).accounts;
      assert.equal(after.length, 3);
      const studio = after.find((a) => a.alias === "studio");
      assert.equal(studio.sub, before.sub);
      assert.deepEqual(studio.groups, before.groups);
      assert.equal(studio.services.settings, false);
      assert.equal(studio.services.calendar, true);
      assert.equal(studio.services.files, false);
      const studioPerms = await perms("studio");
      for (const [name, state] of [["Mail", "Included"], ["Mail settings", null], ["Calendar", "Allowed"], ["Files", null]]) assert.equal(studioPerms.find((p) => p.name === name)?.state, state);
    });

    test("link_error=wrong_account gets a plain message and no raw code", async () => {
      await visit("three", { query: "?link_error=wrong_account" });
      const text = await ev("document.getElementById('notice').textContent");
      assert.match(text, /different account/);
      assert.match(text, /nothing was changed/);
      assert.doesNotMatch(text, /wrong_account/);
      assert.match(await ev("document.getElementById('notice').className"), /error/);
      assert.equal(await ev("location.search"), "");
    });

    test("a link error named like an object property is still shown as a code", async () => {
      await visit("three", { query: "?link_error=constructor" });
      assert.match(await ev("document.getElementById('notice').textContent"), /Could not add the account \(constructor\)/);
    });

    test("an open panel stays open when the page redraws after a switch", async () => {
      await visit("three");
      await openPerms("personal");
      await ev(`window.__old = __t.sw('personal', 'Draft'); __old.click()`);
      await waitFor(`__t.sw('personal', 'Draft') !== __old`, "redraw");
      assert.equal(await ev("__t.row('personal').querySelector('.perms-row').hidden"), false);
      assert.equal(await ev("__t.row('personal').querySelector('button[aria-controls^=\"perms-\"]').getAttribute('aria-expanded')"), "true");
    });

    test("the Permissions button keeps keyboard focus across a redraw", async () => {
      await visit("three");
      await ev(`__t.row('personal').querySelector('button[aria-controls^="perms-"]').focus()`);
      await ev(`window.__old = __t.sw('studio', 'Draft'); __old.click()`);
      await waitFor(`__t.sw('studio', 'Draft') !== __old`, "redraw");
      assert.match(await ev("document.activeElement.getAttribute('data-fk') || ''"), /\|perms$/);
    });

    test("removing an account does not leave its panel open for a later account", async () => {
      await visit("three");
      await openPerms("studio");
      dialogAnswer = true;
      await ev("setTimeout(() => __t.row('studio').querySelector('button.danger').click(), 0)");
      await waitFor("__t.rows().length === 2", "account removed");
      assert.deepEqual(await ev("JSON.stringify(__t.rows().map((r) => r.querySelector('.perms-row').hidden))").then(JSON.parse), [true, true]);
    });

    test("every control in the panel can be reached by keyboard and the panel fits a phone", async () => {
      await visit("twelve", { width: 390, height: 844 });
      await ev(`for (const r of __t.rows()) r.querySelector('button[aria-controls^="perms-"]').click()`);
      const m = await ev(`JSON.stringify({ sw: document.documentElement.scrollWidth, iw: innerWidth, open: __t.rows().filter((r) => !r.querySelector('.perms-row').hidden).length, links: [...document.querySelectorAll('a.perm-allow')].every((a) => a.tabIndex === 0 && a.textContent.length > 0) })`).then(JSON.parse);
      assert.equal(m.open, 12);
      assert.equal(m.links, true);
      assert.ok(m.sw <= m.iw, `page is ${m.sw}px wide in a ${m.iw}px viewport`);
    });

    test("the panel and Allow buttons show no console errors, CSP violations or undefined text", async () => {
      await visit("three");
      await ev(`for (const r of __t.rows()) r.querySelector('button[aria-controls^="perms-"]').click()`);
      assert.doesNotMatch(await bodyText(), /\[object|undefined|NaN/);
      assert.deepEqual(await problems("three"), []);
    });
  });

  describe("area strip and permission request", () => {
    const subOf = async (alias) => (await ev("fetch('/api/state').then((r) => r.json())")).accounts.find((a) => a.alias === alias).sub;
    const strip = (alias) =>
      ev(`JSON.stringify({ label: __t.row(${JSON.stringify(alias)}).querySelector('.area-strip').getAttribute('aria-label'), slots: [...__t.row(${JSON.stringify(alias)}).querySelectorAll('.area-strip .area-slot')].map((li) => ({ cls: li.className, name: li.textContent.trim() })) })`).then(JSON.parse);
    const requestButtonText = (alias) => ev(`__t.row(${JSON.stringify(alias)}).querySelector('button.request-btn')?.textContent ?? null`);
    const AREAS = ["Mail", "Calendar", "Files", "Contacts", "Tasks"];
    const slot = (state, name) => ({ cls: `area-slot ${{ "on": "on", "needs permission": "needs", "allowed, switched off": "off", "not available for this account": "na" }[state]}`, name: `${name}: ${state}` });
    const row = (...states) => states.map((state, i) => slot(state, AREAS[i]));

    async function openRequest(alias) {
      await ev(`__t.row(${JSON.stringify(alias)}).querySelector('button.request-btn').click()`);
      await waitFor("!!document.querySelector('dialog.request-dialog[open]')", "the request dialog");
    }
    // Box state in page order, the Continue link, and whether the two agree.
    const dialog = () =>
      ev(`JSON.stringify((() => {
        const d = document.querySelector('dialog.request-dialog');
        const go = d.querySelector('[data-fk$="|req-go"]');
        const boxes = [...d.querySelectorAll('input[type="checkbox"]')].map((i) => ({ id: i.dataset.fk.split('|req:')[1], checked: i.checked }));
        return { heading: d.querySelector('h2').textContent, boxes, href: go.getAttribute('href'), disabled: go.getAttribute('aria-disabled') };
      })())`).then(JSON.parse);
    const ticked = (d) => d.boxes.filter((b) => b.checked).map((b) => b.id);
    const tickReq = (sub, id) => ev(`document.querySelector('[data-fk="${sub}|req:${id}"]').click()`);
    const press = (sub, name) => ev(`document.querySelector('[data-fk="${sub}|${name}"]').click()`);
    // The link must be exactly what the ticked boxes say, or none and aria-disabled when nothing is ticked.
    function assertLink(d, sub) {
      const ids = ticked(d);
      if (ids.length) {
        assert.equal(d.href, `/google/start?account=${sub}&services=${ids.join(",")}`);
        assert.equal(d.disabled, null);
      } else {
        assert.equal(d.href, null);
        assert.equal(d.disabled, "true");
      }
    }

    test("every row has one slot per area, in the same order, with a state class and an accessible name", async () => {
      await visit("three");
      for (const alias of ["personal", "studio", "work"]) {
        const r = await strip(alias);
        assert.equal(r.label, `Areas for ${alias}`);
        assert.deepEqual(r.slots, row("on", "needs permission", "needs permission", "needs permission", "needs permission"), alias);
      }
    });

    test("slots tell on, needs permission and not available apart for each provider", async () => {
      await visit("providers");
      assert.deepEqual((await strip("google")).slots, row("on", "on", "needs permission", "needs permission", "needs permission"));
      assert.deepEqual((await strip("microsoft")).slots, row("on", "on", "needs permission", "needs permission", "needs permission"));
      assert.deepEqual((await strip("zoho")).slots, row("on", "on", "not available for this account", "needs permission", "not available for this account"));
    });

    test("an area that is allowed but has every switch off reads allowed, switched off", async () => {
      await visit("requests");
      assert.deepEqual((await strip("dimmed")).slots, row("on", "allowed, switched off", "on", "on", "on"));
      assert.deepEqual((await strip("ready")).slots, row("on", "on", "on", "on", "on"));
    });

    test("the request button shows how many areas wait, and is absent when nothing can be requested", async () => {
      await visit("three");
      assert.equal(await requestButtonText("personal"), "Request permissions for personal, 4 areas need permission");
      await visit("requests");
      assert.equal(await requestButtonText("fresh"), "Request permissions for fresh, 4 areas need permission");
      assert.equal(await requestButtonText("partial"), "Request permissions for partial, 3 areas need permission");
      assert.equal(await requestButtonText("ready"), null);
    });

    test("the dialog starts with the areas ticked and add-ons not, and ticks change the link exactly", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      let d = await dialog();
      assert.equal(d.heading, "Request permissions for fresh");
      assert.deepEqual(d.boxes, [["settings", false], ["calendar", true], ["files", true], ["contacts", true], ["tasks", true], ["calendar_invites", false]].map(([id, checked]) => ({ id, checked })));
      assert.equal(d.href, `/google/start?account=${sub}&services=calendar,files,contacts,tasks`);
      assertLink(d, sub);
      await tickReq(sub, "settings");
      d = await dialog();
      assert.equal(d.href, `/google/start?account=${sub}&services=settings,calendar,files,contacts,tasks`);
      await tickReq(sub, "files");
      d = await dialog();
      assert.equal(d.href, `/google/start?account=${sub}&services=settings,calendar,contacts,tasks`);
      assertLink(d, sub);
      assert.equal(requests.length + starts.length, 0, "ticking sends nothing");
    });

    test("Clear leaves Continue with no link and aria-disabled, and Select all ticks everything", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      await press(sub, "req-none");
      let d = await dialog();
      assert.deepEqual(ticked(d), []);
      assert.equal(d.href, null);
      assert.equal(d.disabled, "true");
      const before = await ev("location.href");
      await ev(`document.querySelector('[data-fk="${sub}|req-go"]').click()`);
      await settle();
      assert.equal(await ev("location.href"), before, "a disabled Continue goes nowhere");
      assert.equal(await ev("!!document.querySelector('dialog.request-dialog[open]')"), true);
      await press(sub, "req-all");
      d = await dialog();
      assert.deepEqual(ticked(d), ["settings", "calendar", "files", "contacts", "tasks", "calendar_invites"]);
      assertLink(d, sub);
      await press(sub, "req-none");
      assertLink(await dialog(), sub);
    });

    test("ticking an add-on ticks its area, and unticking the area unticks its add-ons", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      await press(sub, "req-none");
      await tickReq(sub, "calendar_invites");
      let d = await dialog();
      assert.deepEqual(ticked(d), ["calendar", "calendar_invites"]);
      assert.equal(d.href, `/google/start?account=${sub}&services=calendar,calendar_invites`);
      assertLink(d, sub);
      await tickReq(sub, "calendar");
      d = await dialog();
      assert.deepEqual(ticked(d), []);
      assertLink(d, sub);
      await press(sub, "req-all");
      await tickReq(sub, "calendar");
      d = await dialog();
      assert.deepEqual(ticked(d), ["settings", "files", "contacts", "tasks"]);
      assertLink(d, sub);
      await tickReq(sub, "calendar_invites");
      d = await dialog();
      assert.deepEqual(ticked(d), ["settings", "calendar", "files", "contacts", "tasks", "calendar_invites"]);
      assertLink(d, sub);
    });

    test("an add-on stays independent when its area is already included or allowed", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      await press(sub, "req-none");
      await tickReq(sub, "settings");
      let d = await dialog();
      assert.deepEqual(ticked(d), ["settings"], "Mail settings sits under Mail, which is always included");
      await tickReq(sub, "settings");
      assert.deepEqual(ticked(await dialog()), []);
      await press(sub, "req-cancel");
      await waitFor("!document.querySelector('dialog.request-dialog')", "the dialog to close");
      const partial = await subOf("partial");
      await openRequest("partial");
      d = await dialog();
      assert.ok(!d.boxes.some((b) => b.id === "calendar"), "Calendar is allowed, so it is not offered");
      assert.deepEqual(ticked(d), ["files", "contacts", "tasks"]);
      await tickReq(partial, "calendar_invites");
      d = await dialog();
      assert.deepEqual(ticked(d), ["files", "contacts", "tasks", "calendar_invites"]);
      assertLink(d, partial);
      await tickReq(partial, "files");
      assert.deepEqual(ticked(await dialog()), ["contacts", "tasks", "calendar_invites"], "unticking another area leaves the add-on");
    });

    test("Escape closes the dialog, removes it, and puts focus back on the opener", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      assert.equal(await ev("document.querySelector('dialog.request-dialog').matches(':modal')"), true);
      for (const type of ["keyDown", "keyUp"]) await send("Input.dispatchKeyEvent", { type, key: "Escape", code: "Escape", windowsVirtualKeyCode: 27 });
      await waitFor("!document.querySelector('dialog.request-dialog')", "the dialog to go");
      assert.equal(await ev("document.activeElement?.dataset.fk"), `${sub}|request`);
      assert.deepEqual(await problems("requests"), []);
    });

    test("following Continue grants the areas and says permissions were updated, while a normal add says account added", async () => {
      await visit("requests");
      const sub = await subOf("fresh");
      await openRequest("fresh");
      await ev(`document.querySelector('[data-fk="${sub}|req-go"]').click()`);
      await waitFor("document.getElementById('notice')?.hidden === false && /Permissions updated for/.test(document.getElementById('notice').textContent)", "the permissions notice");
      await ev(PAGE_HELPERS);
      assert.equal(await ev("document.getElementById('notice').textContent.replace('Dismiss', '')"), "Permissions updated for fresh.");
      assert.deepEqual(starts, [{ path: "/google/start", services: ["calendar", "files", "contacts", "tasks"], account: sub }]);
      assert.deepEqual((await strip("fresh")).slots, row("on", "on", "on", "on", "on"));
      assert.equal(await requestButtonText("fresh"), "Request permissions for fresh", "no areas wait now, but add-ons can still be asked for");
      await visit("requests");
      await startWizard("google");
      const href = await signinHref();
      await send("Page.navigate", { url: `${base}${href}` });
      await waitFor("document.getElementById('notice')?.hidden === false", "the added notice");
      assert.equal(await ev("document.getElementById('notice').textContent.replace('Dismiss', '')"), "Account added as added-1.");
    });

    test("the dialog fits a 320px screen without sideways scrolling", async () => {
      await visit("requests", { width: 320, height: 640 });
      await openRequest("fresh");
      const m = await ev(`JSON.stringify((() => {
        const d = document.querySelector('dialog.request-dialog');
        const r = d.getBoundingClientRect();
        return { iw: innerWidth, page: document.documentElement.scrollWidth, left: r.left, right: r.right, inner: d.scrollWidth, client: d.clientWidth };
      })())`).then(JSON.parse);
      assert.equal(m.iw, 320);
      assert.ok(m.page <= m.iw, `page is ${m.page}px wide`);
      assert.ok(m.left >= 0 && m.right <= m.iw, `dialog spans ${m.left} to ${m.right}`);
      assert.ok(m.inner <= m.client, `dialog content is ${m.inner}px in ${m.client}px`);
    });
  });

  describe("link results", () => {
    test("?linked= shows a success notice and is removed from the address", async () => {
      await visit("three", { query: "?linked=added-1" });
      assert.match(await ev("document.getElementById('notice').textContent"), /Account added as added-1/);
      assert.equal(await ev("location.search"), "");
    });

    test("a refused app secret says what to replace and where", async () => {
      await visit("three", { query: "?link_error=invalid_client" });
      assert.match(await ev("document.getElementById('notice').textContent"), /client ID or secret \(invalid_client\).*Provider apps/);
    });

    test("?link_error= shows an error notice", async () => {
      await visit("three", { query: "?link_error=access_denied" });
      assert.match(await ev("document.getElementById('notice').textContent"), /Could not add the account \(access_denied\)/);
      assert.match(await ev("document.getElementById('notice').className"), /error/);
    });

    test("text someone else put in the link is not shown", async () => {
      await visit("three", { query: "?link_error=" + encodeURIComponent("Your account is locked, call 555 0100") });
      const shown = await ev("document.getElementById('notice').textContent");
      assert.match(shown, /Could not add the account \(failed\)/);
      assert.doesNotMatch(shown, /locked/);
      await visit("three", { query: "?linked=" + encodeURIComponent("x. Now sign in again at evil.example") });
      assert.doesNotMatch(await ev("document.getElementById('notice')?.textContent ?? ''"), /evil/);
      assert.equal(await ev("location.search"), "");
    });
  });

  describe("display controls", () => {
    const shown = () =>
      ev(`JSON.stringify({ theme: document.documentElement.dataset.theme ?? null, text: document.documentElement.dataset.text ?? null, scheme: getComputedStyle(document.documentElement).colorScheme, px: getComputedStyle(document.documentElement).fontSize, checked: [...document.querySelectorAll('.prefs input:checked')].map((i) => i.value), labels: [...document.querySelectorAll('.prefs input')].every((i) => i.getAttribute('aria-label')) })`).then(JSON.parse);

    test("theme and text size apply at once and are remembered on the next visit", async () => {
      await visit("three");
      await ev("localStorage.clear()");
      await visit("three");
      assert.deepEqual(await shown(), { theme: null, text: null, scheme: "light dark", px: "16px", checked: ["system", "0"], labels: true });
      await ev(`document.querySelector('input[name="pref-theme"][value="dark"]').click(); document.querySelector('input[name="pref-text"][value="2"]').click()`);
      const chosen = { theme: "dark", text: "2", scheme: "dark", px: "20px", checked: ["dark", "2"], labels: true };
      assert.deepEqual(await shown(), chosen);
      await visit("three");
      assert.deepEqual(await shown(), chosen);
      assert.deepEqual(await problems("three"), []);
      await ev(`document.querySelector('input[name="pref-theme"][value="system"]').click(); document.querySelector('input[name="pref-text"][value="0"]').click()`);
      assert.equal(await ev("localStorage.length"), 0);
    });
  });
});
