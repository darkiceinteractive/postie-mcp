import { after, before, describe, test } from "node:test";
import assert from "node:assert/strict";
import axe from "axe-core";
import { connect, findChrome, launchChrome, pageEndpoint, sleep } from "./cdp.mjs";
import { start, stop } from "./stub-server.mjs";

const browser = findChrome();
describe("accessibility in headless Chrome", { skip: !browser }, () => {
  let chrome, cdp, origin;

  before(async () => {
    origin = "http://127.0.0.1:" + await start(0);
    chrome = await launchChrome(browser);
    cdp = await connect(await pageEndpoint(chrome.port));
    await cdp.send("Page.enable");
    await cdp.send("Page.addScriptToEvaluateOnNewDocument", { source: axe.source });
  });
  after(async () => {
    cdp?.close();
    await chrome?.close();
    await stop();
  });

  async function evaluate(expression) {
    const { result, exceptionDetails } = await cdp.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    if (exceptionDetails) throw new Error(exceptionDetails.exception?.description || exceptionDetails.text);
    return result.value;
  }

  for (const width of [390, 1280]) for (const theme of ["light", "dark"]) {
    for (const path of ["/s/setup/", "/s/three/", "/help.html"]) {
      test(`${path} at ${width}px in ${theme} mode`, async () => {
        await cdp.send("Emulation.setDeviceMetricsOverride", { width, height: 900, deviceScaleFactor: 1, mobile: width < 720 });
        await cdp.send("Emulation.setEmulatedMedia", { features: [{ name: "prefers-color-scheme", value: theme }] });
        await cdp.send("Page.navigate", { url: origin + path });
        const ready = path === "/help.html" ? "document.querySelector('form[role=search]')?.hidden === false"
          : path === "/s/setup/" ? "!!document.querySelector('#app input')" : "!!document.getElementById('account-view')";
        const loaded = "location.pathname === " + JSON.stringify(path) + " && document.readyState === 'complete' && " + ready;
        for (let i = 0; i < 80 && !await evaluate(loaded); i++) await sleep(50);
        assert.equal(await evaluate(loaded), true, "expected screen did not load");
        const violations = await evaluate(`axe.run().then(({violations}) => violations.map(v => ({
          id: v.id, impact: v.impact, count: v.nodes.length, example: v.nodes[0].target, reason: v.nodes[0].failureSummary
        })))`);
        for (const v of violations) console.log(path, width, theme, v.id, v.impact, v.count, v.example);
        assert.deepEqual(violations.filter(v => ["critical", "serious"].includes(v.impact)), []);
      });
    }
  }
});
