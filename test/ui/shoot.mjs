// Screenshot one URL with headless Chrome over the DevTools protocol. Node built-ins only.
// Usage: node test/ui/shoot.mjs <url> <out.png> [--w=1280] [--h=900] [--scheme=light|dark] [--full]
//          [--eval=<js run after load>] [--keys=Tab,Tab,Enter] [--wait=<ms>]
// Prints console messages, CSP violations and uncaught errors seen while the page ran, and a JSON line of --eval output.
import { writeFile } from "node:fs/promises";
import { connect, describeEvent, findChrome, launchChrome, pageEndpoint, sleep } from "./cdp.mjs";

const args = process.argv.slice(2);
const [url, out] = args.filter((a) => !a.startsWith("--"));
const opt = Object.fromEntries(args.filter((a) => a.startsWith("--")).map((a) => { const [k, ...v] = a.slice(2).split("="); return [k, v.length ? v.join("=") : true]; }));
if (!url || !out) {
  console.error("usage: shoot.mjs <url> <out.png> [--w=] [--h=] [--scheme=light|dark] [--full] [--eval=] [--keys=] [--wait=]");
  process.exit(2);
}
const width = Number(opt.w) || 1280;
const height = Number(opt.h) || 900;
const scheme = opt.scheme === "dark" ? "dark" : "light";

const chromePath = findChrome();
if (!chromePath) {
  console.error("shoot failed: Chrome not found (set CHROME_PATH)");
  process.exit(1);
}

const messages = [];
let chrome;
try {
  chrome = await launchChrome(chromePath);
  const cdp = await connect(await pageEndpoint(chrome.port));
  const { send } = cdp;
  cdp.on((m) => {
    const line = describeEvent(m);
    if (line) messages.push(line);
  });

  await send("Page.enable");
  await send("Runtime.enable");
  await send("Log.enable");
  await send("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: 1, mobile: width < 720 });
  await send("Emulation.setEmulatedMedia", { features: [{ name: "prefers-color-scheme", value: scheme }, { name: "prefers-reduced-motion", value: "no-preference" }] });
  await send("Page.navigate", { url });
  await sleep(300);
  for (let i = 0; i < 40; i++) {
    const r = await send("Runtime.evaluate", { expression: "document.readyState === 'complete' && !!document.getElementById('app') ? document.getElementById('app').textContent.trim() !== 'Loading' : document.readyState === 'complete'", returnByValue: true });
    if (r.result.value) break;
    await sleep(200);
  }
  await sleep(Number(opt.wait) || 300);

  for (const key of String(opt.keys || "").split(",").filter(Boolean)) {
    const codes = { Tab: 9, Enter: 13, Space: 32, Escape: 27 };
    const k = key === "Space" ? " " : key;
    await send("Input.dispatchKeyEvent", { type: "keyDown", key: k, code: key, windowsVirtualKeyCode: codes[key] || 0, text: key === "Enter" ? "\r" : key === "Space" ? " " : undefined });
    await send("Input.dispatchKeyEvent", { type: "keyUp", key: k, code: key, windowsVirtualKeyCode: codes[key] || 0 });
    await sleep(120);
  }
  if (opt.eval) {
    const r = await send("Runtime.evaluate", { expression: opt.eval, awaitPromise: true, returnByValue: true });
    console.log("eval:", JSON.stringify(r.result.value ?? r.exceptionDetails ?? null));
    await sleep(500);
  }

  let clip;
  if (opt.full) {
    const m = await send("Page.getLayoutMetrics");
    clip = { x: 0, y: 0, width, height: Math.ceil(m.cssContentSize.height), scale: 1 };
  }
  const shot = await send("Page.captureScreenshot", { format: "png", ...(clip ? { clip, captureBeyondViewport: true } : {}) });
  await writeFile(out, Buffer.from(shot.data, "base64"));
  const dims = await send("Runtime.evaluate", { expression: "JSON.stringify({sw: document.documentElement.scrollWidth, cw: document.documentElement.clientWidth})", returnByValue: true });
  console.log(`wrote ${out} (${scheme}, ${width}x${height}${opt.full ? ", full" : ""}) ${dims.result.value}`);
  console.log(messages.length ? `messages:\n${messages.join("\n")}` : "messages: none");
  cdp.close();
} catch (e) {
  console.error("shoot failed:", e.message);
  process.exitCode = 1;
} finally {
  if (chrome) await chrome.close();
}
