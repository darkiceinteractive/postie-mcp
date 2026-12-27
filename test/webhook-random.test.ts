// A webhook through random days: mail, pauses, a receiver that fails or loses its answers, renewals and restarts, also in the middle of a look or a delivery.
import { abortAllDurableObjects, reset, runInDurableObject } from "cloudflare:test";
import { HttpResponse, http } from "msw";
import { afterEach, beforeAll, beforeEach, expect, it, vi } from "vitest";
import { DROP_AFTER_FAILING_MS } from "../src/events";
import { OWNER, fake, gmailMessage, installFake, registerGoogleArea, useHandlers } from "./fake-google";
import { msFake } from "./fake-microsoft";
import { seed, stub } from "./helpers";

const SEEDS = 12;
const MIN = 60_000;
const BOXES = ["a@example.test", "b@example.test"];
type Post = { mail?: string; type: string; id: string; acked: boolean; at: number };
const posts: Record<string, Post[]> = {};
let status = 200;
let whileDelivering: (() => Promise<void>) | undefined;
let whileLooking: (() => Promise<void>) | undefined;
const once = async (what: "deliver" | "look") => {
  const f = what === "deliver" ? whileDelivering : whileLooking;
  if (what === "deliver") whileDelivering = undefined; else whileLooking = undefined;
  await f?.();
};

useHandlers(http.post("https://hooks.test/:key", async ({ request, params }) => {
  const json = await request.json() as { type?: string; challenge?: string; data?: { subject: string } };
  if (json.type === "verification") return HttpResponse.json({ challenge: json.challenge });
  const answer = status;
  (posts[String(params.key)] ??= []).push({ mail: json.data?.subject, type: json.type ?? "event", id: request.headers.get("webhook-id")!, acked: answer === 200, at: Date.now() });
  await once("deliver");
  return new HttpResponse(null, { status: answer });
}));
registerGoogleArea(http.all("https://gmail.test/*", async () => { await once("look"); return undefined; }));

beforeAll(installFake);
beforeEach(async () => {
  fake.reset();
  msFake.reset();
  for (const key of Object.keys(posts)) delete posts[key];
  status = 200;
  whileDelivering = whileLooking = undefined;
  await reset();
  await abortAllDurableObjects();
});
afterEach(() => { vi.useRealTimers(); });

function randomOf(seedValue: number) {
  let x = seedValue * 2_654_435_761 >>> 0 || 1;
  return () => {
    x ^= x << 13; x >>>= 0; x ^= x >>> 17; x ^= x << 5; x >>>= 0;
    return x / 2 ** 32;
  };
}

it.each(Array.from({ length: SEEDS }, (_, i) => i + 1))("keeps its promises on random days, seed %i", { timeout: 120_000 }, async (seedValue) => {
  const random = randomOf(seedValue);
  const pick = <T,>(items: T[]) => items[Math.floor(random() * items.length)];
  let now = Date.now();
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(now);
  const accounts: Awaited<ReturnType<typeof seed>>[] = [];
  for (const email of BOXES) accounts.push(await seed(email));
  const setStatus = (sub: string, to: string) => runInDurableObject(stub(), (_i, state) => { state.storage.sql.exec("UPDATE accounts SET status = ? WHERE sub = ?", to, sub); });
  const subscribe = async (key: string, account?: string) => {
    const out = await stub().subscribeEvents(OWNER, { name: "email.received", arguments: account ? { account } : {}, delivery: { mode: "webhook", url: `https://hooks.test/${key}`, secret: `whsec_${btoa("a".padEnd(32, "x"))}` }, ttlMs: null }) as { error?: unknown };
    expect(out.error).toBeUndefined();
  };
  const sent: { mail: string; key: string; at: number }[] = [];
  const on = new Map(accounts.map((a) => [a.sub, { read: true, signedIn: true }]));
  const change = async () => {
    const a = pick(accounts), state = on.get(a.sub)!;
    if (random() < 0.5) await stub().setSwitch(a.sub, { group: "read" }, state.read = !state.read);
    else await setStatus(a.sub, (state.signedIn = !state.signedIn) ? "ok" : "reauth_needed");
  };
  await subscribe("all");
  await subscribe("one", accounts[0].alias);

  let count = 0;
  for (let step = 0; step < 90; step++) {
    now += pick([1, 1, 1, 2, 5, 30, 90]) * MIN;
    vi.setSystemTime(now);
    const roll = random();
    if (roll < 0.45) {
      const box = pick(BOXES), id = `m${++count}`;
      (fake.mailboxes[box] ??= []).push([gmailMessage({ id, threadId: `t-${id}`, from: "x@example.test", to: box, subject: id, body: "x", messageId: `<${id}@x>`, date: new Date(now).toUTCString() })]);
      for (const key of box === BOXES[0] ? ["all", "one"] : ["all"]) sent.push({ mail: id, key, at: now });
    } else if (roll < 0.6) await change();
    else if (roll < 0.7) status = status === 200 ? 500 : 200;
    else if (roll < 0.8) whileDelivering = change;
    else if (roll < 0.9) whileLooking = change;
    else if (roll < 0.95) await abortAllDurableObjects();
    const waiting = accounts.filter((a) => on.get(a.sub)!.read && !on.get(a.sub)!.signedIn);
    // The first round may only deliver what was queued.
    for (let i = 0; i < 2; i++) await stub().runEvents();
    for (const s of await stub().listEventSubscriptions()) {
      // The text about a sign-in is there while the account still needs one.
      if (s.arguments.account === "all" && s.active && !s.pending) {
        for (const a of waiting) if (on.get(a.sub)!.read && !on.get(a.sub)!.signedIn) expect(s.lastError, `step ${step}`).toMatch(new RegExp(`Paused|mail for: .*${a.alias}`));
      }
    }
  }
  status = 200;
  whileDelivering = whileLooking = undefined;
  for (const a of accounts) {
    await stub().setSwitch(a.sub, { group: "read" }, true);
    await setStatus(a.sub, "ok");
  }
  const alive = new Set((await stub().listEventSubscriptions()).map((s) => new URL(s.url).pathname.slice(1)));
  for (const key of alive) await subscribe(key, key === "one" ? accounts[0].alias : undefined);
  for (let i = 0; i < 12; i++) {
    vi.setSystemTime(now += MIN);
    await stub().runEvents();
  }

  for (const key of ["all", "one"]) {
    const got = posts[key] ?? [];
    const acked = got.filter((p) => p.acked);
    // Nothing the receiver has confirmed comes again.
    for (const p of acked) expect(got.filter((other) => other.id === p.id || (p.mail && other.mail === p.mail)).at(-1), `${key} ${p.mail ?? p.type}`).toBe(p);
    if (!alive.has(key)) {
      const end = got.find((p) => p.type === "terminated")!;
      const firstFailure = got[got.findLastIndex((p) => p.acked && p !== end) + 1];
      expect(end.at - firstFailure.at, key).toBeGreaterThan(DROP_AFTER_FAILING_MS);
      continue;
    }
    // Every mail has arrived, or a gap notice after it told the receiver to look.
    for (const m of sent.filter((x) => x.key === key)) {
      expect(acked.some((p) => p.mail === m.mail || (p.type === "gap" && p.at >= m.at)), `${key} ${m.mail}`).toBe(true);
    }
  }
  expect((await stub().listEventSubscriptions()).map((s) => [s.pending, s.lastError])).toEqual([...alive].map(() => [0, null]));
});
