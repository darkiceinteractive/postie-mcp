import { gzipSync } from "node:zlib";
import { createServer } from "node:http";
import { fakeResponse } from "../test/fake-google";
import { msFake } from "../test/fake-microsoft";
import { seedDemoData } from "../test/demo-data";

seedDemoData();

const hosts: Record<string, string> = {
  gmail: "https://gmail.test", gapi: "https://gapi.test", oauth: "https://oauth.test",
  mslogin: "https://mslogin.test", graph: "https://graph.test", auth: "https://accounts.test",
  upload: "https://upload.test", download: "https://download.test",
  chat: "https://chat.googleapis.com",
};

const BODY_LIMIT = 2_000_000;
const server = createServer(async (incoming, outgoing) => {
  try {
    const url = new URL(incoming.url ?? "/", "http://127.0.0.1:8792");
    if (url.pathname === "/__ready" && incoming.method === "GET") {
      outgoing.writeHead(200, { "content-type": "application/json" });
      outgoing.end(JSON.stringify({ ready: true }));
      return;
    }
    const [, kind, ...parts] = url.pathname.split("/");
    let host = hosts[kind];
    if (!host) throw new Error("Unknown fake provider");
    const path = `/${parts.join("/")}`;
    if (kind === "gapi" && /^\/(?:upload\/)?drive\/v3\//.test(path)) host = "https://www.googleapis.com";
    const body = await new Promise<Buffer | null>((resolve, reject) => {
      const chunks: Buffer[] = [];
      let size = 0;
      let over = false;
      incoming.on("data", (chunk: Buffer) => {
        size += chunk.length;
        if (size > BODY_LIMIT) {
          if (!over) { over = true; outgoing.writeHead(413, { connection: "close" }); outgoing.end("Request body too large"); resolve(null); }
          return;
        }
        chunks.push(chunk);
      });
      incoming.on("end", () => { if (!over) resolve(Buffer.concat(chunks, size)); });
      incoming.on("error", reject);
    });
    if (!body) return;
    const headers = new Headers();
    for (const [key, value] of Object.entries(incoming.headers)) if (value && key !== "host") headers.set(key, Array.isArray(value) ? value.join(", ") : value);
    const request = new Request(`${host}${path}${url.search}`, { method: incoming.method, headers, ...(body.length ? { body } : {}) });
    const response = await fakeResponse(request);
    const reply = new Headers(response.headers);
    const data = Buffer.from(await response.arrayBuffer());
    const gzip = incoming.method === "GET" && headers.get("accept-encoding") === "gzip" &&
      reply.get("content-type")?.includes("application/json") && !reply.has("content-encoding") && data.length > 0;
    if (gzip) {
      reply.set("content-encoding", "gzip");
      reply.delete("content-length");
    }
    outgoing.writeHead(response.status, Object.fromEntries(reply));
    outgoing.end(gzip ? gzipSync(data) : data);
  } catch (error) {
    outgoing.writeHead(500);
    outgoing.end(error instanceof Error ? error.message : "Fake provider error");
  }
});

server.listen(Number(process.env.POSTIE_FAKE_PORT ?? "8792"), "127.0.0.1", () => {
  const address = server.address();
  if (!address || typeof address === "string") throw new Error("Fake provider did not bind to TCP");
  const base = `http://127.0.0.1:${address.port}`;
  msFake.downloadBase = `${base}/download`;
  msFake.uploadBase = `${base}/upload`;
  if (process.env.POSTIE_FAKE_PORT === "0") console.log(`Fake provider listening on ${address.port}`);
});
