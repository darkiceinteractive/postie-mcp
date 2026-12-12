import { createServer } from "node:http";
import { fakeResponse } from "../test/fake-google";
import "../test/fake-microsoft";
import { seedDemoData } from "../test/demo-data";

seedDemoData();

const hosts: Record<string, string> = {
  gmail: "https://gmail.test", gapi: "https://gapi.test", oauth: "https://oauth.test",
  mslogin: "https://mslogin.test", graph: "https://graph.test", auth: "https://accounts.test",
};

createServer(async (incoming, outgoing) => {
  try {
    const url = new URL(incoming.url ?? "/", "http://127.0.0.1:8792");
    const [, kind, ...parts] = url.pathname.split("/");
    let host = hosts[kind];
    if (!host) throw new Error("Unknown fake provider");
    const path = `/${parts.join("/")}`;
    if (kind === "gapi" && /^\/(?:upload\/)?drive\/v3\//.test(path)) host = "https://www.googleapis.com";
    const chunks: Uint8Array[] = [];
    for await (const chunk of incoming) chunks.push(chunk);
    const body = Buffer.concat(chunks);
    const headers = new Headers();
    for (const [key, value] of Object.entries(incoming.headers)) if (value && key !== "host") headers.set(key, Array.isArray(value) ? value.join(", ") : value);
    const request = new Request(`${host}${path}${url.search}`, { method: incoming.method, headers, ...(body.length ? { body } : {}) });
    const response = await fakeResponse(request);
    outgoing.writeHead(response.status, Object.fromEntries(response.headers));
    outgoing.end(Buffer.from(await response.arrayBuffer()));
  } catch (error) {
    outgoing.writeHead(500);
    outgoing.end(error instanceof Error ? error.message : "Fake provider error");
  }
}).listen(8792, "127.0.0.1");
