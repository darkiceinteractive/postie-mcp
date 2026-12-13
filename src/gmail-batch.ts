export function threadBatch(ids: string[]) {
  const boundary = `postie_${crypto.randomUUID().replace(/-/g, "")}`;
  const parts = ids.map((id, i) => {
    const query = new URLSearchParams({ format: "metadata", fields: "messages(id,labelIds,snippet,payload(headers(name,value)))" });
    for (const name of ["Subject", "From", "Date"]) query.append("metadataHeaders", name);
    return `--${boundary}\r\nContent-Type: application/http\r\nContent-ID: <${i}>\r\n\r\nGET /gmail/v1/users/me/threads/${encodeURIComponent(id)}?${query} HTTP/1.1\r\n\r\n\r\n`;
  });
  return { boundary, body: `${parts.join("")}--${boundary}--\r\n` };
}

export function parseThreadBatch(contentType: string | null, body: string, count: number): { status: number; data: any }[] {
  const match = /^multipart\/mixed\s*;\s*boundary=(?:"([\w'()+,.\/:=?-]{1,70})"|([\w'()+,.\/:=?-]{1,70}))\s*$/i.exec(contentType ?? "");
  if (!match) throw new Error("Invalid Gmail batch response");
  const boundary = match[1] ?? match[2];
  const chunks = body.split(`--${boundary}`);
  if (chunks.length !== count + 2 || chunks[0].trim() || !/^--\s*$/.test(chunks[chunks.length - 1])) throw new Error("Invalid Gmail batch response");
  return chunks.slice(1, -1).map((chunk, i) => {
    const part = /^\r?\n([\s\S]*?)\r?\n\r?\nHTTP\/1\.[01] (\d{3})(?: [^\r\n]*)?\r?\n([\s\S]*?)\r?\n\r?\n([\s\S]*?)\r?\n$/.exec(chunk);
    if (!part || !/^content-type:\s*application\/http\s*$/im.test(part[1]) || !new RegExp(`^content-id:\\s*<response-${i}>\\s*$`, "im").test(part[1])) throw new Error("Invalid Gmail batch response");
    let data: any;
    try { data = JSON.parse(part[4]); } catch { throw new Error("Invalid Gmail batch response"); }
    return { status: Number(part[2]), data };
  });
}
