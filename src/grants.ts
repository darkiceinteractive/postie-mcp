// Which MCP clients an owner has signed in, read from the records the OAuth library keeps in OAUTH_KV: `grant:<owner>:<id>`, with the client id in the key's metadata.
// The library's own listUserGrants reads every grant, one call each, which can pass the free plan's limit of 50 calls a request. This is one list call for up to 1,000 grants.
const prefixOf = (owner: string) => `grant:${owner}:`;

/** Client ids that still hold a grant from this owner. `except` is a grant to leave out, as KV can go on listing one for a while after it is deleted. */
export async function clientsWithGrants(kv: KVNamespace, owner: string, except?: string): Promise<Set<string>> {
  const prefix = prefixOf(owner);
  const clients = new Set<string>();
  let cursor: string | undefined;
  do {
    const page = await kv.list<{ clientId?: string }>({ prefix, cursor });
    for (const key of page.keys) {
      if (key.name === prefix + except) continue;
      // A grant from an old library version, or with a very long client id, has no metadata.
      const clientId = key.metadata?.clientId ?? await clientOfGrant(kv, owner, key.name.slice(prefix.length));
      if (clientId) clients.add(clientId);
    }
    cursor = page.list_complete ? undefined : page.cursor;
  } while (cursor);
  return clients;
}

/** The client a grant belongs to, or undefined when there is no such grant. */
export async function clientOfGrant(kv: KVNamespace, owner: string, id: string): Promise<string | undefined> {
  return (await kv.get<{ clientId?: string }>(prefixOf(owner) + id, "json"))?.clientId;
}
