import { env } from "cloudflare:workers";
import { ALL_SCOPES } from "./scopes";

export const stub = () => env.HUB.get(env.HUB.idFromName("hub"));

export async function seed(email: string, opts: { sub?: string; scopes?: string[] } = {}) {
  return stub().upsertAccount({
    sub: opts.sub ?? `sub-${email}`,
    email,
    refreshToken: `rt-${email}`,
    scopes: opts.scopes ?? ALL_SCOPES,
  });
}
