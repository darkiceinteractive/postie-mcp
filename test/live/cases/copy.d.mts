import type { Account } from "../account.mjs";
export const KINDS: Record<"copy_event", { read(t: Account, ref: Record<string, unknown>): Promise<unknown> }>;
