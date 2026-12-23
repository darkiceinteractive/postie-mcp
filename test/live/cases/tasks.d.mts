import type { Account } from "../account.mjs";
export function find(t: Account): Promise<{ id: string; name: string }[]>;
