import { DurableObject } from "cloudflare:workers";

export interface KvKey {
  name: string;
  expiration?: number;
  metadata?: unknown;
}

export class KvStore extends DurableObject {
  get(key: string): string | null;
  put(key: string, value: string, expiration?: number, metadata?: unknown): void;
  delete(key: string): void;
  list(prefix: string, limit: number, cursor?: string): { keys: KvKey[]; list_complete: boolean; cursor?: string };
}

export function kvBinding(ns: DurableObjectNamespace): KVNamespace;
