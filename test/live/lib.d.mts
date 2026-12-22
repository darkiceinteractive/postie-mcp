export const PREFIX: string;
export const INERT_ID: string;
export const WRITES: Record<string, { id?: string; name?: string; people?: string[]; space?: string }>;
export class LiveError extends Error { constructor(cls: string); cls: string }
export class Refusal extends LiveError {}
export class SafetyStop extends LiveError {}
export function newRunId(now?: Date): string;
export function runIdOf(name: unknown): string | null;
export function isLeftover(name: unknown, now?: number): boolean;
export function checkTarget(url: string | undefined, allowedHosts: string | undefined, deniedHosts?: string): string;
export function checkManageUrl(url: string, hosts: string[], denied?: string[]): void;
export function readConfig(env: Record<string, string | undefined>): Record<string, unknown> & { origin: string; addresses: Set<string>; allowSend: boolean };
export function guard(tool: string, args: Record<string, unknown>, scope: { readOnly: boolean; prefix: string; own: Set<string>; addresses: Set<string>; chatSpace: string; allowSend: boolean; self?: string; recipients?: string[] }): void;
export function classify(text: string): string;
export function retryAfterMs(value: string | null, now?: number): number | null;
export function unwrap(text: string): string;
export function words(text: string): string;
export function cells(values: unknown[][] | undefined): string[][];
export function inertArgs(tool: string, schema: unknown, account: { alias: string; address: string; prefix: string; now?: number }): Record<string, unknown>;
export class Report {
  constructor(runId: string, now?: () => number);
  version: string;
  tools: string[];
  results: { tool: string; provider: string; area: string; outcome: string; error_class: string | null; duration_ms: number }[];
  add(row: { tool: string; provider: string; area: string; outcome: string; cls?: string | null; ms?: number; account?: number | null; step?: string | null }): void;
  leftBehind(kind: string, name: unknown, account?: number | null): void;
  manual: { kind: string; name: string; account?: number }[];
  exitCode(): number;
  json(): Record<string, unknown> & { tools_not_exercised: string[] };
  summary(): string;
}
