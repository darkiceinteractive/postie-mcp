import type { Report } from "./lib.mjs";
export type Reply = { ok: true; data: any } | { ok: false; cls: string };
export class Account {
  constructor(
    run: { client: { delayMs: number; callTool(tool: string, args: Record<string, unknown>, readOnly: boolean): Promise<Reply> }; report: Report; cfg: Record<string, unknown>; tools: Map<string, unknown>; prefix: string; control: { stopped: boolean } },
    account: { alias: string; address: string; provider: string; index: number; states: Record<string, string> },
  );
  area: string;
  states: Record<string, string>;
  peers: Account[];
  proveChatSpace(): Promise<string | null>;
  purge(items: { id: string; name: string }[], matches: (name: string) => boolean, step: string): Promise<{ found: number; removed: number }>;
  step(tool: string, args: Record<string, unknown>, options?: { check?: (data: any) => boolean; tries?: number; undo?: (data: any) => { id: string; tool: string; args: Record<string, unknown> } }): Promise<any>;
  refused(tool: string, args: Record<string, unknown>, options?: { expect?: string; verify?: () => Promise<boolean>; undo?: (data: any) => { id: string; tool: string; args: Record<string, unknown> }; kind?: string }): Promise<void>;
  finish(): Promise<void>;
}
