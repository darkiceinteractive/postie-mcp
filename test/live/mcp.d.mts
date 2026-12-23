export class McpClient {
  constructor(options: { origin: string; clientId?: string; refreshToken?: string; tokenFile?: string; delayMs?: number; fetcher?: (url: string, init: RequestInit) => Promise<Response> });
  signIn(): Promise<void>;
  initialize(expected?: string): Promise<string>;
  callTool(name: string, args: Record<string, unknown>, readOnly: boolean): Promise<{ ok: boolean; data?: any; cls?: string }>;
}
