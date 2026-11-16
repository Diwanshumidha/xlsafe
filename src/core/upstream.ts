import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import type { CallToolResult, Tool } from "@modelcontextprotocol/sdk/types.js";

/** The excel-mcp-server child process, spoken to over stdio. Never exposed directly. */
export class Upstream {
  private client: Client | null = null;
  private tools: Tool[] = [];
  private starting: Promise<void> | null = null;

  constructor(private binPath: string, private pagingCellsLimit = 4000) {}

  async start(): Promise<void> {
    if (this.client) return;
    if (!this.starting) {
      this.starting = (async () => {
        const transport = new StdioClientTransport({
          command: this.binPath,
          args: [],
          // Minimal environment: the child needs nothing from ours except system basics.
          env: pickEnv(["SystemRoot", "WINDIR", "TEMP", "TMP", "USERPROFILE", "LOCALAPPDATA", "APPDATA", "PATH", "HOME"], {
            EXCEL_MCP_PAGING_CELLS_LIMIT: String(this.pagingCellsLimit),
          }),
          stderr: "ignore",
        });
        const client = new Client({ name: "xlsafe", version: "1.0.0" });
        transport.onclose = () => {
          if (this.client === client) this.client = null;
        };
        await client.connect(transport);
        this.tools = (await client.listTools()).tools;
        this.client = client;
      })().finally(() => (this.starting = null));
    }
    await this.starting;
  }

  listTools(): Tool[] {
    return this.tools;
  }

  async call(name: string, args: Record<string, unknown>): Promise<CallToolResult> {
    if (!this.client) await this.start(); // restart after a crash
    return (await this.client!.callTool({ name, arguments: args }, undefined, { timeout: 120_000 })) as CallToolResult;
  }

  async stop(): Promise<void> {
    const c = this.client;
    this.client = null;
    await c?.close().catch(() => {});
  }
}

function pickEnv(keys: string[], extra: Record<string, string>): Record<string, string> {
  const env: Record<string, string> = {};
  for (const k of keys) if (process.env[k]) env[k] = process.env[k]!;
  return { ...env, ...extra };
}
