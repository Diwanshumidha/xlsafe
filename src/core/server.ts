import http from "node:http";
import crypto from "node:crypto";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import type { AuditLog } from "./audit.js";
import { SERVER_INSTRUCTIONS, ToolLayer } from "./tools.js";

const MAX_BODY = 10 * 1024 * 1024;
const FAIL_WINDOW_MS = 10 * 60_000;
const MAX_FAILS = 20;

interface Opts {
  port: number;
  secret: string;
  tools: ToolLayer;
  audit: AuditLog;
  expiresAt: number;
  version: string;
  /** Header set by our own tunnel that carries the real client IP. Others can be spoofed, so they're ignored. */
  clientIpHeader?: "cf-connecting-ip" | "x-forwarded-for";
}

/**
 * MCP over Streamable HTTP, bound to 127.0.0.1 only. The tunnel is the only way in from
 * outside, and every request must carry the secret (in the URL path, or as a Bearer token).
 * Runs stateless: each request gets a fresh MCP server; all state lives in ToolLayer.
 */
export class McpHttpServer {
  private server: http.Server | null = null;
  private fails = new Map<string, number[]>();
  private secretHash: Buffer;
  port = 0;

  constructor(private o: Opts) {
    this.secretHash = sha(o.secret);
  }

  async start(): Promise<number> {
    for (let p = this.o.port; p < this.o.port + 20; p++) {
      try {
        await this.listen(p);
        this.port = p;
        return p;
      } catch (e) {
        if ((e as NodeJS.ErrnoException).code !== "EADDRINUSE") throw e;
      }
    }
    throw new Error(`No free port between ${this.o.port} and ${this.o.port + 19}.`);
  }

  private listen(port: number): Promise<void> {
    return new Promise((resolve, reject) => {
      const srv = http.createServer((req, res) => {
        this.handle(req, res).catch((e) => {
          this.o.audit.log("error", `Request failed: ${(e as Error).message}`, false);
          if (!res.headersSent) send(res, 500, { error: "internal error" });
        });
      });
      srv.requestTimeout = 180_000;
      srv.once("error", reject);
      srv.listen(port, "127.0.0.1", () => {
        srv.off("error", reject);
        this.server = srv;
        resolve();
      });
    });
  }

  async stop(): Promise<void> {
    const s = this.server;
    this.server = null;
    if (!s) return;
    s.closeAllConnections();
    await new Promise<void>((r) => s.close(() => r()));
  }

  private clientIp(req: http.IncomingMessage): string {
    const h = this.o.clientIpHeader;
    const raw = h ? req.headers[h] : undefined;
    // For X-Forwarded-For only the last hop (added by the local proxy) is trustworthy.
    const fromHeader = typeof raw === "string" ? raw.split(",").pop()!.trim() : undefined;
    return fromHeader || req.socket.remoteAddress || "?";
  }

  private authorized(req: http.IncomingMessage, url: URL): boolean {
    const m = /^\/mcp\/([A-Za-z0-9_-]{20,100})\/?$/.exec(url.pathname);
    let presented: string | null = m ? m[1] : null;
    if (!presented && /^\/mcp\/?$/.test(url.pathname)) {
      const auth = req.headers.authorization ?? "";
      presented = /^Bearer\s+(\S+)$/i.exec(auth)?.[1] ?? null;
    }
    return presented !== null && crypto.timingSafeEqual(sha(presented), this.secretHash);
  }

  private async handle(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
    const ip = this.clientIp(req);
    const url = new URL(req.url ?? "/", "http://localhost");

    const recent = (this.fails.get(ip) ?? []).filter((t) => Date.now() - t < FAIL_WINDOW_MS);
    if (recent.length >= MAX_FAILS) return send(res, 429, { error: "too many failed attempts" });

    if (!this.authorized(req, url)) {
      recent.push(Date.now());
      this.fails.set(ip, recent);
      if (recent.length === 5 || recent.length === MAX_FAILS) {
        this.o.audit.log("auth", `Rejected ${recent.length} requests with a wrong link (from ${ip})`, false);
      }
      return send(res, 404, { error: "not found" });
    }
    if (Date.now() > this.o.expiresAt) {
      return send(res, 401, { error: "Sharing session expired. The user must start sharing again in XLSafe." });
    }
    // Browsers would send an Origin header: refuse cross-site page scripts (except local dev tools).
    const origin = req.headers.origin;
    if (origin && !/^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(origin)) {
      return send(res, 403, { error: "forbidden origin" });
    }

    if (req.method !== "POST") {
      res.writeHead(405, { Allow: "POST" }).end();
      return;
    }
    const body = await readJson(req);
    if (body === undefined) return send(res, 413, { error: "request too large or not JSON" });

    const mcp = new Server(
      { name: "xlsafe", version: this.o.version },
      { capabilities: { tools: {} }, instructions: SERVER_INSTRUCTIONS },
    );
    mcp.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: this.o.tools.listTools() }));
    mcp.setRequestHandler(CallToolRequestSchema, async (r) => this.o.tools.call(r.params.name, r.params.arguments));
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined, enableJsonResponse: true });
    res.on("close", () => {
      transport.close().catch(() => {});
      mcp.close().catch(() => {});
    });
    await mcp.connect(transport);
    await transport.handleRequest(req, res, body);
  }
}

function sha(s: string): Buffer {
  return crypto.createHash("sha256").update(s).digest();
}

function send(res: http.ServerResponse, status: number, body: object): void {
  res.writeHead(status, { "Content-Type": "application/json" }).end(JSON.stringify(body));
}

function readJson(req: http.IncomingMessage): Promise<unknown | undefined> {
  return new Promise((resolve) => {
    const chunks: Buffer[] = [];
    let size = 0;
    req.on("data", (c: Buffer) => {
      size += c.length;
      if (size > MAX_BODY) {
        resolve(undefined);
        req.destroy();
      } else chunks.push(c);
    });
    req.on("end", () => {
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString("utf8")));
      } catch {
        resolve(undefined);
      }
    });
    req.on("error", () => resolve(undefined));
  });
}
