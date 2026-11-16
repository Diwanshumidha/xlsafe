import { spawn, ChildProcess } from "node:child_process";
import { EventEmitter } from "node:events";

/** A tunnel failure the user can fix by visiting `actionUrl` (e.g. enabling Tailscale Funnel). */
export class TunnelError extends Error {
  constructor(message: string, readonly actionUrl?: string) {
    super(message);
  }
}

export interface TunnelOptions {
  cloudflaredPath: string;
  localPort: number;
  mode: "quick" | "named";
  /** named mode only */
  token?: string;
  hostname?: string;
}

/**
 * Runs cloudflared. Quick mode needs no account and gives a random *.trycloudflare.com
 * URL that changes every start; named mode uses the user's own Cloudflare tunnel token
 * and gives a stable URL.
 */
export class Tunnel extends EventEmitter {
  private proc: ChildProcess | null = null;
  private stopping = false;
  publicUrl: string | null = null;

  constructor(private opts: TunnelOptions) {
    super();
  }

  start(timeoutMs = 45_000): Promise<string> {
    const { cloudflaredPath, localPort, mode } = this.opts;
    const args = ["tunnel", "--no-autoupdate", "--grace-period", "1s"];
    const env: NodeJS.ProcessEnv = { ...process.env };
    if (mode === "quick") {
      args.push("--url", `http://127.0.0.1:${localPort}`);
    } else {
      if (!this.opts.token || !this.opts.hostname) {
        return Promise.reject(new Error("Stable link needs both a Cloudflare tunnel token and its hostname (see Settings)."));
      }
      args.push("run");
      env.TUNNEL_TOKEN = this.opts.token; // via env, so it is not visible in the process list
    }

    return new Promise((resolve, reject) => {
      let settled = false;
      let logTail = "";
      let quickUrl: string | null = null;
      let registered = false;
      const proc = spawn(cloudflaredPath, args, { env, windowsHide: true, stdio: ["ignore", "pipe", "pipe"] });
      this.proc = proc;

      const timer = setTimeout(() => {
        fail(new Error("Timed out starting the secure connection. Check your internet connection and try again."));
      }, timeoutMs);

      const fail = (err: Error) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        proc.kill();
        reject(err);
      };
      const ok = (url: string) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        this.publicUrl = url;
        resolve(url);
      };

      const onData = (buf: Buffer) => {
        const text = buf.toString();
        logTail = (logTail + text).slice(-4000);
        if (mode === "quick") {
          const m = /https:\/\/(?!api\.)[a-z0-9-]+\.trycloudflare\.com/i.exec(text);
          if (m) quickUrl = m[0];
        }
        if (/Registered tunnel connection/i.test(text)) registered = true;
        // Only hand out the link once Cloudflare has actually connected, so it works when pasted.
        if (registered && (mode === "named" || quickUrl)) ok(mode === "named" ? `https://${this.opts.hostname}` : quickUrl!);
        if (/Unauthorized|Invalid tunnel secret|invalid token/i.test(text)) {
          fail(new Error("Cloudflare rejected the tunnel token. Check it in Settings."));
        }
      };
      proc.stdout!.on("data", onData);
      proc.stderr!.on("data", onData);
      proc.on("error", (e) => fail(new Error(`Could not start cloudflared: ${e.message}`)));
      proc.on("exit", (code) => {
        this.proc = null;
        if (!settled) fail(new Error(`cloudflared exited (code ${code}). ${lastLine(logTail)}`));
        else if (!this.stopping) this.emit("lost", new Error("The secure connection dropped."));
      });
    });
  }

  async stop(): Promise<void> {
    this.stopping = true;
    const p = this.proc;
    this.proc = null;
    await killProcess(p);
  }
}

/** Stop a child process (and, on Windows, its whole tree), force-killing if it lingers. */
export async function killProcess(p: ChildProcess | null): Promise<void> {
  if (!p || p.exitCode !== null) return;
  await new Promise<void>((resolve) => {
    p.once("exit", () => resolve());
    if (process.platform === "win32" && p.pid) {
      spawn("taskkill", ["/pid", String(p.pid), "/T", "/F"], { windowsHide: true }).on("error", () => p.kill());
    } else {
      p.kill();
    }
    setTimeout(() => {
      if (p.exitCode === null) p.kill("SIGKILL");
      resolve();
    }, 4000);
  });
}

function lastLine(s: string): string {
  return s.trim().split(/\r?\n/).slice(-1)[0]?.slice(0, 300) ?? "";
}
