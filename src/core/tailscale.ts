import { execFile, spawn, ChildProcess } from "node:child_process";
import { EventEmitter } from "node:events";
import { killProcess, TunnelError } from "./tunnel.js";

const FUNNEL_PORT = "443";

export interface TailscaleInfo {
  installed: boolean;
  /** "Running" when connected; otherwise e.g. "NeedsLogin", "Stopped". */
  state?: string;
  /** e.g. "my-pc.tail1234.ts.net" */
  dnsName?: string;
  funnelAllowed?: boolean;
  error?: string;
}

function run(bin: string, args: string[], timeout = 15_000): Promise<{ out: string; err: string; code: number }> {
  return new Promise((resolve) =>
    execFile(bin, args, { windowsHide: true, timeout }, (e, out, err) =>
      resolve({ out: String(out), err: String(err), code: e ? (typeof e.code === "number" ? e.code : 1) : 0 }),
    ),
  );
}

export async function tailscaleInfo(bin: string): Promise<TailscaleInfo> {
  const r = await run(bin, ["status", "--json"]);
  if (r.code !== 0 && !r.out.trim()) {
    const missing = /ENOENT|not found|not recognized/i.test(r.err) || r.code === 127;
    return missing
      ? { installed: false, error: "Tailscale is not installed." }
      : { installed: true, error: "Tailscale isn't running. Open the Tailscale app and sign in." };
  }
  try {
    const d = JSON.parse(r.out);
    const self = d.Self ?? {};
    const caps: string[] = [...(self.Capabilities ?? []), ...Object.keys(self.CapMap ?? {})];
    return {
      installed: true,
      state: d.BackendState,
      dnsName: String(self.DNSName ?? "").replace(/\.$/, "") || undefined,
      funnelAllowed: caps.includes("funnel"),
    };
  } catch {
    return { installed: true, error: "Couldn't read Tailscale's status." };
  }
}

/**
 * Tailscale Funnel in foreground mode: the public URL https://<pc>.<tailnet>.ts.net
 * stays the same forever, and the funnel disappears as soon as this process exits,
 * so nothing stays exposed if XLSafe closes or crashes.
 */
export class TailscaleFunnel extends EventEmitter {
  private proc: ChildProcess | null = null;
  private stopping = false;

  constructor(private bin: string, private localPort: number) {
    super();
  }

  async start(timeoutMs = 45_000): Promise<string> {
    const info = await tailscaleInfo(this.bin);
    if (!info.installed) {
      throw new TunnelError("Tailscale is not installed on this PC. Install it, sign in, then try again.", "https://tailscale.com/download/windows");
    }
    if (info.error) throw new TunnelError(info.error);
    if (info.state !== "Running") throw new TunnelError(`Tailscale is not connected (${info.state}). Open the Tailscale app and sign in.`);
    if (!info.dnsName) throw new TunnelError("Tailscale has no name for this PC yet. Turn on MagicDNS in the Tailscale admin console.", "https://login.tailscale.com/admin/dns");

    // Refuse to clobber a funnel/serve the user set up themselves on the same port.
    const status = await run(this.bin, ["funnel", "status", "--json"]);
    try {
      const cfg = JSON.parse(status.out || "{}");
      if (cfg.TCP?.[FUNNEL_PORT] || Object.keys(cfg.Web ?? {}).some((k) => k.endsWith(`:${FUNNEL_PORT}`))) {
        throw new TunnelError(`Tailscale is already sharing something else on port ${FUNNEL_PORT}. Run "tailscale funnel reset" (or remove it in Tailscale), then try again.`);
      }
    } catch (e) {
      if (e instanceof TunnelError) throw e;
    }

    const url = `https://${info.dnsName}`;
    return new Promise((resolve, reject) => {
      let settled = false;
      let log = "";
      const proc = spawn(this.bin, ["funnel", `--https=${FUNNEL_PORT}`, `http://127.0.0.1:${this.localPort}`], {
        windowsHide: true,
        stdio: ["ignore", "pipe", "pipe"],
      });
      this.proc = proc;
      const timer = setTimeout(() => fail(new TunnelError(`Tailscale didn't start sharing in time. ${tail(log)}`)), timeoutMs);
      const fail = (e: Error) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        void killProcess(proc);
        reject(e);
      };
      const onData = (b: Buffer) => {
        log = (log + b.toString()).slice(-4000);
        const enable = /(https:\/\/login\.tailscale\.com\/f\/funnel\S*)/.exec(log);
        if (enable) {
          return fail(new TunnelError("Funnel isn't turned on for your Tailscale account yet. Click the button to turn it on, then click Start sharing again.", enable[1]));
        }
        if (/access denied|permission denied|requires root|--operator/i.test(log)) {
          return fail(new TunnelError("Tailscale refused permission to share. On Windows, make sure you're signed in to Tailscale as this Windows user."));
        }
        if (!settled && log.includes(info.dnsName!) && /Available on the internet/i.test(log)) {
          settled = true;
          clearTimeout(timer);
          resolve(url);
        }
      };
      proc.stdout!.on("data", onData);
      proc.stderr!.on("data", onData);
      proc.on("error", (e) => fail(new TunnelError(`Couldn't run Tailscale: ${e.message}`)));
      proc.on("exit", (code) => {
        this.proc = null;
        if (!settled) fail(new TunnelError(`Tailscale stopped (code ${code}). ${tail(log)}`));
        else if (!this.stopping) this.emit("lost", new Error("Tailscale stopped sharing."));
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

function tail(s: string): string {
  return s.trim().split(/\r?\n/).filter(Boolean).slice(-2).join(" ").slice(0, 300);
}
