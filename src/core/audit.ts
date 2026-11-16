import fs from "node:fs";
import path from "node:path";
import { EventEmitter } from "node:events";

export interface AuditEvent {
  time: string;
  kind: "tool" | "approval" | "apply" | "discard" | "restore" | "sharing" | "auth" | "error";
  message: string;
  ok: boolean;
  detail?: Record<string, unknown>;
}

/** Append-only JSONL activity log plus an in-memory tail for the UI. */
export class AuditLog extends EventEmitter {
  private tail: AuditEvent[] = [];

  constructor(private dir: string) {
    super();
    fs.mkdirSync(dir, { recursive: true });
    this.prune();
  }

  log(kind: AuditEvent["kind"], message: string, ok = true, detail?: Record<string, unknown>): void {
    const ev: AuditEvent = { time: new Date().toISOString(), kind, message, ok, detail };
    this.tail.push(ev);
    if (this.tail.length > 500) this.tail.shift();
    const file = path.join(this.dir, `activity-${ev.time.slice(0, 10)}.jsonl`);
    fs.appendFile(file, JSON.stringify(ev) + "\n", () => {});
    this.emit("event", ev);
  }

  recent(): AuditEvent[] {
    return [...this.tail];
  }

  /** Keep 90 days of logs. */
  private prune(): void {
    const cutoff = Date.now() - 90 * 86400_000;
    for (const f of fs.readdirSync(this.dir)) {
      const m = /^activity-(\d{4}-\d{2}-\d{2})\.jsonl$/.exec(f);
      if (m && Date.parse(m[1]) < cutoff) fs.rmSync(path.join(this.dir, f), { force: true });
    }
  }
}
