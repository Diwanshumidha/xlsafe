import { contextBridge, ipcRenderer, IpcRendererEvent } from "electron";

// A fixed, minimal API. The page can't call arbitrary channels or touch Node.
const INVOKE = [
  "app:info",
  "app:privacy",
  "app:openPolicyLink",
  "app:removeData",
  "settings:get",
  "settings:save",
  "settings:clearTunnelToken",
  "settings:newLink",
  "folders:add",
  "folders:remove",
  "folders:open",
  "sharing:state",
  "sharing:start",
  "sharing:stop",
  "sharing:copyLink",
  "changes:list",
  "changes:diff",
  "changes:openCopy",
  "changes:showOriginal",
  "changes:apply",
  "changes:discard",
  "backups:list",
  "backups:restore",
  "backups:show",
  "activity:recent",
  "diagnostics:run",
  "help:openClaudeConnectors",
  "help:openCloudflareGuide",
  "help:openDataFolder",
  "help:openTailscaleDownload",
  "help:openActionUrl",
  "tailscale:info",
] as const;
const EVENTS = ["event:state", "event:changes", "event:activity"] as const;

contextBridge.exposeInMainWorld("xlsafe", {
  invoke: (channel: string, ...args: unknown[]) => {
    if (!(INVOKE as readonly string[]).includes(channel)) return Promise.reject(new Error("Unknown action"));
    return ipcRenderer.invoke(channel, ...args);
  },
  on: (channel: string, cb: (payload: unknown) => void) => {
    if (!(EVENTS as readonly string[]).includes(channel)) return;
    ipcRenderer.on(channel, (_e: IpcRendererEvent, payload: unknown) => cb(payload));
  },
});
