# XLSafe privacy policy

_Last updated: 16 November 2026_

XLSafe is a desktop app that runs on your computer. It has **no accounts, no telemetry, no analytics and no ads**, and the XLSafe project runs no servers that receive your data.

## What leaves your computer, and only when you ask for it

**When you click "Start sharing"**, the AI assistant you connect (for example Claude, made by Anthropic) can ask XLSafe for the contents of Excel files **inside the folders you chose**. XLSafe sends those contents to the assistant over the connection you picked in Settings:

| Connection | Who carries the traffic |
|---|---|
| Quick link | Cloudflare (`*.trycloudflare.com`) |
| Permanent link (Tailscale) | Tailscale Funnel, through your own Tailscale account |
| Permanent link (Cloudflare) | Your own Cloudflare account and domain |
| This computer only | Nothing leaves your computer |

What the assistant does with that data is covered by its provider's privacy policy, not this one. Sharing stops when you click "Stop sharing", close XLSafe, or the time limit you set runs out.

**"Run check"** in Settings contacts `cloudflare.com` once to test your internet connection. **Help links** (Claude connectors, Tailscale download, setup guides) open in your web browser only when you click them.

Nothing else is sent anywhere.

## What XLSafe stores on your computer

All in `%LOCALAPPDATA%\XLSafe`:

- **Settings.** The secret part of your link and any Cloudflare tunnel token are encrypted with Windows' built-in protection (DPAPI).
- **Working copies** of files the assistant edited, until you apply or discard them.
- **Backups**: the last 3 versions of each file before XLSafe changed it.
- **Activity log**: which files were read or edited and the decisions you made (file names, not contents), kept for 90 days.

You can delete all of it in **Settings → Remove XLSafe data**, or when you uninstall. Your own Excel files are never deleted.

## Third parties

- Anthropic (Claude): https://www.anthropic.com/legal/privacy
- Cloudflare: https://www.cloudflare.com/privacypolicy/
- Tailscale: https://tailscale.com/privacy-policy

## Contact

Open an issue at https://github.com/Diwanshumidha/xlsafe/issues.
