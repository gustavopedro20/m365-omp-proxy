# m365-omp-proxy

A local proxy that exposes the Microsoft 365 Copilot Chat API (Microsoft Graph beta) as an OpenAI-compatible endpoint for use with omp (Oh My Pi).

## Limitations

- The API returns text only and does not support tool calling. In omp, it works as a chat model, not as an agent that edits files or runs commands.
- The API is in preview (beta) and is not recommended for production use.
- Only delegated permissions are supported. You need to sign in with a user account that has a Microsoft 365 Copilot license.
- Each request starts a new conversation and sends only the most recent user message, without conversation history.

## 1. Register an app in Entra ID

1. Create a new single-tenant app registration.
2. Under **Authentication**, enable **Allow public client flows**.
3. Add these delegated Microsoft Graph API permissions: `Sites.Read.All`, `Mail.Read`, `People.Read.All`, `OnlineMeetingTranscript.Read.All`, `Chat.Read`, `ChannelMessage.Read.All`, and `ExternalItem.Read.All`.
4. Grant admin consent.
5. Note the `CLIENT_ID` and `TENANT_ID`.

## 2. Install on Linux

Requires Node.js 20 or later.

```sh
git clone https://github.com/gustavopedro20/m365-omp-proxy.git ~/m365-omp-proxy
bash ~/m365-omp-proxy/install.sh
```

The script installs dependencies, creates `.env` after prompting for your tenant and client IDs, and adds the provider to `~/.omp/agent/models.yml` if that file does not exist.

## 3. Use

```sh
cd ~/m365-omp-proxy
npm start
```

On first use, open the displayed link and enter the device code, then sign in with your licensed account. In omp, run `/models` and select **Microsoft 365 Copilot (local proxy)**.

## Quick test

```sh
curl http://127.0.0.1:8787/v1/chat/completions -H 'Content-Type: application/json' \
  -d '{"messages":[{"role":"user","content":"Summarize my emails from today"}]}'
```

## Run as a background service (optional)

Create `~/.config/systemd/user/m365-proxy.service`:

```ini
[Service]
WorkingDirectory=%h/m365-omp-proxy
ExecStart=/usr/bin/env npm start
Restart=on-failure

[Install]
WantedBy=default.target
```

The first device-code sign-in requires access to the terminal. Run `npm start` manually at least once. To follow service output, use `journalctl --user -u m365-proxy -f`. Tokens are not persisted to disk, so you must sign in again after a restart.
