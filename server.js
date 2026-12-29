import express from "express";
import { PublicClientApplication } from "@azure/msal-node";

const { TENANT_ID, CLIENT_ID } = process.env;
const PORT = Number(process.env.PORT || 8787);
const TZ = process.env.TIMEZONE || "America/Sao_Paulo";
const GRAPH = "https://graph.microsoft.com/beta/copilot";
const SCOPES = [
  "Sites.Read.All", "Mail.Read", "People.Read.All",
  "OnlineMeetingTranscript.Read.All", "Chat.Read",
  "ChannelMessage.Read.All", "ExternalItem.Read.All"
];

if (!TENANT_ID || !CLIENT_ID) {
  console.error("Set TENANT_ID and CLIENT_ID in the .env file");
  process.exit(1);
}

const pca = new PublicClientApplication({
  auth: { clientId: CLIENT_ID, authority: `https://login.microsoftonline.com/${TENANT_ID}` }
});

let account = null;
async function getToken() {
  if (account) {
    try {
      const r = await pca.acquireTokenSilent({ account, scopes: SCOPES });
      return r.accessToken;
    } catch { /* fall back to device code */ }
  }
  const r = await pca.acquireTokenByDeviceCode({
    scopes: SCOPES,
    deviceCodeCallback: (i) => console.log("\n" + i.message + "\n")
  });
  account = r.account;
  return r.accessToken;
}

async function graph(path, token, body) {
  const res = await fetch(`${GRAPH}${path}`, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify(body)
  });
  if (!res.ok) throw new Error(`${res.status} ${await res.text()}`);
  return res.json();
}

const textOf = (c) =>
  typeof c === "string" ? c
  : Array.isArray(c) ? c.map((p) => p.text || "").join("\n") : "";

const app = express();
app.use(express.json({ limit: "10mb" }));

app.get("/v1/models", (_req, res) =>
  res.json({ object: "list", data: [{ id: "m365-copilot", object: "model", created: 0, owned_by: "microsoft" }] })
);

app.post("/v1/chat/completions", async (req, res) => {
  try {
    const messages = req.body.messages || [];
    const lastUser = [...messages].reverse().find((m) => m.role === "user");
    if (!lastUser) return res.status(400).json({ error: "No user message provided." });

    const token = await getToken();
    const conv = await graph("/conversations", token, {});
    const data = await graph(`/conversations/${conv.id}/chat`, token, {
      message: { text: textOf(lastUser.content) },
      locationHint: { timeZone: TZ }
    });
    const reply = data.messages?.[data.messages.length - 1]?.text || "No response from Copilot.";

    if (req.body.stream) {
      const base = { id: `chatcmpl-${Date.now()}`, object: "chat.completion.chunk",
        created: Math.floor(Date.now() / 1000), model: "m365-copilot" };
      res.setHeader("Content-Type", "text/event-stream");
      res.write(`data: ${JSON.stringify({ ...base, choices: [{ index: 0, delta: { role: "assistant", content: reply }, finish_reason: null }] })}\n\n`);
      res.write(`data: ${JSON.stringify({ ...base, choices: [{ index: 0, delta: {}, finish_reason: "stop" }] })}\n\n`);
      return res.end("data: [DONE]\n\n");
    }

    res.json({
      id: `chatcmpl-${Date.now()}`, object: "chat.completion",
      created: Math.floor(Date.now() / 1000), model: "m365-copilot",
      choices: [{ index: 0, message: { role: "assistant", content: reply }, finish_reason: "stop" }],
      usage: { prompt_tokens: 0, completion_tokens: 0, total_tokens: 0 }
    });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: { message: err.message } });
  }
});

app.listen(PORT, "127.0.0.1", () => console.log(`Proxy running at http://127.0.0.1:${PORT}/v1`));
