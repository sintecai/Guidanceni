/**
 * GuidancePlusNI CRM — Backend Server
 * ─────────────────────────────────────
 * Handles:
 *  • Gmail OAuth 2.0 login & token storage
 *  • Polling Gmail inbox for new emails
 *  • Sending replies via Gmail API
 *  • Azure OpenAI auto-reply generation
 *  • REST API for the CRM frontend
 *
 * Run:  node server.js
 * Port: 3001 (configure below)
 */

const express       = require("express");
const cors          = require("cors");
const { google }    = require("googleapis");
const fs            = require("fs");
const path          = require("path");

// =============================================================================
// CONFIGURATION — Add your credentials here
// =============================================================================
//
// OPTION 1 (Recommended): Create a file called .env in the same folder as
//   server.js and add your credentials there. Example .env file:
//
//     GOOGLE_CLIENT_ID=123456789-abc.apps.googleusercontent.com
//     GOOGLE_CLIENT_SECRET=GOCSPX-xxxxxxxxxxxxxxxx
//     AZURE_API_KEY=xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
//     AZURE_RESOURCE_NAME=my-openai-resource
//     AZURE_DEPLOYMENT_NAME=gpt-4o
//
// OPTION 2: Paste credentials directly into the CONFIG object below.
//
// Load .env if present
try {
  const envPath = path.join(__dirname, ".env");
  if (fs.existsSync(envPath)) {
    fs.readFileSync(envPath, "utf8").split("\n").forEach(line => {
      const eqIdx = line.indexOf("=");
      if (eqIdx > 0) {
        const key = line.slice(0, eqIdx).trim();
        const val = line.slice(eqIdx + 1).trim();
        if (key && val) process.env[key] = val;
      }
    });
    console.log("[Config] Loaded credentials from .env");
  }
} catch (e) { console.warn("[Config] Could not read .env:", e.message); }

const CONFIG = {

  // Server port
  PORT: 3001,

  // ── Google OAuth credentials ────────────────────────────────────────────────
  // Found in: Google Cloud Console → APIs & Services → Credentials → OAuth 2.0 Client IDs
  // IMPORTANT: Add  http://localhost:3001/auth/gmail/callback  to your
  //            Authorised Redirect URIs in the Google Cloud Console
  GOOGLE_CLIENT_ID:     process.env.GOOGLE_CLIENT_ID     || "PASTE_YOUR_GOOGLE_CLIENT_ID_HERE",
  GOOGLE_CLIENT_SECRET: process.env.GOOGLE_CLIENT_SECRET || "PASTE_YOUR_GOOGLE_CLIENT_SECRET_HERE",
  GOOGLE_REDIRECT_URI:  "http://localhost:3001/auth/gmail/callback",

  // ── Azure OpenAI credentials (only needed for AI auto-reply feature) ─────────
  // Found in: Azure Portal → Your OpenAI Resource → Keys and Endpoint
  AZURE_API_KEY:         process.env.AZURE_API_KEY         || "PASTE_YOUR_AZURE_API_KEY_HERE",
  AZURE_RESOURCE_NAME:   process.env.AZURE_RESOURCE_NAME   || "PASTE_YOUR_AZURE_RESOURCE_NAME",
  AZURE_DEPLOYMENT_NAME: process.env.AZURE_DEPLOYMENT_NAME || "PASTE_YOUR_DEPLOYMENT_NAME",
  AZURE_API_VERSION:     "2024-02-01",

  // ── Gmail polling interval ──────────────────────────────────────────────────
  // How often to check Gmail for new emails (in milliseconds)
  POLL_INTERVAL_MS: 60000, // 60 seconds — change to 30000 for every 30 seconds

  // ── File paths (no need to change these) ───────────────────────────────────
  TOKEN_FILE:  path.join(__dirname, "gmail_tokens.json"),
  EMAILS_FILE: path.join(__dirname, "emails.json"),
};

// Startup warnings for missing credentials
if (CONFIG.GOOGLE_CLIENT_ID.includes("PASTE_YOUR")) {
  console.warn("\n⚠  Google credentials not set — Gmail OAuth will not work.");
  console.warn("   Add GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET to your .env file.\n");
}
// =============================================================================

const app = express();
app.use(cors({ origin: "*" }));
app.use(express.json());

// ─── OAuth2 Client ────────────────────────────────────────────────────────────
const oauth2Client = new google.auth.OAuth2(
  CONFIG.GOOGLE_CLIENT_ID,
  CONFIG.GOOGLE_CLIENT_SECRET,
  CONFIG.GOOGLE_REDIRECT_URI
);

const SCOPES = [
  "https://www.googleapis.com/auth/gmail.readonly",
  "https://www.googleapis.com/auth/gmail.send",
  "https://www.googleapis.com/auth/userinfo.email",
];

// ─── Token helpers ────────────────────────────────────────────────────────────
function saveTokens(tokens) {
  fs.writeFileSync(CONFIG.TOKEN_FILE, JSON.stringify(tokens, null, 2));
}
function loadTokens() {
  if (!fs.existsSync(CONFIG.TOKEN_FILE)) return null;
  try { return JSON.parse(fs.readFileSync(CONFIG.TOKEN_FILE, "utf8")); }
  catch { return null; }
}
function isConnected() {
  const tokens = loadTokens();
  return !!tokens?.access_token;
}

// ─── Email storage helpers ────────────────────────────────────────────────────
function loadEmails() {
  if (!fs.existsSync(CONFIG.EMAILS_FILE)) return [];
  try { return JSON.parse(fs.readFileSync(CONFIG.EMAILS_FILE, "utf8")); }
  catch { return []; }
}
function saveEmails(emails) {
  fs.writeFileSync(CONFIG.EMAILS_FILE, JSON.stringify(emails, null, 2));
}
function addEmails(newEmails) {
  const existing = loadEmails();
  const existingIds = new Set(existing.map(e => e.gmailId));
  const toAdd = newEmails.filter(e => !existingIds.has(e.gmailId));
  if (toAdd.length > 0) {
    saveEmails([...toAdd, ...existing]);
    console.log(`[Gmail] Added ${toAdd.length} new email(s)`);
  }
  return toAdd.length;
}

// ─── Categorise email automatically ──────────────────────────────────────────
function categoriseEmail(subject, body) {
  const text = (subject + " " + body).toLowerCase();
  if (text.includes("urgent") || text.includes("expire") || text.includes("expiring") || text.includes("emergency")) return "Urgent";
  if (text.includes("sponsor") || text.includes("employer") || text.includes("company") || text.includes("licence")) return "Employer";
  if (text.includes("spouse") || text.includes("family") || text.includes("child") || text.includes("dependent") || text.includes("dependant")) return "Family";
  return "Enquiry";
}

// ─── Decode Gmail message body ────────────────────────────────────────────────
function decodeBody(payload) {
  // Try plain text first, then HTML
  if (payload.parts) {
    for (const part of payload.parts) {
      if (part.mimeType === "text/plain" && part.body?.data) {
        return Buffer.from(part.body.data, "base64").toString("utf8");
      }
    }
    for (const part of payload.parts) {
      if (part.mimeType === "text/html" && part.body?.data) {
        const html = Buffer.from(part.body.data, "base64").toString("utf8");
        return html.replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
      }
    }
  }
  if (payload.body?.data) {
    return Buffer.from(payload.body.data, "base64").toString("utf8");
  }
  return "(No body)";
}

// ─── Fetch new emails from Gmail ──────────────────────────────────────────────
async function fetchGmailEmails() {
  if (!isConnected()) return;
  try {
    const tokens = loadTokens();
    oauth2Client.setCredentials(tokens);

    // Refresh token if expired
    if (tokens.expiry_date && Date.now() > tokens.expiry_date - 60000) {
      const { credentials } = await oauth2Client.refreshAccessToken();
      saveTokens({ ...tokens, ...credentials });
      oauth2Client.setCredentials(credentials);
    }

    const gmail = google.gmail({ version: "v1", auth: oauth2Client });

    // Fetch unread emails from inbox
    const listRes = await gmail.users.messages.list({
      userId: "me",
      q: "is:unread in:inbox",
      maxResults: 20,
    });

    const messages = listRes.data.messages || [];
    if (messages.length === 0) return;

    const newEmails = [];
    for (const msg of messages) {
      try {
        const msgRes = await gmail.users.messages.get({
          userId: "me",
          id: msg.id,
          format: "full",
        });

        const headers  = msgRes.data.payload.headers || [];
        const getHdr   = name => headers.find(h => h.name.toLowerCase() === name.toLowerCase())?.value || "";
        const fromRaw  = getHdr("From");
        const fromName = fromRaw.replace(/<.*>/, "").trim().replace(/^"|"$/g, "") || fromRaw;
        const fromEmail= (fromRaw.match(/<(.+?)>/) || [])[1] || fromRaw;
        const subject  = getHdr("Subject") || "(No subject)";
        const date     = getHdr("Date");
        const body     = decodeBody(msgRes.data.payload);

        newEmails.push({
          id:        Date.now() + Math.random(),
          gmailId:   msg.id,
          threadId:  msgRes.data.threadId,
          from:      fromName,
          email:     fromEmail,
          subject,
          body:      body.trim(),
          received:  date ? new Date(date).toISOString() : new Date().toISOString(),
          category:  categoriseEmail(subject, body),
          read:      false,
          replied:   false,
          source:    "gmail",
        });
      } catch (err) {
        console.error(`[Gmail] Failed to fetch message ${msg.id}:`, err.message);
      }
    }

    addEmails(newEmails);
  } catch (err) {
    console.error("[Gmail] Polling error:", err.message);
  }
}

// ─── Send reply via Gmail API ─────────────────────────────────────────────────
async function sendGmailReply(toEmail, toName, subject, replyBody, threadId) {
  const tokens = loadTokens();
  oauth2Client.setCredentials(tokens);
  const gmail = google.gmail({ version: "v1", auth: oauth2Client });

  // Get sender's email address
  const profile = await gmail.users.getProfile({ userId: "me" });
  const fromEmail = profile.data.emailAddress;

  // Build RFC 2822 email
  const emailLines = [
    `From: GuidancePlusNI <${fromEmail}>`,
    `To: ${toName} <${toEmail}>`,
    `Subject: Re: ${subject}`,
    `In-Reply-To: ${threadId}`,
    `References: ${threadId}`,
    `Content-Type: text/plain; charset=utf-8`,
    `MIME-Version: 1.0`,
    ``,
    replyBody,
  ];

  const raw = Buffer.from(emailLines.join("\r\n"))
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");

  await gmail.users.messages.send({
    userId: "me",
    requestBody: { raw, threadId },
  });
}

// ─── Azure OpenAI — generate reply ───────────────────────────────────────────
async function generateAIReply(emailFrom, emailBody, emailSubject) {
  const endpoint = `https://${CONFIG.AZURE_RESOURCE_NAME}.openai.azure.com/openai/deployments/${CONFIG.AZURE_DEPLOYMENT_NAME}/chat/completions?api-version=${CONFIG.AZURE_API_VERSION}`;

  const firstName = emailFrom.split(" ")[0];
  const systemPrompt = `You are a professional immigration advisor at GuidancePlusNI, an immigration consultancy in Northern Ireland. Write professional, warm and helpful email replies to client enquiries. Use formal email format. Sign off as "GuidancePlusNI Advisory Team". Be concise but thorough. Do not fabricate specific legal advice or case details — advise booking a consultation when specific guidance is needed.`;
  const userPrompt   = `Write a professional email reply to this client email.\n\nFrom: ${emailFrom}\nSubject: ${emailSubject}\n\n${emailBody}\n\nWrite only the email body. Start with "Dear ${firstName}," and end with a professional sign-off.`;

  const res = await fetch(endpoint, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "api-key": CONFIG.AZURE_API_KEY,
    },
    body: JSON.stringify({
      max_tokens: 1000,
      messages: [
        { role: "system", content: systemPrompt },
        { role: "user",   content: userPrompt   },
      ],
    }),
  });

  const data = await res.json();
  if (data.error) throw new Error(data.error.message);
  return data.choices?.[0]?.message?.content || "";
}

// ═══════════════════════════════════════════════════════════════════════════════
// ─── REST API Routes ──────────────────────────────────────────────────────────
// ═══════════════════════════════════════════════════════════════════════════════

// Health check
app.get("/api/status", (req, res) => {
  res.json({ ok: true, gmailConnected: isConnected(), timestamp: new Date().toISOString() });
});

// ── Gmail Auth ────────────────────────────────────────────────────────────────

// Step 1: Get Gmail OAuth URL
app.get("/auth/gmail", (req, res) => {
  const url = oauth2Client.generateAuthUrl({
    access_type: "offline",
    prompt: "consent",
    scope: SCOPES,
  });
  res.json({ url });
});

// Step 2: OAuth callback — exchange code for tokens
app.get("/auth/gmail/callback", async (req, res) => {
  const { code } = req.query;
  if (!code) return res.status(400).send("Missing authorization code.");
  try {
    const { tokens } = await oauth2Client.getToken(code);
    saveTokens(tokens);
    oauth2Client.setCredentials(tokens);
    // Fetch emails immediately after connecting
    fetchGmailEmails();
    res.send(`
      <html><body style="font-family:sans-serif;text-align:center;padding:60px;background:#0f1117;color:#fff">
        <h2 style="color:#4ade80">✅ Gmail Connected!</h2>
        <p style="color:#9aa0ad">You can close this tab and return to the CRM.</p>
        <script>setTimeout(()=>window.close(),3000)</script>
      </body></html>
    `);
  } catch (err) {
    console.error("[Auth] Token exchange failed:", err.message);
    res.status(500).send("Authentication failed: " + err.message);
  }
});

// Disconnect Gmail
app.post("/auth/gmail/disconnect", (req, res) => {
  if (fs.existsSync(CONFIG.TOKEN_FILE)) fs.unlinkSync(CONFIG.TOKEN_FILE);
  res.json({ ok: true });
});

// Gmail connection status
app.get("/api/gmail/status", (req, res) => {
  if (!isConnected()) return res.json({ connected: false });
  try {
    const tokens = loadTokens();
    oauth2Client.setCredentials(tokens);
    const gmail = google.gmail({ version: "v1", auth: oauth2Client });
    gmail.users.getProfile({ userId: "me" })
      .then(p => res.json({ connected: true, email: p.data.emailAddress }))
      .catch(() => res.json({ connected: true, email: "unknown" }));
  } catch {
    res.json({ connected: false });
  }
});

// ── Emails ────────────────────────────────────────────────────────────────────

// Get all emails
app.get("/api/emails", (req, res) => {
  res.json(loadEmails());
});

// Mark email as read
app.patch("/api/emails/:id/read", (req, res) => {
  const emails = loadEmails().map(e =>
    String(e.id) === String(req.params.id) ? { ...e, read: true } : e
  );
  saveEmails(emails);
  res.json({ ok: true });
});

// Delete email
app.delete("/api/emails/:id", (req, res) => {
  saveEmails(loadEmails().filter(e => String(e.id) !== String(req.params.id)));
  res.json({ ok: true });
});

// Add manual email (paste-in)
app.post("/api/emails", (req, res) => {
  const { from, email, subject, body } = req.body;
  if (!from || !subject) return res.status(400).json({ error: "from and subject required" });
  const newEmail = {
    id: Date.now(),
    gmailId: null,
    from, email, subject,
    body: body || "",
    received: new Date().toISOString(),
    category: categoriseEmail(subject, body || ""),
    read: false, replied: false,
    source: "manual",
  };
  saveEmails([newEmail, ...loadEmails()]);
  res.json(newEmail);
});

// Force poll Gmail now
app.post("/api/gmail/poll", async (req, res) => {
  if (!isConnected()) return res.status(401).json({ error: "Gmail not connected" });
  await fetchGmailEmails();
  res.json({ ok: true, emails: loadEmails() });
});

// ── AI Reply ──────────────────────────────────────────────────────────────────

// Generate AI reply
app.post("/api/emails/:id/generate-reply", async (req, res) => {
  const email = loadEmails().find(e => String(e.id) === String(req.params.id));
  if (!email) return res.status(404).json({ error: "Email not found" });
  try {
    const reply = await generateAIReply(email.from, email.body, email.subject);
    res.json({ reply });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Send reply (via Gmail if connected, otherwise just marks as replied)
app.post("/api/emails/:id/send-reply", async (req, res) => {
  const { replyBody } = req.body;
  if (!replyBody) return res.status(400).json({ error: "replyBody required" });

  const emails = loadEmails();
  const email  = emails.find(e => String(e.id) === String(req.params.id));
  if (!email) return res.status(404).json({ error: "Email not found" });

  try {
    if (isConnected() && email.threadId) {
      await sendGmailReply(email.email, email.from, email.subject, replyBody, email.threadId);
      console.log(`[Gmail] Reply sent to ${email.email}`);
    } else {
      console.log(`[Mock] Reply would be sent to ${email.email} (Gmail not connected or no threadId)`);
    }
    saveEmails(emails.map(e =>
      String(e.id) === String(req.params.id) ? { ...e, replied: true, read: true } : e
    ));
    res.json({ ok: true, sent: isConnected() });
  } catch (err) {
    console.error("[Reply] Send failed:", err.message);
    res.status(500).json({ error: err.message });
  }
});

// ─── Start Server & Polling ───────────────────────────────────────────────────
app.listen(CONFIG.PORT, () => {
  console.log(`\n✅ GuidancePlusNI CRM Server running on http://localhost:${CONFIG.PORT}`);
  console.log(`📧 Gmail connected: ${isConnected()}`);
  console.log(`\nAPI endpoints:`);
  console.log(`  GET  /api/status`);
  console.log(`  GET  /auth/gmail              → get Gmail OAuth login URL`);
  console.log(`  GET  /api/gmail/status        → check connection`);
  console.log(`  GET  /api/emails              → list all emails`);
  console.log(`  POST /api/gmail/poll          → force fetch new Gmail emails`);
  console.log(`  POST /api/emails/:id/generate-reply → AI reply`);
  console.log(`  POST /api/emails/:id/send-reply     → send reply\n`);

  // Load existing tokens and start polling
  if (isConnected()) {
    oauth2Client.setCredentials(loadTokens());
    console.log("📬 Starting Gmail polling every", CONFIG.POLL_INTERVAL_MS / 1000, "seconds…");
    fetchGmailEmails(); // immediate first fetch
    setInterval(fetchGmailEmails, CONFIG.POLL_INTERVAL_MS);
  } else {
    console.log("⚠️  Gmail not connected. Open the CRM and click 'Connect Gmail'.\n");
  }
});
