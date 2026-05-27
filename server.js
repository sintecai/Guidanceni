/**
 * GuidancePlusNI CRM — Backend Server
 * Run: node server.js
 */

require("dotenv").config();

const express = require("express");
const cors = require("cors");
const { google } = require("googleapis");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const bcrypt = require("bcrypt");
const jwt = require("jsonwebtoken");
const multer = require("multer");
const XLSX = require("xlsx");
const db = require("./db");

const CONFIG = {
  PORT: process.env.PORT || 3001,

  GOOGLE_CLIENT_ID: process.env.GOOGLE_CLIENT_ID || "PASTE_YOUR_GOOGLE_CLIENT_ID_HERE",
  GOOGLE_CLIENT_SECRET: process.env.GOOGLE_CLIENT_SECRET || "PASTE_YOUR_GOOGLE_CLIENT_SECRET_HERE",
  GOOGLE_REDIRECT_URI:
    process.env.GOOGLE_REDIRECT_URI || "http://localhost:3001/auth/gmail/callback",

  AZURE_API_KEY: process.env.AZURE_API_KEY || "PASTE_YOUR_AZURE_API_KEY_HERE",
  AZURE_RESOURCE_NAME: process.env.AZURE_RESOURCE_NAME || "PASTE_YOUR_AZURE_RESOURCE_NAME",
  AZURE_DEPLOYMENT_NAME: process.env.AZURE_DEPLOYMENT_NAME || "PASTE_YOUR_DEPLOYMENT_NAME",
  AZURE_API_VERSION: "2024-02-01",
  JWT_SECRET: process.env.JWT_SECRET || "change_this_secret",
  FRONTEND_URL: process.env.FRONTEND_URL || "http://localhost:5173",
  GOOGLE_LOGIN_REDIRECT_URI:process.env.GOOGLE_LOGIN_REDIRECT_URI || "http://localhost:3001/api/auth/google/callback",
  POLL_INTERVAL_MS: 60000,
  TOKEN_FILE: path.join(__dirname, "gmail_tokens.json"),
  UPLOAD_DIR: path.join(__dirname, "uploads"),
};

if (!fs.existsSync(CONFIG.UPLOAD_DIR)) {
  fs.mkdirSync(CONFIG.UPLOAD_DIR, { recursive: true });
}

const app = express();
app.use(cors({ origin: "*" }));
app.use(express.json({ limit: "25mb" }));
app.use("/uploads", express.static(CONFIG.UPLOAD_DIR));

const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, CONFIG.UPLOAD_DIR),
  filename: (req, file, cb) => {
    const safeOriginal = file.originalname.replace(/[^\w.\- ]+/g, "_");
    cb(null, `${Date.now()}_${crypto.randomBytes(6).toString("hex")}_${safeOriginal}`);
  },
});

const upload = multer({
  storage,
  limits: { fileSize: 50 * 1024 * 1024 },
});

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

function createJwt(user) {
  return jwt.sign(
    {
      id: user._id,
      email: user.email,
      name: user.name || "",
    },
    CONFIG.JWT_SECRET,
    { expiresIn: "7d" }
  );
}

function requireAuth(req, res, next) {
  const auth = req.headers.authorization || "";
  const token = auth.replace("Bearer ", "");

  if (!token) {
    return res.status(401).json({ error: "Unauthorized" });
  }

  try {
    req.user = jwt.verify(token, CONFIG.JWT_SECRET);
    next();
  } catch {
    return res.status(401).json({ error: "Invalid or expired token" });
  }
}



/* ---------------- Import / Auto-sort helpers ---------------- */

function cleanKey(key) {
  return String(key || "")
    .trim()
    .replace(/\s+/g, " ")
    .replace(/[^\w ]+/g, "")
    .replace(/ ([a-z])/g, (_, c) => c.toUpperCase())
    .replace(/^./, (c) => c.toLowerCase());
}

function normalizeRow(row) {
  const out = {};

  for (const [key, value] of Object.entries(row || {})) {
    const newKey = cleanKey(key);
    if (!newKey) continue;

    out[newKey] =
      value instanceof Date
        ? value.toISOString()
        : typeof value === "string"
        ? value.trim()
        : value;
  }

  return out;
}

function detectModuleFromSheet(sheetName) {
  const name = String(sheetName || "").toLowerCase();

  if (name.includes("immigration") || name.includes("visa")) return "immigration";
  if (name.includes("student")) return "student";
  if (name.includes("employer") || name.includes("company")) return "employer";
  if (name.includes("email") || name.includes("inbox")) return "emails";
  if (name.includes("lead") || name.includes("enquiry") || name.includes("inquiry")) return "lead";

  return null;
}

function detectModule(input) {
  const text = JSON.stringify(input || {}).toLowerCase();

  const scores = {
    immigration: 0,
    student: 0,
    employer: 0,
    emails: 0,
    lead: 0,
  };

  const addScore = (module, keywords, points = 1) => {
    for (const keyword of keywords) {
      if (text.includes(keyword)) scores[module] += points;
    }
  };

  addScore("immigration", [
    "visa", "brp", "passport", "home office", "immigration", "skilled worker",
    "dependent", "dependant", "ilr", "settlement", "asylum", "leave to remain",
    "biometric", "vignette", "cos", "sponsor licence"
  ], 3);

  addScore("student", [
    "student", "university", "college", "course", "cas", "intake", "tuition",
    "offer letter", "scholarship", "english test", "ielts", "pte"
  ], 3);

  addScore("employer", [
    "employer", "company", "business", "sponsor", "licence", "license",
    "certificate of sponsorship", "hiring", "industry", "company registration",
    "vacancy", "salary offered"
  ], 3);

  addScore("emails", [
    "subject", "from email", "to email", "message", "received", "replied",
    "gmail", "inbox", "email body"
  ], 3);

  addScore("lead", [
    "lead", "enquiry", "inquiry", "source", "facebook", "instagram", "tiktok",
    "referral", "follow up", "interested", "budget"
  ], 2);

  const winner = Object.entries(scores).sort((a, b) => b[1] - a[1])[0];
  return winner && winner[1] > 0 ? winner[0] : "lead";
}

function detectDocumentModule(file) {
  return detectModule({ filename: file.originalname, mimeType: file.mimetype });
}

function buildImportedRecord(row, meta = {}) {
  return {
    ...normalizeRow(row),
    source: "excel-import",
    importedFrom: meta.importedFrom || "",
    importedSheet: meta.importedSheet || "",
    importedAt: new Date().toISOString(),
  };
}

/* ---------------- Token helpers ---------------- */

function saveTokens(tokens) {
  fs.writeFileSync(CONFIG.TOKEN_FILE, JSON.stringify(tokens, null, 2));
}

function loadTokens() {
  if (!fs.existsSync(CONFIG.TOKEN_FILE)) return null;

  try {
    return JSON.parse(fs.readFileSync(CONFIG.TOKEN_FILE, "utf8"));
  } catch {
    return null;
  }
}

function isConnected() {
  const tokens = loadTokens();
  return !!tokens?.access_token || !!tokens?.refresh_token;
}

async function ensureFreshTokens() {
  const tokens = loadTokens();
  if (!tokens) return null;

  oauth2Client.setCredentials(tokens);

  if (tokens.expiry_date && Date.now() > tokens.expiry_date - 60000) {
    try {
      const { credentials } = await oauth2Client.refreshAccessToken();
      const merged = { ...tokens, ...credentials };

      saveTokens(merged);
      oauth2Client.setCredentials(merged);

      return merged;
    } catch (err) {
      console.error("[Auth] Token refresh failed:", err.message);
      return null;
    }
  }

  return tokens;
}

/* ---------------- Email helpers using PostgreSQL ---------------- */

async function loadEmails() {
  return await db.emails.all();
}

async function addEmails(newEmails) {
  const existing = await db.emails.all();
  const existingIds = new Set(existing.map((e) => e.gmailId).filter(Boolean));

  const toAdd = newEmails.filter((e) => e.gmailId && !existingIds.has(e.gmailId));

  for (const email of toAdd) {
    await db.emails.insert({
      ...email,
      _id: email._id || String(email.id || makeId()),
      id: String(email.id || email._id || makeId()),
    });
  }

  if (toAdd.length > 0) {
    console.log(`[Gmail] Added ${toAdd.length} new email(s)`);
  }

  return toAdd.length;
}

function categoriseEmail(subject, body) {
  const text = `${subject} ${body}`.toLowerCase();

  if (
    text.includes("urgent") ||
    text.includes("expire") ||
    text.includes("expiring") ||
    text.includes("emergency")
  ) {
    return "Urgent";
  }

  if (
    text.includes("sponsor") ||
    text.includes("employer") ||
    text.includes("company") ||
    text.includes("licence")
  ) {
    return "Employer";
  }

  if (
    text.includes("spouse") ||
    text.includes("family") ||
    text.includes("child") ||
    text.includes("dependent") ||
    text.includes("dependant")
  ) {
    return "Family";
  }

  return "Enquiry";
}

function decodeBody(payload) {
  function extractText(parts, mimeType) {
    for (const part of parts || []) {
      if (part.mimeType === mimeType && part.body?.data) {
        return Buffer.from(part.body.data, "base64").toString("utf8");
      }

      if (part.parts) {
        const found = extractText(part.parts, mimeType);
        if (found) return found;
      }
    }

    return null;
  }

  if (payload.parts) {
    const plain = extractText(payload.parts, "text/plain");
    if (plain) return plain;

    const html = extractText(payload.parts, "text/html");
    if (html) {
      return html.replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
    }
  }

  if (payload.body?.data) {
    return Buffer.from(payload.body.data, "base64").toString("utf8");
  }

  return "(No body)";
}

/* ---------------- Gmail functions ---------------- */

async function fetchGmailEmails() {
  if (!isConnected()) return;

  try {
    const tokens = await ensureFreshTokens();
    if (!tokens) return;

    const gmail = google.gmail({
      version: "v1",
      auth: oauth2Client,
    });

    const listRes = await gmail.users.messages.list({
      userId: "me",
      labelIds: ["INBOX"],
      maxResults: 50,
    });

    const messages = listRes.data.messages || [];

    if (messages.length === 0) {
      console.log("[Gmail] No messages found in inbox");
      return;
    }

    const existingIds = new Set((await loadEmails()).map((e) => e.gmailId).filter(Boolean));
    const toFetch = messages.filter((m) => !existingIds.has(m.id));

    if (toFetch.length === 0) {
      console.log("[Gmail] No new messages");
      return;
    }

    const newEmails = [];

    for (const msg of toFetch) {
      try {
        const msgRes = await gmail.users.messages.get({
          userId: "me",
          id: msg.id,
          format: "full",
        });

        const headers = msgRes.data.payload.headers || [];

        const getHdr = (name) =>
          headers.find((h) => h.name.toLowerCase() === name.toLowerCase())?.value || "";

        const fromRaw = getHdr("From");
        const fromName =
          fromRaw.replace(/<.*>/, "").trim().replace(/^"|"$/g, "") || fromRaw;
        const fromEmail = (fromRaw.match(/<(.+?)>/) || [])[1] || fromRaw;

        const subject = getHdr("Subject") || "(No subject)";
        const date = getHdr("Date");
        const messageIdHeader = getHdr("Message-ID");
        const body = decodeBody(msgRes.data.payload);
        const unread = (msgRes.data.labelIds || []).includes("UNREAD");

        const id = makeId();

        newEmails.push({
          _id: id,
          id,
          gmailId: msg.id,
          threadId: msgRes.data.threadId,
          messageIdHeader,
          from: fromName,
          email: fromEmail,
          subject,
          body: body.trim(),
          received: date ? new Date(date).toISOString() : new Date().toISOString(),
          category: categoriseEmail(subject, body),
          read: !unread,
          replied: false,
          source: "gmail",
        });
      } catch (err) {
        console.error(`[Gmail] Failed to fetch message ${msg.id}:`, err.message);
      }
    }

    await addEmails(newEmails);
  } catch (err) {
    console.error("[Gmail Polling Error]", err.message);
  }
}

async function sendGmailReply(toEmail, toName, subject, replyBody, threadId, messageIdHeader) {
  const tokens = await ensureFreshTokens();
  if (!tokens) throw new Error("Not authenticated with Gmail");

  const gmail = google.gmail({
    version: "v1",
    auth: oauth2Client,
  });

  const profile = await gmail.users.getProfile({ userId: "me" });
  const fromEmail = profile.data.emailAddress;

  const emailLines = [
    `From: GuidancePlusNI <${fromEmail}>`,
    `To: ${toName ? `${toName} <${toEmail}>` : toEmail}`,
    `Subject: Re: ${subject.replace(/^Re:\s*/i, "")}`,
    "Content-Type: text/plain; charset=utf-8",
    "MIME-Version: 1.0",
  ];

  if (messageIdHeader) {
    emailLines.push(`In-Reply-To: ${messageIdHeader}`);
    emailLines.push(`References: ${messageIdHeader}`);
  }

  emailLines.push("", replyBody);

  const raw = Buffer.from(emailLines.join("\r\n"))
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");

  return await gmail.users.messages.send({
    userId: "me",
    requestBody: {
      raw,
      threadId,
    },
  });
}

async function sendNewGmailEmail(toEmail, toName, subject, bodyText) {
  const tokens = await ensureFreshTokens();
  if (!tokens) throw new Error("Not authenticated with Gmail");

  const gmail = google.gmail({
    version: "v1",
    auth: oauth2Client,
  });

  const profile = await gmail.users.getProfile({ userId: "me" });
  const fromEmail = profile.data.emailAddress;

  const emailLines = [
    `From: GuidancePlusNI <${fromEmail}>`,
    `To: ${toName ? `${toName} <${toEmail}>` : toEmail}`,
    `Subject: ${subject}`,
    "Content-Type: text/plain; charset=utf-8",
    "MIME-Version: 1.0",
    "",
    bodyText,
  ];

  const raw = Buffer.from(emailLines.join("\r\n"))
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");

  return await gmail.users.messages.send({
    userId: "me",
    requestBody: { raw },
  });
}

/* ---------------- Azure AI reply ---------------- */

async function generateAIReply(emailFrom, emailBody, emailSubject) {
  const endpoint = `https://${CONFIG.AZURE_RESOURCE_NAME}.openai.azure.com/openai/deployments/${CONFIG.AZURE_DEPLOYMENT_NAME}/chat/completions?api-version=${CONFIG.AZURE_API_VERSION}`;

  const firstName = emailFrom.split(" ")[0];

  const systemPrompt =
    'You are a professional immigration advisor at GuidancePlusNI, an immigration consultancy in Northern Ireland. Write professional, warm and helpful email replies. Use formal email format. Sign off as "GuidancePlusNI Advisory Team". Be concise but thorough. Do not fabricate specific legal advice or case details — advise booking a consultation when specific guidance is needed.';

  const userPrompt = `Write a professional email reply to this client email.

From: ${emailFrom}
Subject: ${emailSubject}

${emailBody}

Write only the email body. Start with "Dear ${firstName}," and end with a professional sign-off.`;

  const response = await fetch(endpoint, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "api-key": CONFIG.AZURE_API_KEY,
    },
    body: JSON.stringify({
      max_completion_tokens: 1000,
      messages: [
        { role: "system", content: systemPrompt },
        { role: "user", content: userPrompt },
      ],
    }),
  });

  const text = await response.text();

  let data;

  try {
    data = JSON.parse(text);
  } catch {
    console.error("Azure returned non-JSON:", text);
    throw new Error("Azure OpenAI returned invalid response.");
  }

  if (!response.ok) {
    throw new Error(data?.error?.message || "AI request failed");
  }

  return data.choices?.[0]?.message?.content || "";
}

async function generateProfessionalEmailFromOutline(toName, subject, outline) {
  const endpoint = `https://${CONFIG.AZURE_RESOURCE_NAME}.openai.azure.com/openai/deployments/${CONFIG.AZURE_DEPLOYMENT_NAME}/chat/completions?api-version=${CONFIG.AZURE_API_VERSION}`;

  const firstName = (toName || "Client").split(" ")[0];

  const systemPrompt =
    'You are a professional immigration advisor at GuidancePlusNI, an immigration consultancy in Northern Ireland. Write polished, professional client emails. Use formal email format. Sign off as "GuidancePlusNI Advisory Team". Do not invent facts, legal guarantees, dates, fees, or case details.';

  const userPrompt = `Write a professional email using this outline.

Recipient name: ${toName || "Client"}
Subject: ${subject}

Outline:
${outline}

Write only the email body. Start with "Dear ${firstName}," and end with a professional sign-off.`;

  const response = await fetch(endpoint, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "api-key": CONFIG.AZURE_API_KEY,
    },
    body: JSON.stringify({
      max_completion_tokens: 1000,
      messages: [
        { role: "system", content: systemPrompt },
        { role: "user", content: userPrompt },
      ],
    }),
  });

  const data = await response.json();

  if (!response.ok) {
    throw new Error(data?.error?.message || "AI email generation failed");
  }

  return data.choices?.[0]?.message?.content || "";
}

/* ---------------- Auth routes ---------------- */

/* ---------------- Auth routes ---------------- */

app.post("/api/auth/register", async (req, res) => {
  try {
    const { name, email, password } = req.body;

    if (!email || !password) {
      return res.status(400).json({ error: "Email and password are required" });
    }

    const existing = await db.users.findByEmail(email);

    if (existing) {
      return res.status(409).json({ error: "Account already exists" });
    }

    const password_hash = await bcrypt.hash(password, 10);

    const user = await db.users.create({
      email,
      name: name || "",
      password_hash,
      provider: "email",
    });

    const token = createJwt(user);

    res.json({
      token,
      user: {
        id: user._id,
        email: user.email,
        name: user.name,
      },
    });
  } catch (err) {
    console.error("[Register Error]", err);
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/auth/login", async (req, res) => {
  try {
    const { email, password } = req.body;

    if (!email || !password) {
      return res.status(400).json({ error: "Email and password are required" });
    }

    const user = await db.users.findByEmail(email);

    if (!user || !user.password_hash) {
      return res.status(401).json({ error: "Invalid email or password" });
    }

    const valid = await bcrypt.compare(password, user.password_hash);

    if (!valid) {
      return res.status(401).json({ error: "Invalid email or password" });
    }

    const token = createJwt(user);

    res.json({
      token,
      user: {
        id: user._id,
        email: user.email,
        name: user.name,
      },
    });
  } catch (err) {
    console.error("[Login Error]", err);
    res.status(500).json({ error: err.message });
  }
});

app.get("/api/auth/google", (req, res) => {
  const googleLoginClient = new google.auth.OAuth2(
    CONFIG.GOOGLE_CLIENT_ID,
    CONFIG.GOOGLE_CLIENT_SECRET,
    CONFIG.GOOGLE_LOGIN_REDIRECT_URI
  );

  const url = googleLoginClient.generateAuthUrl({
    access_type: "online",
    prompt: "select_account",
    scope: [
      "https://www.googleapis.com/auth/userinfo.email",
      "https://www.googleapis.com/auth/userinfo.profile",
    ],
  });

  res.redirect(url);
});

app.get("/api/auth/google/callback", async (req, res) => {
  const { code, error } = req.query;

  if (error) {
    return res.status(400).send("Google login error: " + error);
  }

  if (!code) {
    return res.status(400).send("Missing authorization code");
  }

  try {
    const googleLoginClient = new google.auth.OAuth2(
      CONFIG.GOOGLE_CLIENT_ID,
      CONFIG.GOOGLE_CLIENT_SECRET,
      CONFIG.GOOGLE_LOGIN_REDIRECT_URI
    );

    const { tokens } = await googleLoginClient.getToken(code);
    googleLoginClient.setCredentials(tokens);

    const oauth2 = google.oauth2({
      auth: googleLoginClient,
      version: "v2",
    });

    const profile = await oauth2.userinfo.get();

    const email = profile.data.email;
    const name = profile.data.name || "";
    const googleId = profile.data.id;

    let user = await db.users.findByGoogleId(googleId);

    if (!user) {
      user = await db.users.findByEmail(email);
    }

    if (!user) {
      user = await db.users.create({
        email,
        name,
        google_id: googleId,
        provider: "google",
      });
    } else if (!user.google_id) {
      user = await db.users.update(user._id, {
        google_id: googleId,
        provider: user.provider || "google",
        name: user.name || name,
      });
    }

    const token = createJwt(user);

    res.redirect(`${CONFIG.FRONTEND_URL}/?token=${token}`);
  } catch (err) {
    console.error("[Google Login Error]", err);
    res.status(500).send("Google login failed: " + err.message);
  }
});

app.get("/api/auth/me", requireAuth, async (req, res) => {
  try {
    const user = await db.users.findById(req.user.id);

    if (!user) {
      return res.status(401).json({ error: "User not found" });
    }

    res.json({
      user: {
        id: user._id,
        email: user.email,
        name: user.name,
      },
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/auth/logout", requireAuth, (req, res) => {
  res.json({ ok: true });
});
/* ---------------- Status routes ---------------- */

app.get("/api/status", (req, res) => {
  res.json({
    ok: true,
    gmailConnected: isConnected(),
    timestamp: new Date().toISOString(),
  });
});

app.get("/api/gmail/status", async (req, res) => {
  try {
    const tokens = loadTokens();

    if (!tokens) {
      return res.json({
        connected: false,
        email: "",
        checking: false,
      });
    }

    oauth2Client.setCredentials(tokens);

    let email = "";

    try {
      const gmail = google.gmail({
        version: "v1",
        auth: oauth2Client,
      });

      const profile = await gmail.users.getProfile({ userId: "me" });
      email = profile.data.emailAddress || "";
    } catch {
      email = tokens.email || "";
    }

    res.json({
      connected: isConnected(),
      email,
      checking: false,
    });
  } catch (err) {
    res.status(500).json({
      connected: false,
      email: "",
      checking: false,
      error: err.message,
    });
  }
});



/* ---------------- Import routes: Excel + bulk documents ---------------- */

app.post("/api/import/preview", requireAuth, upload.single("file"), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No Excel file uploaded" });

    const workbook = XLSX.readFile(req.file.path, { cellDates: true, raw: false });
    const preview = [];

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      const sheetModule = detectModuleFromSheet(sheetName);

      preview.push({
        sheetName,
        detectedModule: sheetModule || detectModule({ sheetName, rows: rows.slice(0, 5) }),
        totalRows: rows.length,
        sampleRows: rows.slice(0, 5),
      });
    }

    res.json({ ok: true, file: req.file.originalname, preview });
  } catch (err) {
    console.error("[Import Preview Error]", err);
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/import/excel", requireAuth, upload.single("file"), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: "No Excel file uploaded" });

    const workbook = XLSX.readFile(req.file.path, { cellDates: true, raw: false });
    const imported = [];
    const skipped = [];

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

      for (let index = 0; index < rows.length; index++) {
        const rawRow = rows[index];
        const hasAnyValue = Object.values(rawRow).some((v) => String(v || "").trim() !== "");

        if (!hasAnyValue) {
          skipped.push({ sheetName, row: index + 2, reason: "Empty row" });
          continue;
        }

        const moduleName = detectModuleFromSheet(sheetName) || detectModule({ sheetName, ...rawRow });
        const record = buildImportedRecord(rawRow, {
          importedFrom: req.file.originalname,
          importedSheet: sheetName,
        });

        const saved = await db.module(moduleName).insert(record);

        imported.push({
          module: moduleName,
          id: saved._id,
          sheetName,
          row: index + 2,
          record: saved,
        });
      }
    }

    res.json({
      ok: true,
      file: req.file.originalname,
      importedCount: imported.length,
      skippedCount: skipped.length,
      imported,
      skipped,
    });
  } catch (err) {
    console.error("[Excel Import Error]", err);
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/import/documents", requireAuth, upload.array("files", 100), async (req, res) => {
  try {
    if (!req.files || req.files.length === 0) {
      return res.status(400).json({ error: "No documents uploaded" });
    }

    const uploaded = [];

    for (const file of req.files) {
      const moduleName = detectDocumentModule(file);
      const doc = await db.documents.insert(moduleName, "unassigned", {
        filename: file.originalname,
        storedFilename: path.basename(file.path),
        path: file.path,
        url: `/uploads/${path.basename(file.path)}`,
        size: file.size,
        mimeType: file.mimetype,
        module: moduleName,
        recordId: "unassigned",
        source: "bulk-document-import",
        uploadedAt: new Date().toISOString(),
      });

      uploaded.push({
        module: moduleName,
        documentId: doc._id,
        filename: file.originalname,
        url: doc.url,
      });
    }

    res.json({ ok: true, uploadedCount: uploaded.length, uploaded });
  } catch (err) {
    console.error("[Document Import Error]", err);
    res.status(500).json({ error: err.message });
  }
});

/* ---------------- Gmail OAuth routes ---------------- */

app.get("/auth/gmail", (req, res) => {
  const url = oauth2Client.generateAuthUrl({
    access_type: "offline",
    prompt: "consent",
    response_type: "code",
    include_granted_scopes: true,
    scope: SCOPES,
  });

  res.json({ url });
});

app.get("/auth/gmail/callback", async (req, res) => {
  const { code, error } = req.query;

  if (error) {
    return res.status(400).send("Google OAuth error: " + error);
  }

  if (!code) {
    return res.status(400).send(
      "Missing authorization code. Close this popup and click Connect Gmail again."
    );
  }

  try {
    const { tokens } = await oauth2Client.getToken(code);

    oauth2Client.setCredentials(tokens);

    try {
      const gmail = google.gmail({
        version: "v1",
        auth: oauth2Client,
      });

      const profile = await gmail.users.getProfile({ userId: "me" });
      tokens.email = profile.data.emailAddress;
    } catch {
      tokens.email = "";
    }

    saveTokens(tokens);

    await fetchGmailEmails();

    res.send(`
      <html>
        <body style="font-family:sans-serif;text-align:center;padding:60px;background:#0f1117;color:#fff">
          <h2 style="color:#4ade80">✅ Gmail Connected!</h2>
          <p style="color:#9aa0ad">You can close this tab and return to the CRM.</p>
          <script>
            setTimeout(() => window.close(), 2000);
          </script>
        </body>
      </html>
    `);
  } catch (err) {
    console.error("[Auth] Token exchange failed:", err.message);
    res.status(500).send("Authentication failed: " + err.message);
  }
});

app.post("/auth/gmail/disconnect", (req, res) => {
  try {
    if (fs.existsSync(CONFIG.TOKEN_FILE)) {
      fs.unlinkSync(CONFIG.TOKEN_FILE);
    }

    res.json({
      ok: true,
      gmailConnected: false,
    });
  } catch (err) {
    res.status(500).json({
      error: err.message,
    });
  }
});

/* ---------------- Email routes using PostgreSQL ---------------- */

app.get("/api/emails", requireAuth, async (req, res) => {
  try {
    const emails = await db.emails.all();
    res.json(emails);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/gmail/poll", requireAuth, async (req, res) => {
  try {
    if (!isConnected()) {
      return res.status(401).json({
        error: "Gmail not connected",
      });
    }

    await fetchGmailEmails();

    res.json({
      ok: true,
      emails: await db.emails.all(),
    });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.patch("/api/emails/:id/read", requireAuth, async (req, res) => {
  try {
    await db.emails.patch(req.params.id, { read: true });
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.delete("/api/emails/:id", requireAuth, async (req, res) => {
  try {
    await db.emails.delete(req.params.id);
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/emails", requireAuth, async (req, res) => {
  try {
    const { from, email, subject, body } = req.body;

    if (!from || !subject) {
      return res.status(400).json({
        error: "from and subject required",
      });
    }

    const id = makeId();

    const newEmail = {
      _id: id,
      id,
      gmailId: null,
      from,
      email: email || "",
      subject,
      body: body || "",
      received: new Date().toISOString(),
      category: categoriseEmail(subject, body || ""),
      read: false,
      replied: false,
      source: "manual",
    };

    const saved = await db.emails.insert(newEmail);
    res.json(saved);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/emails/generate-professional", requireAuth, async (req, res) => {
  const { toName, subject, outline } = req.body;

  if (!subject || !outline) {
    return res.status(400).json({
      error: "Subject and outline are required",
    });
  }

  try {
    const body = await generateProfessionalEmailFromOutline(
      toName || "Client",
      subject,
      outline
    );

    res.json({ body });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/emails/send-new", requireAuth, async (req, res) => {
  const { toName, toEmail, subject, body, useAI = true } = req.body;

  if (!toEmail || !subject) {
    return res.status(400).json({
      error: "Recipient email and subject are required",
    });
  }

  try {
    if (!isConnected()) {
      return res.status(401).json({
        error: "Gmail is not connected",
      });
    }

    let finalBody = body || "";

    if (useAI && !finalBody.trim()) {
      finalBody = await generateAIReply(
        toName || "Client",
        `Client needs a professional email about: ${subject}`,
        subject
      );
    }

    await sendNewGmailEmail(toEmail, toName || "", subject, finalBody);

    const id = makeId();

    const sentEmail = {
      _id: id,
      id,
      gmailId: null,
      from: "GuidancePlusNI",
      email: toEmail,
      subject,
      body: finalBody,
      received: new Date().toISOString(),
      category: "Sent",
      read: true,
      replied: true,
      source: "manual-sent",
      direction: "outbound",
    };

    const saved = await db.emails.insert(sentEmail);

    res.json({
      ok: true,
      sent: true,
      email: saved,
      generatedBody: finalBody,
    });
  } catch (err) {
    console.error("[Send New Email] Failed:", err.message);
    res.status(500).json({
      error: err.message,
    });
  }
});

app.post("/api/emails/:id/generate-reply", requireAuth, async (req, res) => {
  try {
    const email = await db.emails.findById(req.params.id);

    if (!email) {
      return res.status(404).json({
        error: "Email not found",
      });
    }

    const reply = await generateAIReply(email.from, email.body, email.subject);
    res.json({ reply });
  } catch (err) {
    res.status(500).json({
      error: err.message,
    });
  }
});

app.post("/api/emails/:id/send-reply", requireAuth, async (req, res) => {
  const { replyBody } = req.body;

  if (!replyBody) {
    return res.status(400).json({
      error: "replyBody required",
    });
  }

  try {
    const email = await db.emails.findById(req.params.id);

    if (!email) {
      return res.status(404).json({
        error: "Email not found",
      });
    }

    if (!email.email) {
      return res.status(400).json({
        error: "No recipient email address on this record.",
      });
    }

    if (!isConnected()) {
      return res.status(401).json({
        error: "Gmail is not connected",
      });
    }

    if (email.threadId) {
      await sendGmailReply(
        email.email,
        email.from,
        email.subject,
        replyBody,
        email.threadId,
        email.messageIdHeader
      );
    } else {
      await sendNewGmailEmail(email.email, email.from, `Re: ${email.subject}`, replyBody);
    }

    await db.emails.patch(req.params.id, {
      replied: true,
      read: true,
    });

    res.json({
      ok: true,
      sent: true,
    });
  } catch (err) {
    console.error("[Reply] Send failed:", err.message);
    res.status(500).json({
      error: err.message,
    });
  }
});

/* ---------------- Generic CRM module routes ---------------- */

app.get("/api/:module", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    res.json(await collection.all());
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.get("/api/:module/:id", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    const record = await collection.findById(req.params.id);

    if (!record) {
      return res.status(404).json({ error: "Record not found" });
    }

    res.json(record);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.post("/api/:module", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    const saved = await collection.insert(req.body);
    res.json(saved);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.put("/api/:module/:id", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    const updated = await collection.update(req.params.id, req.body);

    if (!updated) {
      return res.status(404).json({ error: "Record not found" });
    }

    res.json(updated);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.patch("/api/:module/:id", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    const updated = await collection.patch(req.params.id, req.body);

    if (!updated) {
      return res.status(404).json({ error: "Record not found" });
    }

    res.json(updated);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.delete("/api/:module/:id", requireAuth, async (req, res) => {
  try {
    const collection = db.module(req.params.module);
    const deleted = await collection.delete(req.params.id);

    await db.documents.deleteForRecord(req.params.module, req.params.id);

    res.json({ ok: deleted });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.get("/api/dashboard/stats", requireAuth, async (req, res) => {
  try {
    res.json(await db.stats());
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

/* ---------------- Document routes ---------------- */

app.get("/api/:module/:id/documents", requireAuth, async (req, res) => {
  try {
    const docs = await db.documents.forRecord(req.params.module, req.params.id);
    res.json(docs);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.post("/api/:module/:id/documents", requireAuth, upload.single("file"), async (req, res) => {
  try {
    let payload = req.body || {};

    if (req.file) {
      payload = {
        ...payload,
        filename: req.file.originalname,
        storedFilename: path.basename(req.file.path),
        path: req.file.path,
        url: `/uploads/${path.basename(req.file.path)}`,
        size: req.file.size,
        mimeType: req.file.mimetype,
        uploadedAt: new Date().toISOString(),
      };
    }

    const doc = await db.documents.insert(req.params.module, req.params.id, payload);
    res.json(doc);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.put("/api/documents/:docId", requireAuth, async (req, res) => {
  try {
    const doc = await db.documents.update(req.params.docId, req.body);

    if (!doc) {
      return res.status(404).json({ error: "Document not found" });
    }

    res.json(doc);
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.delete("/api/documents/:docId", requireAuth, async (req, res) => {
  try {
    const deleted = await db.documents.delete(req.params.docId);
    res.json({ ok: deleted });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

/* ---------------- Start server ---------------- */

app.listen(CONFIG.PORT, async () => {
  console.log(`\n✅ GuidancePlusNI CRM Server running on http://localhost:${CONFIG.PORT}`);
  console.log(`📧 Gmail connected: ${isConnected()}`);

  console.log("\nAPI endpoints:");
  console.log("  POST /api/auth/login");
  console.log("  GET  /api/status");
  console.log("  GET  /api/gmail/status");
  console.log("  GET  /auth/gmail");
  console.log("  POST /api/import/preview");
  console.log("  POST /api/import/excel");
  console.log("  POST /api/import/documents");
  console.log("  GET  /api/emails");
  console.log("  GET  /api/immigration");
  console.log("  GET  /api/student");
  console.log("  GET  /api/lead");
  console.log("  GET  /api/employer");
  console.log("  GET  /api/dashboard/stats\n");

  if (isConnected()) {
    oauth2Client.setCredentials(loadTokens());

    console.log(
      "📬 Starting Gmail polling every",
      CONFIG.POLL_INTERVAL_MS / 1000,
      "seconds…"
    );

    await fetchGmailEmails();
    setInterval(fetchGmailEmails, CONFIG.POLL_INTERVAL_MS);
  } else {
    console.log("⚠️ Gmail not connected. Open the CRM and click 'Connect Gmail'.\n");
  }
});