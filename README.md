# GuidancePlusNI CRM — Setup Guide

## What you need
- Node.js 18+ installed (https://nodejs.org)
- Your Google Cloud project with Gmail API enabled
- Your Google OAuth Client ID and Secret
- (Optional) Azure OpenAI credentials for AI auto-reply

---

## Step 1 — Install dependencies

Open a terminal in this folder and run:

```bash
npm install
```

---

## Step 2 — Add your Google credentials

**Create a `.env` file** in this folder (copy from `.env.example`):

```
GOOGLE_CLIENT_ID=your-client-id-here.apps.googleusercontent.com
GOOGLE_CLIENT_SECRET=GOCSPX-your-secret-here
AZURE_API_KEY=your-azure-key (optional)
AZURE_RESOURCE_NAME=your-resource-name (optional)
AZURE_DEPLOYMENT_NAME=your-deployment-name (optional)
```

---

## Step 3 — Add the redirect URI in Google Cloud Console

This is the most important step. Without it, the OAuth login will fail.

1. Go to https://console.cloud.google.com
2. Select your project
3. Go to **APIs & Services → Credentials**
4. Click on your OAuth 2.0 Client ID
5. Under **Authorised Redirect URIs**, click **Add URI**
6. Add exactly:  `http://localhost:3001/auth/gmail/callback`
7. Click **Save**

---

## Step 4 — Start the server

```bash
node server.js
```

You should see:
```
✅ GuidancePlusNI CRM Server running on http://localhost:3001
📧 Gmail connected: false
⚠️  Gmail not connected. Open the CRM and click 'Connect Gmail'.
```

---

## Step 5 — Connect Gmail from the CRM

1. Open the CRM frontend in your browser
2. Click **Email Inbox** in the left sidebar
3. Click the **Connect Gmail** button
4. A Google login popup will appear — sign in with your firm's Gmail account
5. Grant the permissions (read emails + send emails)
6. The popup closes automatically and your inbox starts loading

Once connected, the server polls Gmail every 60 seconds for new emails.
They appear automatically in the CRM inbox.

---

## How it works

```
Gmail Account
     │
     │  (every 60 seconds)
     ▼
Node.js Server  ──────────────────────────────────────────────
     │                                                        │
     │  GET /api/emails          Returns inbox emails         │
     │  POST /api/emails/:id/generate-reply  AI reply        │
     │  POST /api/emails/:id/send-reply      Send via Gmail  │
     │                                                        │
     ▼                                                        │
CRM Frontend (.jsx)  ◄────────────────────────────────────────
```

---

## Troubleshooting

| Problem | Solution |
|---------|----------|
| "redirect_uri_mismatch" error | Add `http://localhost:3001/auth/gmail/callback` to Authorised Redirect URIs in Google Cloud Console |
| "Backend server not running" in CRM | Run `node server.js` in this folder |
| Emails not appearing | Click "Refresh Now" in the inbox, or wait 60 seconds |
| AI reply button greyed out | Add Azure OpenAI credentials to `.env` |
| Port 3001 already in use | Change `PORT: 3001` to another port like `3002` in server.js, and update `const API = "http://localhost:3001"` in the CRM frontend |

---

## Files in this folder

| File | Purpose |
|------|---------|
| `server.js` | Main backend server |
| `package.json` | Node.js dependencies |
| `.env` | Your secret credentials (you create this) |
| `.env.example` | Template showing what goes in .env |
| `gmail_tokens.json` | Auto-created after Gmail login — stores OAuth tokens |
| `emails.json` | Auto-created — stores fetched emails |
