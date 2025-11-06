// server.js — Inhaca Activation (with diagnostics)
// Uses env vars: SHEET_ID, SA_JSON, PORT

import express from "express";
import { GoogleSpreadsheet } from "google-spreadsheet";

const app = express();

// --- 1) Config from environment ---
const SHEET_ID = process.env.SHEET_ID;  // the long id between /d/ and /edit in your sheet URL
const SA_JSON  = process.env.SA_JSON;   // full content of serviceAccount.json as a single JSON string
const PORT     = process.env.PORT || 10000;

if (!SHEET_ID || !SA_JSON) {
  console.error("❌ Missing SHEET_ID or SA_JSON env vars. Set them in Render → Settings → Environment.");
  process.exit(1);
}

let creds;
try {
  creds = JSON.parse(SA_JSON);
} catch (e) {
  console.error("❌ SA_JSON is not valid JSON. Please paste your entire serviceAccount.json content.", e);
  process.exit(1);
}

const doc = new GoogleSpreadsheet(SHEET_ID);

// --- 2) Utilities ---
async function setupSheet() {
  // Auth + load sheet info (called on each request for reliability)
  await doc.useServiceAccountAuth(creds);
  await doc.loadInfo();
  const sheet = doc.sheetsByTitle["Licenses"]; // tab must be named exactly 'Licenses'
  if (!sheet) throw new Error("Licenses sheet not found (tab name must be 'Licenses').");
  return sheet;
}

function page(html) {
  return `
  <!doctype html>
  <html lang="en">
    <head>
      <meta charset="utf-8" />
      <meta name="viewport" content="width=device-width,initial-scale=1" />
      <title>Inhaca License Activation</title>
      <style>
        :root { color-scheme: light dark; }
        body { font-family: system-ui, -apple-system, Segoe UI, Roboto, Arial, sans-serif; margin: 0; }
        .wrap { max-width: 640px; margin: 48px auto; padding: 0 16px; line-height: 1.5; }
        .emoji { font-size: 48px; text-align: center; margin-bottom: 8px; }
        h2 { text-align: center; margin: 8px 0 6px; }
        p { margin: 0 0 14px; color: #444; }
        hr { border: 0; height: 1px; background: #eee; margin: 18px 0; }
        .muted { color: #666; font-size: 13px; }
        .center { text-align: center; }
      </style>
    </head>
    <body><div class="wrap">${html}</div></body>
  </html>`;
}

// --- 3) Routes ---

// Home (quick sanity check)
app.get("/", (_req, res) => {
  res.send(page(`
    <div class="emoji">🌊</div>
    <h2>Inhaca Sub Diving Services</h2>
    <p class="center">Activation server is online.</p>
    <hr />
    <p class="muted center">Use your emailed link to activate your license.</p>
  `));
});

// Health check (diagnostics): proves we can reach the sheet
app.get("/health", async (_req, res) => {
  try {
    console.log("[Health] Setting up sheet…");
    const sheet = await setupSheet();
    console.log("[Health] Sheet loaded:", sheet.title);
    const rows = await sheet.getRows({ limit: 1 });
    console.log("[Health] Sample rows loaded:", rows.length);
    res.send(page(`
      <div class="emoji">🩺</div>
      <h2>Health OK</h2>
      <p class="center">
        Sheet: <strong>${sheet.title}</strong><br/>
        Sample rows loaded: ${rows.length}
      </p>
    `));
  } catch (e) {
    console.error("[Health] Error:", e);
    res.status(500).send(page(`
      <div class="emoji">❌</div>
      <h2>Health error</h2>
      <p>${(e && e.message) ? e.message : "Unknown error"}</p>
    `));
  }
});

// Activation endpoint
app.get("/activate", async (req, res) => {
  try {
    const token = (req.query.token || "").toString().trim();
    console.log("[Activate] Incoming token:", token);

    if (!token) {
      console.log("[Activate] Missing token");
      return res.status(400).send(page(`
        <div class="emoji">⚠️</div>
        <h2>Missing token</h2>
        <p>Please open the exact link sent to your email.</p>
      `));
    }

    console.log("[Activate] Setting up sheet…");
    const sheet = await setupSheet();
    console.log("[Activate] Sheet loaded:", sheet.title);
    const rows  = await sheet.getRows();
    console.log("[Activate] Rows count:", rows.length);

    // Your Licenses headers must be exactly:
    // Name | Email | Product | Token | Status | Expires | Activated
    const row = rows.find(r => (r.Token || "").toString().trim() === token);
    console.log("[Activate] Match found?", !!row);

    if (!row) {
      return res.status(400).send(page(`
        <div class="emoji">❌</div>
        <h2>Invalid or expired link</h2>
        <p>We couldn’t find this activation token. Please contact support to issue a new link.</p>
      `));
    }

    // Optional expiry
    const now = new Date();
    if (row.Expires) {
      const exp = new Date(row.Expires);
      if (!isNaN(exp.getTime()) && exp < now) {
        console.log("[Activate] Token expired at:", row.Expires);
        return res.status(400).send(page(`
          <div class="emoji">⏰</div>
          <h2>Link expired</h2>
          <p>Please contact support for a fresh activation link.</p>
        `));
      }
    }

    // Already activated?
    const currentStatus = (row.Status || "").toString().toLowerCase();
    if (currentStatus === "activated") {
      console.log("[Activate] Already activated");
      return res.status(400).send(page(`
        <div class="emoji">ℹ️</div>
        <h2>Already activated</h2>
        <p>This license has already been activated.</p>
      `));
    }

    // Mark as activated
    row.Status    = "activated";
    row.Activated = now.toISOString();
    await row.save();
    console.log("[Activate] Saved activation at:", row.Activated);

    const name = (row.Name || "client").toString();
    const product = (row.Product || "your product").toString();

    return res.send(page(`
      <div class="emoji">✅</div>
      <h2>Activation complete!</h2>
      <p class="center">Hello <strong>${name}</strong>, your <strong>${product}</strong> license is now active.</p>
      <hr />
      <p class="muted center">You may close this page. If you need help, just reply to the email that contained your link.</p>
    `));
  } catch (err) {
    console.error("Activation error:", err);
    return res.status(500).send(page(`
      <div class="emoji">🚧</div>
      <h2>Server error</h2>
      <p>Something went wrong. Please try again later or contact support.</p>
    `));
  }
});

// --- 4) Start server ---
app.listen(PORT, () => {
  console.log(`🔈 Activation server running on port ${PORT}`);
});
