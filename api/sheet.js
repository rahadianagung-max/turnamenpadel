const { google } = require("googleapis");

// Cache the JWT auth client + Sheets client at module scope. A warm serverless
// container reuses these across invocations, so we stop building a new JWT (and
// re-fetching an OAuth token) on every getSheets() call. The JWT refreshes its own
// access token internally when it expires, so caching the instance is safe.
let _authClient = null, _sheetsClient = null;
function getAuth() {
  if (_authClient) return _authClient;
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  let key = process.env.GOOGLE_PRIVATE_KEY || "";

  // Menghapus tanda kutip ganda di awal/akhir jika Vercel menambahkannya
  key = key.replace(/^"|"$/g, '');
  // Memaksa format baris baru (enter) menjadi benar
  key = key.replace(/\\n/g, "\n");

  _authClient = new google.auth.JWT(email, null, key, [
    "https://www.googleapis.com/auth/spreadsheets",
  ]);
  return _authClient;
}

function getSheets() {
  if (_sheetsClient) return _sheetsClient;
  // Switch: when Supabase env vars are present, route all "Sheets" access to
  // Supabase via ./_supasheets. Otherwise keep using Google Sheets as before
  // (safe on/off switch — nothing changes until the env vars are set).
  if (process.env.SUPABASE_URL && process.env.SUPABASE_SERVICE_KEY) {
    _sheetsClient = guardInitialRows(require("./_supasheets").makeSupabaseSheets());
    return _sheetsClient;
  }
  _sheetsClient = guardInitialRows(wrapSheetsRetry(google.sheets({ version: "v4", auth: getAuth() })));
  return _sheetsClient;
}
// An "INITIAL" ELO_Log row seeds a NEW player's starting rating. Many flows
// (registration, imports, check-in, passport claim…) decide "new" by looking at
// the Players tab only, but plenty of rated players have ELO history without a
// Players row, so those flows re-seeded them and reset a real rating (e.g. 1523
// back to 1200). Guard every ELO_Log append in one place: drop INITIAL rows for
// names that already have rated (non-INITIAL) history. Deliberate re-levels use
// CURATION rows and are not affected.
function guardInitialRows(s) {
  try {
    const v = s && s.spreadsheets && s.spreadsheets.values;
    if (!v || v.__initGuard) return s;
    const origAppend = v.append.bind(v), origGet = v.get.bind(v);
    v.append = async (req) => {
      const range = String((req && req.range) || "");
      const vals = req && req.requestBody && req.requestBody.values;
      if (!range.startsWith(TABS.elo_log + "!") || !Array.isArray(vals) || !vals.some((r) => r && r[0] === "INITIAL")) return origAppend(req);
      const er = await origGet({ spreadsheetId: req.spreadsheetId, range: `${TABS.elo_log}!A2:B` });
      const rated = new Set();
      for (const r of (er.data.values || [])) if (r[1] && r[0] !== "INITIAL") rated.add(normName(r[1]));
      const keep = vals.filter((r) => !(r && r[0] === "INITIAL" && rated.has(normName(r[1]))));
      if (keep.length !== vals.length) console.warn("[elo] skipped INITIAL for already-rated:", vals.filter((r) => !keep.includes(r)).map((r) => r[1]).join(", "));
      if (!keep.length) return { data: {} };
      return origAppend({ ...req, requestBody: { ...req.requestBody, values: keep } });
    };
    v.__initGuard = true;
  } catch (e) { /* fall back to the unguarded client */ }
  return s;
}
// Wrap every Sheets values.* / spreadsheets.* call in withSheetsRetry so transient
// 429 (rate limit) / 5xx / dropped-socket errors back off and retry instead of
// surfacing as a request error. Applies platform-wide (all ~230 call sites) in one
// place. Idempotent per client; falls back to the raw client if patching fails.
function wrapSheetsRetry(s) {
  try {
    const v = s && s.spreadsheets && s.spreadsheets.values;
    if (v && !v.__retry) {
      for (const m of ["get", "batchGet", "update", "append", "clear", "batchUpdate"]) {
        if (typeof v[m] === "function") { const orig = v[m].bind(v); v[m] = (...a) => withSheetsRetry(() => orig(...a)); }
      }
      v.__retry = true;
    }
    const sp = s && s.spreadsheets;
    if (sp && !sp.__retry) {
      for (const m of ["get", "batchUpdate"]) {
        if (typeof sp[m] === "function") { const orig = sp[m].bind(sp); sp[m] = (...a) => withSheetsRetry(() => orig(...a)); }
      }
      sp.__retry = true;
    }
  } catch (e) { /* fall back to the unwrapped client */ }
  return s;
}

// Retry a Google Sheets call on transient failures (rate limits / 5xx / dropped
// sockets). Score writes are the hottest path during a live tournament and are
// the ones admins reported "failing randomly" — a few backed-off retries turn
// most of those transient blips into a silent success. Non-transient errors
// (e.g. 400/403/404) are re-thrown immediately so real bugs aren't masked.
async function withSheetsRetry(fn, tries = 3) {
  let lastErr;
  for (let i = 0; i < tries; i++) {
    try {
      return await fn();
    } catch (e) {
      lastErr = e;
      const code = e && (e.code || (e.response && e.response.status));
      const transient =
        code === 429 || code === 500 || code === 502 || code === 503 || code === 504 ||
        e.code === "ECONNRESET" || e.code === "ETIMEDOUT" || e.code === "EAI_AGAIN" ||
        /rate limit|quota|timeout|socket hang up/i.test(String(e && e.message));
      if (!transient || i === tries - 1) throw e;
      await new Promise((r) => setTimeout(r, 400 * Math.pow(2, i))); // 400ms, 800ms
    }
  }
  throw lastErr;
}

// Drive auth (adds drive scope) + image upload for registration photos / payment proofs.
function getDriveAuth() {
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  let key = (process.env.GOOGLE_PRIVATE_KEY || "").replace(/^"|"$/g, "").replace(/\\n/g, "\n");
  return new google.auth.JWT(email, null, key, [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
  ]);
}
function getDrive() { return google.drive({ version: "v3", auth: getDriveAuth() }); }
async function driveUploadImage(dataUrl, filename, folderId) {
  if (!dataUrl) return "";
  const m = /^data:(image\/[\w.+-]+);base64,([\s\S]+)$/.exec(String(dataUrl));
  if (!m) return "";
  const { Readable } = require("stream");
  const mime = m[1], buf = Buffer.from(m[2], "base64");
  const drive = getDrive();
  const res = await drive.files.create({
    requestBody: { name: filename, ...(folderId ? { parents: [folderId] } : {}) },
    media: { mimeType: mime, body: Readable.from(buf) },
    fields: "id",
    supportsAllDrives: true,
  });
  const id = res.data.id;
  try { await drive.permissions.create({ fileId: id, requestBody: { role: "reader", type: "anyone" }, supportsAllDrives: true }); } catch (e) {}
  return `https://drive.google.com/uc?export=view&id=${id}`;
}
// Normalise a Google Drive viewer link (open?id=… or /file/d/…/view) into a URL
// that actually renders in an <img>. Form-upload photos arrive as viewer links,
// which load an HTML page, not the image. Non-Drive URLs (Supabase/imgbb) pass
// through unchanged. Rendering still needs the Drive file to be link-viewable.
function driveThumb(u) {
  const s = String(u || "").trim();
  if (!s || !/drive\.google\.com|docs\.google\.com/.test(s)) return s;
  const m = s.match(/\/d\/([-\w]{20,})/) || s.match(/[?&]id=([-\w]{20,})/);
  return m ? `https://drive.google.com/thumbnail?id=${m[1]}&sz=w1000` : s;
}

// Upload a base64 data URL to imgbb (same host the player passport uses for
// profile photos). Needs process.env.IMGBB_API_KEY. Returns a hotlinkable URL.
async function imgbbUpload(dataUrl, name) {
  const key = process.env.IMGBB_API_KEY;
  if (!key) throw new Error("IMGBB_API_KEY not set");
  const m = /^data:image\/[\w.+-]+;base64,([\s\S]+)$/.exec(String(dataUrl || ""));
  if (!m) throw new Error("invalid image data");
  const params = new URLSearchParams();
  params.set("key", key);
  params.set("image", m[1]);            // base64 without the data: prefix
  if (name) params.set("name", name);
  const res = await fetch("https://api.imgbb.com/1/upload", { method: "POST", body: params });
  const j = await res.json().catch(() => ({}));
  if (!res.ok || !j || !j.success || !j.data) throw new Error((j && j.error && j.error.message) || `imgbb HTTP ${res.status}`);
  return j.data.display_url || j.data.url || (j.data.image && j.data.image.url) || "";
}

// Upload a base64 image data URL to Supabase Storage (our own infra — no
// third-party rate limits). Uses the service key over the Storage REST API
// (no SDK). Ensures a public bucket exists, then returns the public URL.
async function supabaseUpload(dataUrl, name) {
  const base = String(process.env.SUPABASE_URL || "").replace(/\/+$/, "");
  const key = process.env.SUPABASE_SERVICE_KEY;
  if (!base || !key) throw new Error("SUPABASE_URL / SUPABASE_SERVICE_KEY not set");
  const m = /^data:(image\/[\w.+-]+);base64,([\s\S]+)$/.exec(String(dataUrl || ""));
  if (!m) throw new Error("invalid image data");
  const mime = m[1], buf = Buffer.from(m[2], "base64");
  const ext = (mime.split("/")[1] || "jpg").replace("jpeg", "jpg").replace("+xml", "").replace("svg", "svg");
  const bucket = process.env.SUPABASE_BUCKET || "uploads";
  const safe = String(name || "img").replace(/\.[a-z0-9]+$/i, "").replace(/[^a-zA-Z0-9._-]+/g, "_").slice(0, 60) || "img";
  const objectPath = `${safe}_${Date.now()}.${ext}`;
  const hdr = { Authorization: `Bearer ${key}`, apikey: key };
  const put = () => fetch(`${base}/storage/v1/object/${bucket}/${objectPath}`, {
    method: "POST", headers: { ...hdr, "Content-Type": mime, "x-upsert": "true", "cache-control": "31536000" }, body: buf,
  });
  let res = await put();
  if (res.status === 400 || res.status === 404) {
    // Bucket likely missing → create a public bucket, then retry once.
    await fetch(`${base}/storage/v1/bucket`, { method: "POST", headers: { ...hdr, "Content-Type": "application/json" },
      body: JSON.stringify({ id: bucket, name: bucket, public: true, file_size_limit: 15728640 }) }).catch(() => {});
    res = await put();
  }
  if (!res.ok) { const t = await res.text().catch(() => ""); throw new Error(`supabase storage ${res.status}: ${t.slice(0, 200)}`); }
  return `${base}/storage/v1/object/public/${bucket}/${objectPath}`;
}

// Send a transactional email via Brevo (https://api.brevo.com). Uses global fetch.
async function sendBrevoEmail(to, subject, htmlContent) {
  const key = String(process.env.BREVO_API_KEY || "").trim();
  const sender = String(process.env.BREVO_SENDER_EMAIL || "").trim();
  if (!key || !sender) throw new Error("Email service not configured (BREVO_API_KEY / BREVO_SENDER_EMAIL)");
  const resp = await fetch("https://api.brevo.com/v3/smtp/email", {
    method: "POST",
    headers: { "api-key": key, "Content-Type": "application/json", "accept": "application/json" },
    body: JSON.stringify({
      sender: { email: sender, name: process.env.BREVO_SENDER_NAME || "TurnamenPadel" },
      to: [{ email: to }],
      subject,
      htmlContent,
    }),
  });
  if (!resp.ok) {
    let msg = `HTTP ${resp.status}`;
    try { const j = await resp.json(); if (j && j.message) msg = j.message; } catch (e) {}
    throw new Error(`Email send failed: ${msg}`);
  }
  return true;
}
// Internal alert to the site owner. Best-effort: never breaks the request flow.
// Sends to every channel that is configured (Telegram and/or email).
function ownerEmail() { return String(process.env.NOTIFY_EMAIL || "rahadianagung@gmail.com").trim(); }
function escHtml(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
function htmlToText(html) {
  return String(html || "")
    .replace(/<\s*br\s*\/?>/gi, "\n").replace(/<\/(p|h1|h2|h3|div)>/gi, "\n").replace(/<[^>]+>/g, "")
    .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/\n{3,}/g, "\n\n").trim();
}
// Telegram push via Bot API. Needs TELEGRAM_BOT_TOKEN + TELEGRAM_CHAT_ID.
async function sendTelegram(text) {
  const token = String(process.env.TELEGRAM_BOT_TOKEN || "").trim();
  const chatId = String(process.env.TELEGRAM_CHAT_ID || "").trim();
  if (!token || !chatId) return false;
  const resp = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ chat_id: chatId, text: text.slice(0, 3900), disable_web_page_preview: true }),
  });
  if (!resp.ok) { let m = `HTTP ${resp.status}`; try { const j = await resp.json(); if (j && j.description) m = j.description; } catch (e) {} throw new Error(m); }
  return true;
}
async function notifyOwner(subject, html) {
  if (process.env.TELEGRAM_BOT_TOKEN && process.env.TELEGRAM_CHAT_ID) {
    try { await sendTelegram(subject + "\n\n" + htmlToText(html)); } catch (e) { console.error("notify telegram failed:", e && e.message); }
  }
  if (process.env.BREVO_API_KEY && process.env.BREVO_SENDER_EMAIL) {
    try { await sendBrevoEmail(ownerEmail(), subject, html); } catch (e) { console.error("notify email failed:", e && e.message); }
  }
}

// "Run your tournament" contact form -> a dedicated Tournament_Leads tab
// (self-bootstrapping on first submit).
async function ensureLeadsTab(sheets) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  if (existing.includes(TABS.leads)) return;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title: TABS.leads } } }] },
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.leads}!A1`, valueInputOption: "RAW",
    requestBody: { values: [[
      "Timestamp", "Name", "WhatsApp", "Email", "Tournament_Date", "Participants",
      "Category", "Venue", "City", "Package", "Notes", "Status",
      "Tournament_Days", "Hours_Per_Day", "Courts",
    ]] },
  });
}
async function submitLead(body) {
  const name = String(body.name || "").trim();
  const whatsapp = String(body.whatsapp || "").trim();
  if (!name || !whatsapp) return respond(400, { error: "Name and WhatsApp are required" });
  const sheets = getSheets();
  await ensureLeadsTab(sheets);
  const now = new Date().toISOString();
  const category = Array.isArray(body.category) ? body.category.join(", ") : String(body.category || "");
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.leads}!A:O`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[
      now, name, whatsapp, String(body.email || ""), String(body.date || ""),
      String(body.participants || ""), category, String(body.venue || ""), String(body.city || ""),
      String(body.package || ""), String(body.notes || ""), "new",
      String(body.days || ""), String(body.hours || ""), String(body.courts || ""),
    ]] },
  });
  await notifyOwner(
    `🔥 Hot lead — Run your tournament: ${name}`,
    `<h2>New "Run your tournament" lead</h2>` +
    `<p><b>Name:</b> ${escHtml(name)}<br>` +
    `<b>WhatsApp:</b> ${escHtml(whatsapp)}<br>` +
    `<b>Email:</b> ${escHtml(String(body.email || ""))}<br>` +
    `<b>Date:</b> ${escHtml(String(body.date || "-"))}<br>` +
    `<b>Participants:</b> ${escHtml(String(body.participants || "-"))}<br>` +
    `<b>Category:</b> ${escHtml(category || "-")}<br>` +
    `<b>Venue:</b> ${escHtml(String(body.venue || "-"))}<br>` +
    `<b>City:</b> ${escHtml(String(body.city || "-"))}<br>` +
    `<b>Package:</b> ${escHtml(String(body.package || "-"))}<br>` +
    `<b>Notes:</b> ${escHtml(String(body.notes || "-"))}</p>` +
    `<p style="color:#888;font-size:12px">${escHtml(now)}</p>`
  );
  return respond(200, { success: true });
}

// Simple "Contact us" lead from the homepage — name, email, phone (all
// required). Stored in the Tournament_Leads tab + Telegram/email notify.
async function submitContact(body) {
  const name = String((body && body.name) || "").trim();
  const email = String((body && body.email) || "").trim();
  const phone = String((body && body.phone) || "").trim();
  if (!name || !email || !phone) return respond(400, { error: "Nama, email, dan nomor HP wajib diisi." });
  if (!/.+@.+\..+/.test(email)) return respond(400, { error: "Email tidak valid." });
  const sheets = getSheets(); await ensureLeadsTab(sheets);
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.leads}!A:O`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[ now, name, phone, email, "", "", "", "", "", "", "Contact Us (home)", "new", "", "", "" ]] },
  });
  await notifyOwner(
    `🔔 New contact lead — ${name}`,
    `<h2>New contact — TurnamenPadel</h2>` +
    `<p><b>Name:</b> ${escHtml(name)}<br>` +
    `<b>Email:</b> ${escHtml(email)}<br>` +
    `<b>Phone:</b> ${escHtml(phone)}</p>` +
    `<p style="color:#888;font-size:12px">${escHtml(now)}</p>`
  );
  return respond(200, { success: true });
}

// Tournament Time Calculator lead capture. Two self-bootstrapping tabs:
// Calculator_Leads (email gate) and Calculator_Results (computed estimate + intent).
const CALC_LEADS_HEADER = ["Timestamp", "Lead_ID", "Name", "Email", "Source", "User_Agent", "Status"];
const CALC_RESULTS_HEADER = [
  "Timestamp", "Lead_ID", "Name", "Email", "Mode", "Format_Priority", "Input_Unit",
  "Target_Pairs", "Hours_Available", "Courts", "Court_Rate_Per_Hour", "Total_Pairs",
  "Total_Players", "Categories_Count", "Categories_Detail", "Total_Matches",
  "Total_Duration_Min", "Total_Duration_Label", "Court_Hours_Optimal", "Court_Hours_Full",
  "Estimated_Court_Cost", "Potential_Saving", "Has_Bye", "Options_Considered",
  "Services_Requested", "Rules_Ref", "Interested_In_Management", "Status",
];
async function ensureTabWithHeader(sheets, title, header) {
  const end = colLetters(header.length); // correct even past column Z (e.g. AA/AB)
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const found = (meta.data.sheets || []).find((s) => s.properties.title === title);
  if (!found) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title } } }] },
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${title}!A1:${end}1`, valueInputOption: "RAW", requestBody: { values: [header] },
    });
    return;
  }
  // Tab exists — make sure row 1 is the header. Repairs older tabs that were left
  // header-less (e.g. a >26-column header that failed to write on first create).
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${title}!A1:${end}1` });
  const row1 = (r.data.values && r.data.values[0]) || [];
  if ((row1[0] || "") === header[0]) return; // header already present
  if (row1.some((c) => String(c || "").trim() !== "")) {
    // row 1 holds data — push everything down one row, then write the header on top
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: SHEET_ID,
      requestBody: { requests: [{ insertDimension: { range: { sheetId: found.properties.sheetId, dimension: "ROWS", startIndex: 0, endIndex: 1 }, inheritFromBefore: false } }] },
    });
  }
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${title}!A1:${end}1`, valueInputOption: "RAW", requestBody: { values: [header] },
  });
}
async function calcGate(body) {
  const name = String((body && body.name) || "").trim();
  const email = String((body && body.email) || "").trim();
  if (!name || !email) return respond(400, { error: "name and email required" });
  const sheets = getSheets();
  await ensureTabWithHeader(sheets, TABS.calc_leads, CALC_LEADS_HEADER);
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.calc_leads}!A:G`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[
      new Date().toISOString(), String((body && body.lead_id) || ""), name, email,
      String((body && body.source) || "turnamenpadel.com/calculator"),
      String((body && body.user_agent) || "").slice(0, 400), "GATE",
    ]] },
  });
  return respond(200, { success: true });
}
async function calcResult(body) {
  const b = body || {};
  const email = String(b.email || "").trim();
  if (!email) return respond(400, { error: "email required" });
  const sheets = getSheets();
  await ensureTabWithHeader(sheets, TABS.calc_results, CALC_RESULTS_HEADER);
  // Light per-email rate limit: max 20 result rows per rolling hour.
  try {
    const cutoff = Date.now() - 3600 * 1000;
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.calc_results}!A2:D` });
    const recent = (r.data.values || []).filter((x) => (x[3] || "").trim().toLowerCase() === email.toLowerCase() && Date.parse(x[0] || "") >= cutoff).length;
    if (recent >= 20) return respond(200, { success: true, skipped: "rate_limited" });
  } catch (e) { /* if the read fails, still record the row below */ }
  const interested = b.interested_in_management === true || b.interested_in_management === "true";
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.calc_results}!A:AB`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[
      new Date().toISOString(), String(b.lead_id || ""), String(b.name || ""), email,
      String(b.mode || ""), String(b.format_priority || ""), String(b.input_unit || ""),
      b.target_pairs == null ? "" : String(b.target_pairs), b.hours_available == null ? "" : String(b.hours_available),
      b.courts == null ? "" : String(b.courts), b.court_rate_per_hour == null ? "" : String(b.court_rate_per_hour),
      b.total_pairs == null ? "" : String(b.total_pairs), b.total_players == null ? "" : String(b.total_players),
      b.categories_count == null ? "" : String(b.categories_count), String(b.categories_detail || ""),
      b.total_matches == null ? "" : String(b.total_matches), b.total_duration_min == null ? "" : String(b.total_duration_min),
      String(b.total_duration_label || ""), b.court_hours_optimal == null ? "" : String(b.court_hours_optimal),
      b.court_hours_full == null ? "" : String(b.court_hours_full), b.estimated_court_cost == null ? "" : String(b.estimated_court_cost),
      b.potential_saving == null ? "" : String(b.potential_saving), b.has_bye ? "TRUE" : "FALSE",
      String(b.options_considered || ""), String(b.services_requested || ""),
      String(b.rules_ref || ""), interested ? "TRUE" : "FALSE", interested ? "HOT" : "NEW",
    ]] },
  });
  if (interested) {
    await notifyOwner(
      `🔥 Hot lead — Calculator: ${String(b.name || email)}`,
      `<h2>Calculator lead interested in management/services</h2>` +
      `<p><b>Name:</b> ${escHtml(String(b.name || "-"))}<br>` +
      `<b>Email:</b> ${escHtml(email)}<br>` +
      `<b>Players:</b> ${escHtml(String(b.total_players || "-"))} · <b>Pairs:</b> ${escHtml(String(b.total_pairs || "-"))}<br>` +
      `<b>Courts:</b> ${escHtml(String(b.courts || "-"))} · <b>Hours:</b> ${escHtml(String(b.hours_available || "-"))}<br>` +
      `<b>Est. court cost:</b> ${escHtml(String(b.estimated_court_cost || "-"))}<br>` +
      `<b>Services requested:</b> ${escHtml(String(b.services_requested || "-"))}</p>`
    );
  }
  return respond(200, { success: true });
}
// One-shot header repair, safe to hit from a browser (GET). Ensures/repairs the
// Calculator_Leads & Calculator_Results header rows without adding any data.
async function calcEnsure() {
  const sheets = getSheets();
  await ensureTabWithHeader(sheets, TABS.calc_leads, CALC_LEADS_HEADER);
  await ensureTabWithHeader(sheets, TABS.calc_results, CALC_RESULTS_HEADER);
  return respond(200, { success: true, message: "Header tab Calculator_Leads & Calculator_Results dipastikan." });
}

// Group Draw ("spin the wheel") commit. Writes an audit trail to Draw_Results &
// Draw_Log (idempotent per draw_id) and — when a tournamentId is given — applies
// the drawn group distribution to Tournament_Groups so the scheduler can run.
function colLetters(n) { let s = ""; n = Math.max(1, n); while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
async function drawRewriteTab(sheets, title, header, drawIdIdx, drawId, newRows) {
  await ensureTabWithHeader(sheets, title, header);
  const end = colLetters(header.length);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${title}!A2:${end}` });
  const rows = r.data.values || [];
  const keep = rows.filter((x) => (x[drawIdIdx] || "") !== drawId); // idempotent: drop this draw_id
  const all = keep.concat(newRows);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${title}!A2:${end}` });
  if (all.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${title}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: all },
    });
  }
}
async function tDrawCommit(body) {
  const b = body || {};
  const drawId = String(b.draw_id || "").trim();
  if (!drawId) return respond(400, { error: "draw_id required" });
  const results = Array.isArray(b.results) ? b.results : [];
  const logs = Array.isArray(b.log) ? b.log : [];
  if (!results.length) return respond(400, { error: "results required" });
  const sheets = getSheets();
  const now = new Date().toISOString();
  const tid = String(b.tournament_id || "").trim();

  const resHeader = ["Timestamp", "Draw_ID", "Tournament_ID", "Tournament_Name", "Mode", "Groups", "Pairs_Per_Group", "Random_Key", "Random_Key_Hash", "Group", "Pot", "Pair_ID", "Player1", "Player2", "Rating", "Team_Name", "Status"];
  const resRows = results.map((x) => [
    now, drawId, tid, String(b.tournament_name || ""), String(b.mode || ""),
    String(b.groups || ""), String(b.pairs_per_group || ""), String(b.random_key || ""), String(b.random_key_hash || ""),
    String(x.group || ""), String(x.pot || ""), String(x.pair_id || ""), String(x.player1 || ""), String(x.player2 || ""),
    x.rating == null ? "" : String(x.rating), String(x.team_name || ""), String(x.status || ""),
  ]);
  const logHeader = ["Timestamp", "Draw_ID", "Tournament_ID", "N", "Pot", "Group", "Pair_ID", "At"];
  const logRows = logs.map((l) => [now, drawId, tid, String(l.n || ""), String(l.pot || ""), String(l.group || ""), String(l.pair_id || ""), String(l.at || "")]);

  await drawRewriteTab(sheets, TABS.draw_results, resHeader, 1, drawId, resRows);
  await drawRewriteTab(sheets, TABS.draw_log, logHeader, 1, drawId, logRows);

  // Optional: apply the drawn distribution to the tournament's groups so the
  // engine's Berger scheduler can run without a manual re-draw.
  let groupsApplied = 0;
  if (tid) {
    try {
      const tr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:C` });
      const trow = (tr.data.values || []).find((x) => x[0] === tid);
      const category = trow ? (trow[2] || "") : "";
      const newRows = results.map((x) => [tid, category, String(x.group || ""), String(x.pair_id || ""), String(x.player1 || ""), String(x.player2 || ""), x.rating == null ? "" : String(x.rating), String(x.team_name || "")]);
      await rewriteGroups(sheets, tid, newRows);
      groupsApplied = newRows.length;
    } catch (e) { console.error("draw group apply:", e); }
  }
  return respond(200, { success: true, results: resRows.length, groupsApplied });
}

const SHEET_ID = process.env.GOOGLE_SHEET_ID;

const TABS = {
  players: "Players",
  sessions: "Sessions",
  elo_log: "ELO_Log",
  venues: "Venues",
  admins: "Admins",
  claims: "Claims",
  playrank_active: "PlayRank_Active",
  t_events: "Tournament_Events",
  t_tournaments: "Tournaments",
  t_entrants: "Tournament_Entrants",
  t_groups: "Tournament_Groups",
  t_matches: "Tournament_Matches",
  t_form: "Form_Responses",
  reg_forms: "RegForms",
  registrations: "Registrations",
  reg_claims: "RegClaims",
  appeals: "Appeals",
  leads: "Tournament_Leads",
  tracked_events: "Tracked_Events",
  upcoming: "Upcoming",
  calc_leads: "Calculator_Leads",
  calc_results: "Calculator_Results",
  draw_results: "Draw_Results",
  draw_log: "Draw_Log",
  t_archive: "Tournament_Archive",
  mexicano: "Mexicano",
  achievements: "Achievements",
};
const T_ARCHIVE_HEADER = ["Archived_At", "Event_ID", "Source_Tab", "Row_JSON"];
const MEX_HEADER = ["Mexicano_ID", "Slug", "Data_JSON", "Updated_At"];

const headers = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "Content-Type, Authorization",
  "Access-Control-Allow-Methods": "GET, POST, PUT, DELETE, OPTIONS",
  "Content-Type": "application/json",
};

function respond(statusCode, data, extraHeaders) {
  return {
    statusCode,
    headers: extraHeaders ? { ...headers, ...extraHeaders } : headers,
    body: JSON.stringify(data)
  };
}

// ==============================================================
// TOURNAMENT HELPERS (Phase 1)
// ==============================================================
const LEVEL_ELO = {
  beginner: 600, upper_beginner: 900, lower_bronze: 1200, bronze: 1500,
  upper_bronze: 1800, silver: 2100, gold: 2500, platinum: 3000,
  // "Open" = kategori terbuka; pemain baru mulai dari ELO Bronze (1500).
  // Tetap tanpa batas eligibility (tidak masuk TIER_ORDER → levelBounds null).
  open: 1500,
};
function levelToElo(level) {
  const s = String(level || "").toLowerCase().trim().replace(/\s+/g, "_");
  if (LEVEL_ELO[s] != null) return LEVEL_ELO[s];
  // Custom "Other" category: the Level column may hold a raw ELO number chosen
  // by the admin (mis. "1350"). Use it directly; fall back to 1200 otherwise.
  const n = parseInt(s, 10);
  if (!isNaN(n) && n > 0) return n;
  return 1200;
}
function normName(s) {
  return String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
}
// Standardise a player name for storage: collapse spaces and capitalise only the first
// letter of each word ("jeffrey susanto" / "REINNAL DHO GULLA" -> "Jeffrey Susanto" /
// "Reinnal Dho Gulla"). Capitalises after space, hyphen, apostrophe and dot so
// "anne-marie" -> "Anne-Marie". Used only on WRITE to the DB; matching still uses normName.
function titleCaseName(s) {
  return String(s || "").trim().replace(/\s+/g, " ").toLowerCase()
    .replace(/(^|[\s\-'’.])([a-z])/g, (m, sep, ch) => sep + ch.toUpperCase());
}
// Platform-wide display rule: every tournament VIEW shows a player's Display_Name
// (Players col D), not the raw registered name. Editable entrant fields keep the
// raw name (needed for matching/ELO); only display labels are resolved here.
// Returns a Map(normName(rawName) -> displayName). Missing player -> raw name kept.
// Build the normName -> Display_Name map from Players rows (A2:D). Pure, so it can
// be fed from a batchGet instead of a separate read.
function buildDisplayMap(rows) {
  const map = new Map();
  for (const row of (rows || [])) { if (row[0]) map.set(normName(row[0]), String(row[3] || row[0])); }
  return map;
}
async function loadDisplayNames(sheets) {
  try {
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:D` });
    return buildDisplayMap(r.data.values);
  } catch (e) { return new Map(); /* Players tab optional */ }
}
function displayName(map, raw) { if (raw == null || raw === "") return raw || ""; return (map && map.get(normName(raw))) || raw; }
function displayPair(map, p1, p2) { return `${displayName(map, p1)} + ${displayName(map, p2)}`; }
// Merge a club/venue name into an existing comma-separated clubs string.
// Returns the new joined string, or null if the club was already present (no change).
function mergeClub(existing, clubName) {
  const list = String(existing || "").split(",").map((s) => s.trim()).filter(Boolean);
  if (list.some((c) => c.toLowerCase() === String(clubName).toLowerCase())) return null;
  list.push(clubName);
  return list.join(", ");
}
let __idSeq = 0;
function genId(prefix) {
  // Counter guarantees uniqueness within a single generation batch (one invocation),
  // even though Date.now() is identical for every match in that batch.
  __idSeq = (__idSeq + 1) & 0x7fffffff;
  const seq = __idSeq.toString(36);
  const rnd = Math.floor(Math.random() * 46656).toString(36).padStart(3, "0"); // 3 base36 chars
  return `${prefix}_${Date.now()}_${seq}${rnd}`;
}
// Balanced group sizes: target is a minimum-ish target (>=3), no max, no group below 3.
function computeGroupSizes(n, target) {
  target = Math.max(3, parseInt(target) || 4);
  if (n <= 0) return [];
  let g = Math.max(1, Math.ceil(n / target));
  while (g > 1 && Math.floor(n / g) < 3) g--;
  const base = Math.floor(n / g), rem = n % g, sizes = [];
  for (let i = 0; i < g; i++) sizes.push(base + (i < rem ? 1 : 0));
  return sizes;
}
function shuffle(arr) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; }
  return a;
}
function groupLabel(i) { return String.fromCharCode(65 + i); }
const CAT_CODE = {
  "men's doubles": "MD", "mens doubles": "MD", "md": "MD",
  "women's doubles": "WD", "womens doubles": "WD", "wd": "WD",
  "fixed mixed": "MIXED", "mixed": "MIXED",
};
function catCode(s) {
  return CAT_CODE[normName(s)] || String(s || "").toUpperCase().trim();
}
// Gender pemain BARU dari kategori turnamen: Women's/WD -> F, Men's/MD -> M.
// Mixed atau kategori lain (mis. Celebrity Open) -> "" (tidak ditebak).
function catGenderOf(category) {
  const u = String(category || "").toUpperCase();
  if (!u || /MIX|XD|CAMPUR/.test(u)) return "";
  if (/WOMEN|LADIES|PUTRI|WANITA|GIRL|^WD\b/.test(u)) return "F";
  if (/\bMEN\b|PUTRA|PRIA|BOY|^MD\b/.test(u)) return "M";
  return "";
}
// Optional skill level that may be written inside a Form_Responses Category cell,
// so two same-gender categories at different levels (e.g. two Women's Doubles,
// one Lower Bronze and one Beginner) can be separated on import. Longest phrases
// first so "upper beginner" / "lower bronze" win over "beginner" / "bronze".
const LEVEL_WORDS = [
  ["upper beginner", "upper_beginner"], ["lower bronze", "lower_bronze"],
  ["upper bronze", "upper_bronze"], ["platinum", "platinum"], ["gold", "gold"],
  ["silver", "silver"], ["bronze", "bronze"], ["beginner", "beginner"],
];
// Parse a category cell into { cat, level }. cat = gender-category code
// (MD/WD/MIXED), else catCode() passthrough. level = "" when none is present.
// WD is checked before MD because "women's doubles" contains "men's doubles".
function parseFormCategory(s) {
  const n = normName(s);
  let cat = "";
  if (/(?:women'?s doubles|womens doubles|\bwd\b)/.test(n)) cat = "WD";
  else if (/(?:men'?s doubles|mens doubles|\bmd\b)/.test(n)) cat = "MD";
  else if (/(?:fixed mixed|\bmixed\b)/.test(n)) cat = "MIXED";
  if (!cat) return { cat: catCode(s), level: "" }; // custom category: legacy passthrough, no level filter
  let level = "";
  for (const [word, code] of LEVEL_WORDS) { if (n.includes(word)) { level = code; break; } }
  return { cat, level };
}
// A Form row's level matches a tournament's level when equal; "beginner" is also
// accepted for an "upper_beginner" tournament (the engine has no plain beginner).
function levelMatches(rowLevel, tourLevel) {
  const r = String(rowLevel || "").toLowerCase();
  const t = String(tourLevel || "").toLowerCase().trim().replace(/\s+/g, "_");
  if (!r || r === t) return true;
  if (r === "beginner" && t === "upper_beginner") return true;
  return false;
}
const T_HEADERS = {
  // Cols A:H are the core event fields. Cols I:M (index 8-12) are reserved for the
  // public feed showcase (status/format/category/url/highlight). Owner lives at col N.
  // Cols O:V (index 14-21) hold up to 4 optional break windows (HH:MM pairs).
  [TABS.t_events]: ["Event_ID", "Name", "Venue", "Date", "Start_Time", "Num_Courts", "Match_Minutes", "Created_At", "", "", "", "", "", "Admin_Username", "Break1_Start", "Break1_End", "Break2_Start", "Break2_End", "Break3_Start", "Break3_End", "Break4_Start", "Break4_End"],
  [TABS.t_tournaments]: ["Tournament_ID", "Event_ID", "Category", "Level", "Format", "Group_Size_Target", "Advancers_Per_Group", "Status", "Admin_Username", "Created_At", "Playoff_Top_Overall", "Auto_Playoff"],
  [TABS.t_entrants]: ["Tournament_ID", "Entrant_ID", "Player1_Name", "Player1_IG", "Player2_Name", "Player2_IG", "Seed_ELO", "Is_New_P1", "Is_New_P2", "Created_At", "Team_Name"],
  [TABS.t_groups]: ["Tournament_ID", "Category", "Group_Label", "Entrant_ID", "Player1_Name", "Player2_Name", "Seed_ELO", "Team_Name"],
  [TABS.t_matches]: ["Tournament_ID", "Match_ID", "Stage", "Group_Label", "Bracket", "Round", "Court", "Slot_Index", "Scheduled_Time", "Entrant_A", "Entrant_B", "Score_A", "Score_B", "Winner", "Status", "Updated_At", "Scheduled_Date"],
  [TABS.t_form]: ["Timestamp", "Category", "Player1_Name", "Player1_IG", "Player2_Name", "Player2_IG", "Contact_WA", "Tournament"],
  [TABS.tracked_events]: ["Month_Year", "Name", "Location", "Logo_URL", "URL"], // sama dengan Trekkr
  [TABS.upcoming]: ["Name", "Subtitle", "Location", "MonthYear", "LogoUrl", "Url", "Enabled"],
};
// Create any missing tournament tabs (with header row) so the engine is self-bootstrapping.
let _tabsEnsured = false;
async function ensureTabs(sheets) {
  // Metadata read on every call is a big share of the Sheets quota; once we've
  // confirmed the tabs exist in this warm container, skip the re-check. A cold
  // start re-verifies, so a newly-added tab is still picked up.
  if (_tabsEnsured) return;
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  const toCreate = Object.keys(T_HEADERS).filter((t) => !existing.includes(t));
  if (!toCreate.length) { _tabsEnsured = true; return; }
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: toCreate.map((title) => ({ addSheet: { properties: { title } } })) },
  });
  for (const title of toCreate) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${title}!A1`, valueInputOption: "RAW",
      requestBody: { values: [T_HEADERS[title]] },
    });
  }
  _tabsEnsured = true;
}

// ==============================================================
// 1. HANDLER UTAMA (LOGIKA BACKEND API)
// ==============================================================
const netlifyHandler = async (event) => {
  if (event.httpMethod === "OPTIONS") {
    return { statusCode: 204, headers, body: "" };
  }

  try {
    const path = (event.path || event.url || "")
      .replace("/.netlify/functions/sheet", "")
      .replace("/api/", "")
      .replace("/api", "")
      .replace(/^\//, "")
      .split("?")[0];
      
    const method = event.httpMethod;

    let rawBody = event.body || "{}";
    if (event.isBase64Encoded && event.body) {
      rawBody = Buffer.from(event.body, "base64").toString("utf-8");
    }
    const body = method === "POST" || method === "PUT" ? JSON.parse(rawBody) : {};
    const params = event.queryStringParameters || {};

    // --- ROUTES ---
    // Social-crawler Open Graph for an event's public URL. vercel.json routes only
    // known social-preview user-agents to /api/sheet.js?ogx=<slug>; humans and
    // search engines keep the static event.html untouched.
    if (params.ogx && method === "GET") return await ogEventShare(params.ogx, params);
    if (path === "settings" && method === "GET") return await getSettings();
    if (path === "settings" && method === "POST") return await setSetting(body);
    if (path === "upcoming" && method === "GET") return await getUpcoming();
    if (path === "upcoming/save" && method === "POST") { if (!isSuperadmin(body, params)) return NEED_SUPER; return await saveUpcoming(body); }
    if (path === "public/feed" && method === "GET") return await getPublicFeed();
    if (path === "sitemap.xml" && method === "GET") return await getSitemap();
    if (path === "leads" && method === "POST") return await submitLead(body);
    if (path === "contact" && method === "POST") return await submitContact(body);
    if (path === "calc/gate" && method === "POST") return await calcGate(body);
    if (path === "calc/result" && method === "POST") return await calcResult(body);
    if (path === "calc/ensure" && method === "GET") return await calcEnsure();
    if (path === "draw/commit" && method === "POST") return await tDrawCommit(body);
    if (path === "auth/login") return await login(body);

    if (path === "players" && method === "GET") return await getPlayers(params);
    if (path === "landing-stats" && method === "GET") return await getLandingStats();
    if (path === "players" && method === "POST") { if (!regGateOk(body, params)) return REG_UNAUTH; return await addPlayer(body); }
    if (path === "players/update" && method === "PUT") { if (!regGateOk(body, params)) return REG_UNAUTH; return await updatePlayer(body); }
    if (path === "players/normalize-names" && method === "POST") { if (!isSuperadmin(body, params)) return NEED_SUPER; return await normalizePlayerNames(body); }
    if (path === "players/claim" && method === "POST") return await claimProfile(body);
    if (path === "players/checkin" && method === "POST") return await playerCheckin(body);
    if (path === "players/sync-clubs" && method === "POST") return await syncPlayerClubs();
    if (path.startsWith("players/") && method === "GET") {
      const name = decodeURIComponent(path.replace("players/", ""));
      return await getPlayerDetail(name);
    }

    if (path === "venues" && method === "GET") return await getVenues();
    if (path === "venues" && method === "POST") return await addVenue(body);
    if (path === "venues/update" && method === "PUT") return await updateVenue(body);
    if (path.startsWith("venues/") && path.endsWith("/matches") && method === "GET") {
      const v = decodeURIComponent(path.replace("venues/", "").replace("/matches", ""));
      return await getVenueMatches(v, params);
    }
    if (path.startsWith("venues/") && path.endsWith("/matches") && method === "POST") {
      const v = decodeURIComponent(path.replace("venues/", "").replace("/matches", ""));
      return await addVenueMatch(v, body);
    }
    if (path.startsWith("venues/") && path.endsWith("/ranking") && method === "GET") {
      const v = decodeURIComponent(path.replace("venues/", "").replace("/ranking", ""));
      return await getVenueWeeklyRanking(v, params);
    }

    if (path === "sessions" && method === "POST") return await saveSession(body);
    if (path === "sessions" && method === "GET") return await listSessions(params);

    if (path === "elo/latest" && method === "GET") return await getLatestElo();
    if (path === "elo/history" && method === "GET") return await getEloHistory(params.player);
    if (path === "elo/leaderboard" && method === "GET") return await getNationalLeaderboard(params);

    if (path === "parse" && method === "POST") return await parseAmericanoUrl(body);

    if (path === "admins" && method === "GET") { if (!isSuperadmin(body, params)) return NEED_SUPER; return await getAdmins(); }
    if (path === "admins" && method === "POST") return await addAdmin(body); // bootstrap-aware (di dalam)
    if (path === "admins/update" && method === "POST") { if (!isSuperadmin(body, params)) return NEED_SUPER; return await adminUpdate(body); }
    if (path === "admins/delete" && method === "POST") { if (!isSuperadmin(body, params)) return NEED_SUPER; return await adminDelete(body); }

    // --- TOURNAMENT ROUTES (Phase 1) ---
    if (path === "tournament/event" && method === "POST") return await tCreateEvent(body);
    if (path === "tournament/events" && method === "GET") return await tListEvents(params);
    // Panel Panitia (no-login committee dashboard). "ensure" mints/returns a
    // random-token link for an event; the bare token resolves to event info.
    if (path.startsWith("panitia/ensure/") && method === "GET") return await panitiaEnsure(decodeURIComponent(path.slice("panitia/ensure/".length)));
    if (path.startsWith("panitia/") && method === "GET") return await panitiaData(decodeURIComponent(path.slice("panitia/".length)));
    if (path.startsWith("tournament/event/") && path.endsWith("/tv-theme") && method === "POST") {
      return await tSetTvTheme(decodeURIComponent(path.replace("tournament/event/", "").replace("/tv-theme", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/court-names") && method === "POST") {
      return await tSetCourtNames(decodeURIComponent(path.replace("tournament/event/", "").replace("/court-names", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/court-names") && method === "GET") {
      return await tGetCourtNames(decodeURIComponent(path.replace("tournament/event/", "").replace("/court-names", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/rename") && method === "POST") {
      return await tRenameEvent(decodeURIComponent(path.replace("tournament/event/", "").replace("/rename", "")), body || {});
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/assign-admin") && method === "POST") {
      return await tAssignAdmin(decodeURIComponent(path.replace("tournament/event/", "").replace("/assign-admin", "")), body || {});
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/schedule") && method === "POST") {
      return await tScheduleEvent(decodeURIComponent(path.replace("tournament/event/", "").replace("/schedule", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/schedule") && method === "PUT") {
      return await tSaveScheduleTimes(decodeURIComponent(path.replace("tournament/event/", "").replace("/schedule", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/finalize-elo") && method === "POST") {
      return await tFinalizeElo(decodeURIComponent(path.replace("tournament/event/", "").replace("/finalize-elo", "")), body && body.force, body && body.reviewed);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/finalize-elo/review") && method === "POST") {
      return await tFinalizeReview(decodeURIComponent(path.replace("tournament/event/", "").replace("/finalize-elo/review", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/finalize-elo/rename-player") && method === "POST") {
      return await tFinalizeRename(decodeURIComponent(path.replace("tournament/event/", "").replace("/finalize-elo/rename-player", "")), body || {});
    }
    // Player achievements (podium + round reached) for the passport.
    if (path.startsWith("achievements/player/") && method === "GET") {
      return await achievementsForPlayer(decodeURIComponent(path.replace("achievements/player/", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/achievements") && method === "POST") {
      return await tRecordAchievements(decodeURIComponent(path.replace("tournament/event/", "").replace("/achievements", "")));
    }
    // Manual passport achievement (superadmin): add / delete a hand-entered honour.
    if (path === "achievements/manual" && method === "POST") return await achAddManual(body, params);
    if (path === "achievements/manual/delete" && method === "POST") return await achDeleteManual(body, params);
    if (path === "tournament/achievements/backfill" && method === "POST") {
      return await tBackfillAchievements(body || {});
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/archive") && method === "POST") {
      return await tArchiveEvent(decodeURIComponent(path.replace("tournament/event/", "").replace("/archive", "")), body || {});
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/delete") && method === "POST") {
      if (!isSuperadmin(body, params)) return NEED_SUPER;
      return await tDeleteEvent(decodeURIComponent(path.replace("tournament/event/", "").replace("/delete", "")), body || {});
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/publish-venue") && method === "POST") {
      return await tPublishVenue(decodeURIComponent(path.replace("tournament/event/", "").replace("/publish-venue", "")), body || {});
    }
    if (path === "tournament/archived-events" && method === "GET") return await tListArchivedEvents();
    if (path.startsWith("tournament/event/") && path.endsWith("/public") && method === "GET") {
      const live = params.live === "1" || params.live === "true";
      // Admin surfaces (Scorer Desk) pass fresh=1 to bypass the CDN cache so an edit
      // (names/score/schedule) is visible on the very next reload, not after s-maxage.
      const fresh = params.fresh === "1" || params.fresh === "true";
      return await tPublicEvent(decodeURIComponent(path.replace("tournament/event/", "").replace("/public", "")), { live, fresh });
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/schedule") && method === "GET") {
      return await tGetEventSchedule(decodeURIComponent(path.replace("tournament/event/", "").replace("/schedule", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/clash-check") && method === "GET") {
      return await tEventClashCheck(decodeURIComponent(path.replace("tournament/event/", "").replace("/clash-check", "")));
    }
    if (path === "tournament/list" && method === "GET") return await tListTournaments(params);
    if (path === "tournament" && method === "POST") return await tCreateTournament(body);
    if (path === "tournament/form-entry" && method === "POST") return await tAddFormEntry(body);
    if (path === "tournament/form-entries" && method === "POST") return await tAddFormEntries(body);
    if (path === "tournament/entrant" && method === "PUT") return await tUpdateEntrant(body);
    if (path.startsWith("tournament/") && path.endsWith("/level") && method === "PUT") {
      return await tUpdateLevel(decodeURIComponent(path.replace("tournament/", "").replace("/level", "")), body);
    }
    if (path === "tournament/match" && method === "PUT") return await tUpdateMatchScore(body);
    if (path === "tournament/playoff/match" && method === "PUT") return await tUpdatePlayoffScore(body);
    if (path === "tournament/match/meta" && method === "PUT") return await tUpdateMatchMeta(body);
    // Tennis (point-by-point) scoring — live state + per-category rule config. Additive;
    // big score still persists through the existing tournament/match contract.
    if (path === "tournament/match/points" && method === "PUT") return await tSaveMatchPoints(body);
    if (path.startsWith("tournament/match/") && path.endsWith("/points") && method === "GET") {
      return await tGetMatchPoints(decodeURIComponent(path.replace("tournament/match/", "").replace("/points", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/tennis-config") && method === "POST") {
      return await tSetTennisConfig(decodeURIComponent(path.replace("tournament/", "").replace("/tennis-config", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/remap-courts") && method === "POST") {
      return await tRemapCourts(decodeURIComponent(path.replace("tournament/event/", "").replace("/remap-courts", "")), body);
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/schedule-export") && method === "POST") {
      return await tExportSchedule(decodeURIComponent(path.replace("tournament/event/", "").replace("/schedule-export", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/schedule-import") && method === "POST") {
      return await tImportSchedule(decodeURIComponent(path.replace("tournament/event/", "").replace("/schedule-import", "")));
    }
    if (path.startsWith("tournament/event/") && path.endsWith("/bulk-import") && method === "POST") {
      return await tBulkImport(decodeURIComponent(path.replace("tournament/event/", "").replace("/bulk-import", "")), body);
    }
    if (path === "tournament/repair-match-ids" && method === "POST") return await tRepairMatchIds(body);
    if (path === "tournament/recap" && method === "POST") return await tRecap(body);
    if (path.startsWith("tournament/") && path.endsWith("/playoff-plan") && method === "PUT") {
      return await tSetPlayoffPlan(decodeURIComponent(path.replace("tournament/", "").replace("/playoff-plan", "")), body);
    }
    if (path.startsWith("tournament/") && path.endsWith("/playoff-auto") && method === "PUT") {
      return await tSetPlayoffAuto(decodeURIComponent(path.replace("tournament/", "").replace("/playoff-auto", "")), body);
    }
    if (path.startsWith("tournament/") && path.endsWith("/playoff") && method === "POST") {
      return await tGeneratePlayoff(decodeURIComponent(path.replace("tournament/", "").replace("/playoff", "")), body);
    }
    if (path.startsWith("tournament/") && path.endsWith("/playoff") && method === "DELETE") {
      return await tResetPlayoff(decodeURIComponent(path.replace("tournament/", "").replace("/playoff", "")));
    }
    // Delete a whole category (tournament) — removes it from the registration form too.
    if (/^tournament\/[^/]+$/.test(path) && method === "DELETE") {
      return await tDeleteTournament(decodeURIComponent(path.replace("tournament/", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/import-preview") && method === "POST") {
      return await tImport(decodeURIComponent(path.replace("tournament/", "").replace("/import-preview", "")), { preview: true });
    }
    if (path.startsWith("tournament/") && path.endsWith("/import") && method === "POST") {
      return await tImport(decodeURIComponent(path.replace("tournament/", "").replace("/import", "")), { overrides: (body && body.overrides) || {} });
    }
    // Backfill entrant team names from registrations (for categories finalized before
    // team names were carried through). Only fills blanks; never overwrites.
    if (path.startsWith("tournament/") && path.endsWith("/backfill-team-names") && method === "POST") {
      return await tBackfillTeamNames(decodeURIComponent(path.replace("tournament/", "").replace("/backfill-team-names", "")), body, params);
    }
    if (path.startsWith("tournament/") && path.endsWith("/draw") && method === "POST") {
      return await tDrawGroups(decodeURIComponent(path.replace("tournament/", "").replace("/draw", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/groups") && method === "GET") {
      return await tGetGroups(decodeURIComponent(path.replace("tournament/", "").replace("/groups", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/groups") && method === "PUT") {
      return await tSaveGroups(decodeURIComponent(path.replace("tournament/", "").replace("/groups", "")), body);
    }
    if (path.startsWith("tournament/") && path.endsWith("/matches") && method === "GET") {
      return await tListMatches(decodeURIComponent(path.replace("tournament/", "").replace("/matches", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/entrants") && method === "GET") {
      return await tListEntrants(decodeURIComponent(path.replace("tournament/", "").replace("/entrants", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/standings") && method === "GET") {
      return await tGetStandings(decodeURIComponent(path.replace("tournament/", "").replace("/standings", "")));
    }
    if (path.startsWith("tournament/") && path.endsWith("/playoff") && method === "GET") {
      return await tGetPlayoff(decodeURIComponent(path.replace("tournament/", "").replace("/playoff", "")));
    }
    if (path.startsWith("tournament/") && method === "GET") {
      return await tGetTournament(decodeURIComponent(path.replace("tournament/", "")));
    }

    // --- REGISTRATION (configurable multi-tournament forms) ---
    if (path === "reg/forms" && method === "GET") return await regListForms();
    if (path === "reg/form" && method === "POST") return await regSaveForm(body);
    if (path.startsWith("reg/form/") && path.endsWith("/delete") && method === "POST")
      return await regDeleteForm(decodeURIComponent(path.replace("reg/form/", "").replace("/delete", "")));
    if (path.startsWith("reg/form/") && method === "GET")
      return await regGetForm(decodeURIComponent(path.replace("reg/form/", "")));
    if (path.startsWith("reg/submit/") && method === "POST")
      return await regSubmit(decodeURIComponent(path.replace("reg/submit/", "")), body);
    if (path.startsWith("reg/public/") && method === "GET")
      return await regPublic(decodeURIComponent(path.replace("reg/public/", "")));
    if (path.startsWith("reg/register/") && method === "POST")
      return await regRegisterPair(decodeURIComponent(path.replace("reg/register/", "")), body);
    if (path === "reg/check-player" && method === "POST") return await regCheckPlayer(body);
    if (path === "reg/lookup-email" && method === "POST") return await regLookupEmail(body);
    if (path === "reg/verify/start" && method === "POST") return await regVerifyStart(body);
    if (path === "reg/verify/confirm" && method === "POST") return await regVerifyConfirm(body);
    if (path === "reg/profile/basic" && method === "POST") return await regProfileBasic(body);
    if (path === "reg/import/preview" && method === "POST") return await regImportPreview(body);
    if (path === "reg/import/apply" && method === "POST") return await regImportApply(body);
    if (path === "reg/import/coverage" && method === "POST") return await regImportCoverage(body);
    if (path === "reg/diag" && method === "GET") return respond(200, {
      brevo: !!(String(process.env.BREVO_API_KEY || "").trim() && String(process.env.BREVO_SENDER_EMAIL || "").trim()),
      senderSet: !!String(process.env.BREVO_SENDER_EMAIL || "").trim(),
      drive: !!(process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL && process.env.GOOGLE_PRIVATE_KEY),
      imgbb: !!process.env.IMGBB_API_KEY,
      supabase: !!(process.env.SUPABASE_URL && process.env.SUPABASE_SERVICE_KEY),
      gate: !!String(process.env.REG_ADMIN_KEY || "").trim(),
    });
    if (path === "reg/claim/start" && method === "POST") return await regClaimStart(body);
    if (path === "reg/claim/confirm" && method === "POST") return await regClaimConfirm(body);
    if (path.startsWith("reg/event/") && path.endsWith("/registrations") && method === "GET") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/registrations", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // superadmin ATAU event_admin (event terizin) ATAU kunci
      return await regEventRegistrations(eid);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/audit-entrants") && method === "GET") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/audit-entrants", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH;
      return await regAuditEntrants(eid);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/approve") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/approve", ""));
      return await regApproveRegistration(eid, body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/reject") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/reject", ""));
      return await regRejectRegistration(eid, body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/delete-reg") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/delete-reg", ""));
      return await regDeleteRegistration(eid, body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/move-reg") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/move-reg", ""));
      return await regMoveRegistration(eid, body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/edit-player") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/edit-player", ""));
      return await regEditPlayer(eid, body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/roster-blast") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/roster-blast", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // superadmin ATAU event_admin (event terizin) ATAU kunci
      return await regRosterBlast(eid, body);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/appeal-deadline") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/appeal-deadline", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH;
      return await regSetAppealDeadline(eid, body);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/appeals") && method === "GET") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/appeals", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // superadmin ATAU event_admin (event terizin) ATAU kunci
      return await regEventAppeals(eid);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/appeal-history") && method === "GET") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/appeal-history", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // admin-only (superadmin ATAU event_admin)
      return await regEventAppealHistory(eid);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/finalize") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/finalize", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // superadmin ATAU event_admin (event terizin) ATAU kunci
      return await regFinalizeCategory(eid, body);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/import-sheet") && method === "POST") {
      const eid = decodeURIComponent(path.replace("reg/event/", "").replace("/import-sheet", ""));
      if (!regEventScopeOk(body, params, eid)) return REG_UNAUTH; // superadmin ATAU event_admin (event terizin) ATAU kunci
      return await regImportFromSheet(eid, body);
    }
    if (path === "reg/passport" && method === "GET")
      return await regPassportResolve(params);
    if (path.startsWith("reg/share/") && method === "GET")
      return await regShare(decodeURIComponent(path.replace("reg/share/", "")), params);
    // Social-crawler Open Graph for an event's public URL. vercel.json routes only
    // known social-preview user-agents here; humans/search engines keep event.html.
    if (path.startsWith("ogx/") && method === "GET")
      return await ogEventShare(decodeURIComponent(path.replace("ogx/", "")), params);
    if (path.startsWith("reg/roster-public/") && method === "GET")
      return await regRosterPublic(decodeURIComponent(path.replace("reg/roster-public/", "")));
    if (path.startsWith("reg/roster/") && method === "GET")
      return await regRoster(decodeURIComponent(path.replace("reg/roster/", "")), params);
    if (path === "reg/appeal" && method === "POST") return await regAppealSubmit(body);
    if (path.startsWith("reg/appeal/") && path.endsWith("/decision") && method === "POST") {
      return await regAppealDecision(decodeURIComponent(path.replace("reg/appeal/", "").replace("/decision", "")), body, params);
    }
    if (path.startsWith("reg/appeal/") && path.endsWith("/apply-level") && method === "POST") {
      return await regApplyLevel(decodeURIComponent(path.replace("reg/appeal/", "").replace("/apply-level", "")), body, params);
    }
    if (path.startsWith("reg/event/") && path.endsWith("/invite-pay") && method === "POST") {
      if (!regGateOk(body, params)) return REG_UNAUTH;
      return await regInvitePay(decodeURIComponent(path.replace("reg/event/", "").replace("/invite-pay", "")), body);
    }
    if (path.startsWith("reg/pay-info/") && method === "GET")
      return await regPayInfo(decodeURIComponent(path.replace("reg/pay-info/", "")), params);
    if (path === "reg/pay" && method === "POST") return await regPay(body);
    if (path.startsWith("reg/registrations/") && method === "GET")
      return await regListRegistrations(decodeURIComponent(path.replace("reg/registrations/", "")));

    // --- DEDUP + SEED AGENT (AI-assisted) --- operasi DB inti: wajib admin.
    if (path === "dedup/players-scan" && method === "GET") { if (!regGateOk(body, params)) return REG_UNAUTH; return await ddPlayersScan(); }
    if (path === "dedup/match" && method === "POST") { if (!regGateOk(body, params)) return REG_UNAUTH; return await ddMatch(body); }
    if (path === "dedup/apply" && method === "POST") { if (!regGateOk(body, params)) return REG_UNAUTH; return await ddApply(body); }
    if (path === "dedup/merge" && method === "POST") { if (!regGateOk(body, params)) return REG_UNAUTH; return await ddMerge(body); }
    if (path === "reg/import/merge-email" && method === "POST") return await regImportMergeEmail(body);

    // --- RECAP TURNAMEN OTOMATIS ---
    if (path === "recap/list" && method === "GET") return await recapList();
    if (path.startsWith("recap/") && method === "GET")
      return await recapBuild(decodeURIComponent(path.replace("recap/", "")));

    // --- RANKED EVENT (36-player two-phase tiered Mexicano, fixed-time) ---
    if (path === "re/events" && method === "GET") return await reListEvents();
    if (path === "re/event" && method === "POST") return await reCreateEvent(body);
    if (path.startsWith("re/event/") && path.endsWith("/wave") && method === "POST")
      return await reGenerateWave(decodeURIComponent(path.replace("re/event/", "").replace("/wave", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/score") && method === "POST")
      return await reSubmitScore(decodeURIComponent(path.replace("re/event/", "").replace("/score", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/claim") && method === "POST")
      return await reClaim(decodeURIComponent(path.replace("re/event/", "").replace("/claim", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/roster") && method === "POST")
      return await reRoster(decodeURIComponent(path.replace("re/event/", "").replace("/roster", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/swap") && method === "POST")
      return await reSwapPlayer(decodeURIComponent(path.replace("re/event/", "").replace("/swap", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/purge") && method === "POST")
      return await rePurge(decodeURIComponent(path.replace("re/event/", "").replace("/purge", "")), body);
    if (path.startsWith("re/event/") && path.endsWith("/rebuild-elo") && method === "POST")
      return await reRebuildElo(decodeURIComponent(path.replace("re/event/", "").replace("/rebuild-elo", "")));
    if (path.startsWith("re/event/") && path.endsWith("/ranking") && method === "GET")
      return await reRanking(decodeURIComponent(path.replace("re/event/", "").replace("/ranking", "")));
    if (/^re\/event\/[^/]+\/scorer\/[^/]+$/.test(path) && method === "GET") {
      const seg = path.replace("re/event/", "").split("/");
      return await reScorerView(decodeURIComponent(seg[0]), seg[2]);
    }
    if (/^re\/event\/[^/]+\/player\/[^/]+$/.test(path) && method === "GET") {
      const seg = path.replace("re/event/", "").split("/");
      return await rePlayerView(decodeURIComponent(seg[0]), decodeURIComponent(seg[2]));
    }
    if (path.startsWith("re/event/") && method === "GET")
      return await reGetEvent(decodeURIComponent(path.replace("re/event/", "")));

    // --- MEXICANO (live: organizer + per-court scorer + TV) ---
    if (path === "mexicano" && method === "POST") return await mexCreate(body);
    if (/^mexicano\/[^/]+\/court$/.test(path) && method === "PUT")
      return await mexSetScore(decodeURIComponent(path.split("/")[1]), body);
    if (/^mexicano\/[^/]+\/team$/.test(path) && method === "PUT")
      return await mexSetTeam(decodeURIComponent(path.split("/")[1]), body);
    if (/^mexicano\/[^/]+\/config$/.test(path) && method === "PUT")
      return await mexSetConfig(decodeURIComponent(path.split("/")[1]), body);
    if (/^mexicano\/[^/]+\/next-round$/.test(path) && method === "POST")
      return await mexNextRound(decodeURIComponent(path.split("/")[1]));
    if (/^mexicano\/[^/]+$/.test(path) && method === "GET")
      return await mexGet(decodeURIComponent(path.split("/")[1]));

    return respond(404, { error: "Route not found", route: path });
  } catch (err) {
    console.error("Function error:", err);
    return respond(500, { error: err.message });
  }
};

// ==============================================================
// 2. VERCEL ADAPTER (JEMBATAN UNTUK HOSTING VERCEL)
// ==============================================================
module.exports = async (req, res) => {
  const event = {
    path: req.url,
    url: req.url,
    httpMethod: req.method,
    queryStringParameters: req.query || {},
    body: typeof req.body === 'string' ? req.body : JSON.stringify(req.body || {}),
    isBase64Encoded: false
  };

  try {
    const result = await netlifyHandler(event);
    if (result.headers) {
      for (const [key, value] of Object.entries(result.headers)) {
        res.setHeader(key, value);
      }
    }
    return res.status(result.statusCode || 200).send(result.body);
  } catch (err) {
    console.error("Vercel Adapter Error:", err);
    return res.status(500).json({ error: "Internal Server Error" });
  }
};


// ==============================================================
// 3. FUNGSI GOOGLE SHEETS & LOGIKA APLIKASI
// ==============================================================

// ── AUTH ──
// Create the Admins tab (with header row) if it does not exist yet, so the
// login/admin management is self-bootstrapping on a fresh spreadsheet.
async function ensureAdminsTab(sheets) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  if (existing.includes(TABS.admins)) return;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title: TABS.admins } } }] },
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.admins}!A1`, valueInputOption: "RAW",
    requestBody: { values: [["Username", "Password", "Role", "Venue", "Created_At"]] },
  });
}

// ==============================================================
// AUTH — token BERTANDA TANGAN (HMAC) + password ter-HASH.
// AUTH_SECRET wajib di-set agar token tak bisa dipalsukan; fallback ke
// REG_ADMIN_KEY supaya tetap bertanda tangan bila AUTH_SECRET belum di-set.
// Token lama (base64 tanpa titik, tak bertanda tangan) TIDAK diterima lagi —
// admin cukup login ulang sekali.
// ==============================================================
const AUTH_SECRET = String(process.env.AUTH_SECRET || process.env.REG_ADMIN_KEY || "").trim();
function b64url(buf) { return Buffer.from(buf).toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, ""); }
function authHmac(data) { return b64url(require("crypto").createHmac("sha256", AUTH_SECRET || "trekkr-unset-secret").update(data).digest()); }
function signToken(payload) { const body = b64url(JSON.stringify(payload)); return body + "." + authHmac(body); }
function verifyToken(tok) {
  if (!tok || typeof tok !== "string" || tok.indexOf(".") < 0) return null;
  const i = tok.indexOf("."), body = tok.slice(0, i), sig = tok.slice(i + 1);
  if (!body || !sig) return null;
  const expect = authHmac(body);
  const a = Buffer.from(sig), b = Buffer.from(expect);
  if (a.length !== b.length || !require("crypto").timingSafeEqual(a, b)) return null;
  let p; try { p = JSON.parse(Buffer.from(body.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString("utf8")); } catch (e) { return null; }
  if (p && p.exp && Date.now() > p.exp) return null;
  return p;
}
function hashPassword(pw) {
  const crypto = require("crypto");
  const salt = crypto.randomBytes(16).toString("hex");
  const h = crypto.scryptSync(String(pw), salt, 32).toString("hex");
  return `scrypt$${salt}$${h}`;
}
function verifyPassword(pw, stored) {
  const s = String(stored || "");
  if (s.startsWith("scrypt$")) {
    const parts = s.split("$"); const salt = parts[1], h = parts[2];
    if (!salt || !h) return false;
    const crypto = require("crypto");
    // Key length is derived from the STORED hash so a hash written by another app
    // sharing this Admins table (mis. Trekkr pakai keylen 64, situs ini keylen 32)
    // still verifies. Accept only the known lengths.
    const a = Buffer.from(h, "hex");
    if (a.length !== 32 && a.length !== 64) return false;
    const b = crypto.scryptSync(String(pw), salt, a.length);
    return a.length === b.length && crypto.timingSafeEqual(a, b);
  }
  return s !== "" && s === String(pw); // legacy plaintext (akan di-hash saat login)
}
// Verifikasi token superadmin dari body.token / params.token. Server membaca
// role DARI token terverifikasi (bukan dari query param kiriman klien).
function authPrincipal(body, params) {
  const tok = (body && body.token) || (params && params.token) || "";
  return verifyToken(tok);
}
function isSuperadmin(body, params) {
  const p = authPrincipal(body, params);
  return !!(p && String(p.r || "").toLowerCase() === "superadmin");
}
async function login({ username, password }) {
  if (!username || !password) return respond(400, { error: "Username and password required" });
  const sheets = getSheets();
  await ensureAdminsTab(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A2:E` });
  const rows = res.data.values || [];
  const idx = rows.findIndex((r) => (r[0] || "").trim() === username.trim() && verifyPassword(password, r[1]));
  if (idx < 0) return respond(401, { error: "Invalid credentials" });
  const match = rows[idx];
  // Normalize role so sheet-entered values like "Superadmin" / " superadmin " still match.
  const role = String(match[2] || "venue_admin").toLowerCase().trim();
  const venue = match[3] || "";
  // Migrasi: bila password masih plaintext, ganti jadi hash saat login berhasil.
  if (!String(match[1] || "").startsWith("scrypt$")) {
    try { await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!B${idx + 2}`, valueInputOption: "RAW", requestBody: { values: [[hashPassword(password)]] } }); } catch (e) { console.error("pw migrate:", e && e.message); }
  }
  const now = Date.now(), exp = now + 7 * 24 * 3600 * 1000; // token berlaku 7 hari
  const token = signToken({ u: username.trim(), r: role, v: venue, iat: now, exp });
  return respond(200, { token, role, venue, username });
}

// ── PLAYERS ──
// Lightweight public stats for the landing page: how many players are in the
// Trekkr database and the list of tournaments (events) we run/track. One call,
// only the columns needed, cached at the edge.
async function getLandingStats() {
  const sheets = getSheets();
  // Curated "Tracked_Events" tab (dipakai bersama Trekkr):
  // Month_Year | Name | Location | Logo_URL | URL. Missing tab -> [].
  const [pRes, tRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:A` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.tracked_events}!A2:E` }).catch(() => ({ data: { values: [] } })),
  ]);
  const playerCount = (pRes.data.values || []).filter((r) => r[0] && String(r[0]).trim()).length;
  const str = (v) => String(v == null ? "" : v).trim();
  const tournaments = (tRes.data.values || [])
    .filter((x) => str(x[1]))
    .map((x) => ({ name: str(x[1]), url: str(x[4]), date: str(x[0]), venue: str(x[2]), logoUrl: str(x[3]) }));

  // Live engine totals from the shared Trekkr match ledger (ADDITIVE read-only
  // fields; nothing else depends on them). matchCount = total matches played,
  // eventCount = distinct tournaments/events in the ledger. Non-fatal: if the
  // ledger can't be read the fields come back null and the homepage hides them.
  let matchCount = null, eventCount = null;
  try {
    const sbUrl = process.env.SUPABASE_URL, sbKey = process.env.SUPABASE_SERVICE_KEY;
    if (sbUrl && sbKey) {
      const root = String(sbUrl).replace(/\/+$/, "") + "/rest/v1";
      const H = { apikey: sbKey, Authorization: `Bearer ${sbKey}` };
      // Exact match count via the Content-Range header (asks for a single row).
      const cRes = await fetch(`${root}/match_ledger?select=id&limit=1`, { headers: { ...H, Prefer: "count=exact" } });
      const cr = cRes.headers.get("content-range");
      if (cr && cr.indexOf("/") >= 0) { const n = parseInt(cr.split("/")[1], 10); if (!isNaN(n)) matchCount = n; }
      // Distinct events (event_ref), paginated and de-duplicated in memory.
      const seen = new Set(); let offset = 0; const page = 1000;
      for (let i = 0; i < 20; i++) {
        const rRes = await fetch(`${root}/match_ledger?select=event_ref&order=id.asc&limit=${page}&offset=${offset}`, { headers: H });
        if (!rRes.ok) break;
        const rows = await rRes.json();
        for (const r of (rows || [])) { const e = str(r.event_ref); if (e) seen.add(e); }
        if (!rows || rows.length < page) break;
        offset += page;
      }
      if (seen.size) eventCount = seen.size;
    }
  } catch (e) { /* non-fatal; homepage falls back to hiding these cards */ }

  return respond(200, { playerCount, tournaments, matchCount, eventCount },
    { "Cache-Control": "public, s-maxage=600, stale-while-revalidate=1800" });
}
// Upcoming tournaments untuk homepage (dikelola superadmin di /engine).
// Tab Upcoming: Name | Subtitle | Location | MonthYear | LogoUrl | Url | Enabled
async function getUpcoming() {
  const sheets = getSheets(); await ensureTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.upcoming}!A2:G` }).catch(() => ({ data: { values: [] } }));
  const events = (res.data.values || [])
    .filter((x) => x[0] && String(x[0]).trim() && String(x[6] == null ? "TRUE" : x[6]).toUpperCase() !== "FALSE")
    .map((x) => ({ name: x[0] || "", subtitle: x[1] || "", location: x[2] || "", monthYear: x[3] || "", logoUrl: x[4] || "", url: x[5] || "" }));
  return respond(200, { events }, { "Cache-Control": "public, s-maxage=60, stale-while-revalidate=300" });
}
async function saveUpcoming(body) {
  const list = Array.isArray(body && body.events) ? body.events : [];
  const sheets = getSheets(); await ensureTabs(sheets);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.upcoming}!A2:G` });
  const rows = list
    .filter((e) => e && String(e.name || "").trim())
    .map((e) => [String(e.name || "").trim(), String(e.subtitle || "").trim(), String(e.location || "").trim(),
      String(e.monthYear || "").trim(), String(e.logoUrl || "").trim(), String(e.url || "").trim(),
      (e.enabled === false || String(e.enabled).toUpperCase() === "FALSE") ? "FALSE" : "TRUE"]);
  if (rows.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.upcoming}!A2:G${rows.length + 1}`, valueInputOption: "USER_ENTERED", requestBody: { values: rows } });
  return respond(200, { success: true, count: rows.length });
}
// Dynamic XML sitemap: static public pages + one URL per tournament event
// (/event/<slug>), so new turnamen get discovered and indexed by Google. Served at
// /sitemap.xml via a vercel.json rewrite. Best-effort — always returns the static
// pages even if the events read fails.
async function getSitemap() {
  const base = "https://turnamenpadel.com";
  const xmlEsc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" }[c]));
  const slug = (s) => String(s || "").toLowerCase().trim().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 80);
  const staticPaths = ["/", "/simulasi", "/mexicano", "/draw", "/rules"];
  const eventPaths = [];
  try {
    const sheets = getSheets();
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:M` });
    const seen = {};
    for (const x of (r.data.values || [])) {
      const name = x && x[1]; if (!name) continue;
      const s = slug(name); if (!s || seen[s]) continue; seen[s] = 1;
      eventPaths.push("/event/" + s);
    }
  } catch (e) { /* keep static pages */ }
  const now = new Date().toISOString().slice(0, 10);
  const urls = staticPaths.concat(eventPaths)
    .map((p) => `  <url><loc>${xmlEsc(base + p)}</loc><lastmod>${now}</lastmod></url>`).join("\n");
  const body = `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${urls}\n</urlset>`;
  return { statusCode: 200, headers: { ...headers, "Content-Type": "application/xml; charset=utf-8", "Cache-Control": "public, max-age=3600" }, body };
}
async function getPlayers(params) {
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const rows = res.data.values || [];
  // Opt-in slim projection (?fields=slim): only the fields a roster/pool needs.
  // Default response is unchanged (all fields) so existing clients keep working.
  const slim = params.fields === "slim";
  let players = rows.map((r) => (slim ? {
    name: r[0] || "", displayName: r[3] || r[0] || "",
    gender: (r[4] || "M").toUpperCase(), region: r[5] || "",
  } : {
    name: r[0] || "", ig: r[1] || "", verified: r[2] === "TRUE",
    displayName: r[3] || r[0] || "", gender: (r[4] || "M").toUpperCase(),
    region: r[5] || "", photoUrl: r[6] || "", clubs: r[7] || "", createdAt: r[8] || "",
    winnerAt: r[9] || "", tournaments: r[10] || "",
  }));
  if (params.gender) players = players.filter((p) => p.gender === params.gender.toUpperCase());
  if (params.region) players = players.filter((p) => p.region.toLowerCase().includes(params.region.toLowerCase()));
  if (params.search) {
    const q = params.search.toLowerCase();
    players = players.filter((p) => p.name.toLowerCase().includes(q) || p.displayName.toLowerCase().includes(q) || (p.ig || "").toLowerCase().includes(q));
  }
  const lim = parseInt(params.limit, 10);
  if (Number.isFinite(lim) && lim > 0) players = players.slice(0, lim);
  // Players change rarely; cache at the CDN so concurrent viewers share one
  // response instead of each hitting Sheets. fresh=1/nocache=1 bypasses it.
  const fresh = params.fresh === "1" || params.fresh === "true" || params.nocache === "1";
  const cc = fresh ? "no-store" : "public, s-maxage=300, stale-while-revalidate=900";
  return respond(200, { players }, { "Cache-Control": cc });
}

async function getPlayerDetail(name) {
  const sheets = getSheets();
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const pRows = pRes.data.values || [];
  const pRow = pRows.find((r) => r[0]?.toLowerCase() === name.toLowerCase());
  if (!pRow) return respond(404, { error: "Player not found" });

  const player = {
    name: pRow[0], ig: pRow[1] || "", verified: pRow[2] === "TRUE",
    displayName: pRow[3] || pRow[0], gender: (pRow[4] || "M").toUpperCase(),
    region: pRow[5] || "", photoUrl: pRow[6] || "", clubs: pRow[7] || "", createdAt: pRow[8] || "",
    winnerAt: pRow[9] || "", tournaments: pRow[10] || "",
  };

  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const eRows = eRes.data.values || [];
  const history = eRows.filter((r) => r[1]?.toLowerCase() === name.toLowerCase()).map((r) => ({
    sessionId: r[0], elo: parseInt(r[2]) || 1350, delta: parseInt(r[3]) || 0, w: parseInt(r[4]) || 0, l: parseInt(r[5]) || 0, timestamp: r[6] || "",
  }));

  const totalW = history.reduce((s, h) => s + h.w, 0);
  const totalL = history.reduce((s, h) => s + h.l, 0);
  const totalMatches = totalW + totalL;
  const winRate = totalMatches > 0 ? Math.round((totalW / totalMatches) * 100) : 0;
  const currentElo = history.length > 0 ? history[history.length - 1].elo : 1350;

  let streak = 0, streakType = "";
  for (let i = history.length - 1; i >= 0; i--) {
    if (history[i].delta > 0) { if (streakType === "" || streakType === "W") { streak++; streakType = "W"; } else break; }
    else if (history[i].delta < 0) { if (streakType === "" || streakType === "L") { streak++; streakType = "L"; } else break; }
  }

  return respond(200, { player, stats: { currentElo, totalMatches, totalW, totalL, winRate, streak: `${streak}${streakType}` }, history });
}

async function addPlayer(body) {
  const { name, gender, ig, displayName, region, photoUrl, clubs } = body;
  if (!name) return respond(400, { error: "Name is required" });
  // Tahap 5: pemain baru WAJIB email (email = identitas unik).
  const email = String(body.email || "").trim(), phone = String(body.phone || "").trim();
  if (!/.+@.+\..+/.test(email)) return respond(400, { error: "Email wajib untuk pemain baru (email = identitas pemain)." });
  const stdName = titleCaseName(name);                                   // standardise on write
  const stdDisplay = displayName ? titleCaseName(displayName) : stdName;
  const startElo = parseInt(body.elo) || 1350;
  const sheets = getSheets();
  // Keunikan email.
  const chk = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const ne = normEmailLc(email);
  if ((chk.data.values || []).some((r) => normEmailLc(r[11]) === ne)) return respond(409, { error: "Email sudah dipakai pemain lain." });
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.players}!A:M`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[ stdName, ig || "", ig ? "TRUE" : "FALSE", stdDisplay, (gender || "M").toUpperCase(), region || "", photoUrl || "", clubs || "", now, "", "", email, phone ]] },
  });
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [["INITIAL", stdName, startElo, 0, 0, 0, now]] },
  });
  return respond(200, { success: true });
}

// Superadmin: one-time normalisation of EXISTING names to Title Case (case-only).
// Rewrites Players Name (col A) + Display_Name (col D) and Tournament_Entrants
// player1/player2 (cols C/E). Safe because all matching uses normName (case-insensitive),
// so only the displayed casing changes. Default is a DRY RUN (preview); pass {apply:true}
// to write. Idempotent — only cells that actually differ are touched.
async function normalizePlayerNames(body) {
  const sheets = getSheets(); await ensureTabs(sheets);
  const apply = body && body.apply === true;
  const [pRes, enRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:D` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` }),
  ]);
  const data = []; const samples = []; let playersChanged = 0, entrantCellsChanged = 0;
  (pRes.data.values || []).forEach((r, i) => {
    const row = i + 2;
    const curName = String((r && r[0]) || "");
    if (curName) {
      const nn = titleCaseName(curName);
      if (nn && nn !== curName) { data.push({ range: `${TABS.players}!A${row}`, values: [[nn]] }); playersChanged++; if (samples.length < 20) samples.push(curName + " → " + nn); }
    }
    const curDisp = String((r && r[3]) || "");
    if (curDisp) { const dn = titleCaseName(curDisp); if (dn && dn !== curDisp) data.push({ range: `${TABS.players}!D${row}`, values: [[dn]] }); }
  });
  (enRes.data.values || []).forEach((x, i) => {
    const row = i + 2;
    if (!x || !x[1]) return; // lewati baris kosong (entrant yang sudah dibuang)
    const p1 = String(x[2] || ""), p2 = String(x[4] || "");
    const n1 = titleCaseName(p1), n2 = titleCaseName(p2);
    if (n1 && n1 !== p1) { data.push({ range: `${TABS.t_entrants}!C${row}`, values: [[n1]] }); entrantCellsChanged++; }
    if (n2 && n2 !== p2) { data.push({ range: `${TABS.t_entrants}!E${row}`, values: [[n2]] }); entrantCellsChanged++; }
  });
  if (apply && data.length) {
    for (let i = 0; i < data.length; i += 400) {
      await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "RAW", data: data.slice(i, i + 400) } });
    }
  }
  return respond(200, { success: true, applied: apply, playersChanged, entrantCellsChanged, totalCells: data.length, samples });
}
async function updatePlayer(body) {
  const { name, updates } = body;
  if (!name || !updates) return respond(400, { error: "name and updates required" });
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:J` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((r) => r[0]?.toLowerCase() === name.toLowerCase());
  if (ri === -1) return respond(404, { error: "Player not found" });
  const sr = ri + 2, c = rows[ri];
  const updated = [
    updates.name || c[0] || "", updates.ig || c[1] || "", updates.ig ? "TRUE" : c[2] || "FALSE",
    updates.displayName || c[3] || c[0] || "", (updates.gender || c[4] || "M").toUpperCase(),
    updates.region || c[5] || "", updates.photoUrl || c[6] || "", updates.clubs || c[7] || "", c[8] || "", c[9] || "",
  ];
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.players}!A${sr}:J${sr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [updated] },
  });
  return respond(200, { success: true });
}

// Player self check-in: set a display nickname and/or photo for a player, live
// (no moderation). Upserts the Players row by name — only the display (col D)
// and photo (col G) are touched, everything else is preserved.
async function playerCheckin(body) {
  const name = String(body.name || "").trim();
  if (!name) return respond(400, { error: "name required" });
  const nickname = String(body.nickname || "").trim();
  const sheets = getSheets();
  const now = new Date().toISOString();
  let photoUrl = "";
  if (body.photo) {
    const safe = name.toLowerCase().replace(/[^a-z0-9]+/g, "-").slice(0, 40) || "player";
    // Primary: imgbb (same as the passport). Fallback: Google Drive, so check-in
    // still works if IMGBB_API_KEY isn't configured yet.
    try {
      photoUrl = await imgbbUpload(body.photo, `checkin_${safe}_${Date.now()}`);
    } catch (e) {
      console.error("checkin imgbb upload:", e.message);
      const folder = process.env.CHECKIN_DRIVE_FOLDER_ID || process.env.REG_DRIVE_FOLDER_ID || "";
      try { photoUrl = await uploadImageSmart(body.photo, `checkin_${safe}_${Date.now()}.jpg`, folder); }
      catch (e2) { console.error("checkin drive fallback:", e2.message); return respond(502, { error: "Photo upload failed" }); }
    }
  }
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((r) => (r[0] || "").trim().toLowerCase() === name.toLowerCase());
  if (ri === -1) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[ name, "", "FALSE", nickname || name, "M", "", photoUrl || "", "", now ]] },
    });
  } else {
    const c = rows[ri], sr = ri + 2;
    if (nickname) {
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${TABS.players}!D${sr}`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [[nickname]] },
      });
    }
    if (photoUrl) {
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${TABS.players}!G${sr}`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [[photoUrl]] },
      });
    }
  }
  return respond(200, { success: true, photoUrl, displayName: nickname || name });
}

async function claimProfile({ name, ig_handle, session_id }) {
  if (!name || !ig_handle) return respond(400, { error: "name and ig_handle required" });
  const sheets = getSheets();
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.claims}!A:E`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[name, ig_handle, session_id || "", "PENDING", now]] },
  });
  const existing = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:J` });
  const rows = existing.data.values || [];
  const ri = rows.findIndex((r) => r[0]?.toLowerCase() === name.toLowerCase());
  
  if (ri === -1) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[name, ig_handle, "TRUE", name, "M", "", "", "", now]] },
    });
  } else {
    const sr = ri + 2;
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.players}!B${sr}:C${sr}`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[ig_handle, "TRUE"]] },
    });
  }
  return respond(200, { success: true });
}

// ── VENUES ──
function venueTabName(name) {
  return `Venue_${name.replace(/[^a-zA-Z0-9]/g, "_")}`;
}

async function getVenues() {
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.venues}!A2:I` });
  const rows = res.data.values || [];
  const venues = rows.map((r) => ({
    name: r[0] || "", location: r[1] || "", region: r[2] || "", schedule: r[3] || "",
    prizePool: r[4] || "", contact: r[5] || "", logoUrl: r[6] || "", createdAt: r[7] || "", registerUrl: r[8] || "",
  }));
  return respond(200, { venues });
}

async function addVenue(body) {
  const { name, location, region, schedule, prizePool, contact, logoUrl, registerUrl } = body;
  if (!name) return respond(400, { error: "Venue name required" });
  const sheets = getSheets();
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.venues}!A:I`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[ name, location || "", region || "", schedule || "", prizePool || "", contact || "", logoUrl || "", now, registerUrl || "" ]] },
  });
  const tabName = venueTabName(name);
  try {
    const spreadsheet = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
    const exists = spreadsheet.data.sheets.some((s) => s.properties.title === tabName);
    if (!exists) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: tabName } } }] },
      });
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${tabName}!A1:J1`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [[ "Week", "Date", "P1_Team1", "P2_Team1", "P1_Team2", "P2_Team2", "Score_T1", "Score_T2", "Gender", "Source_URL" ]] },
      });
    }
  } catch (e) { console.error("Error creating venue tab:", e); }
  return respond(200, { success: true });
}

async function updateVenue(body) {
  const { name, updates } = body;
  if (!name || !updates) return respond(400, { error: "name and updates required" });
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.venues}!A2:I` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((r) => r[0]?.toLowerCase() === name.toLowerCase());
  if (ri === -1) return respond(404, { error: "Venue not found" });
  const sr = ri + 2, c = rows[ri];
  const updated = [
    updates.name || c[0] || "", updates.location || c[1] || "", updates.region || c[2] || "",
    updates.schedule || c[3] || "", updates.prizePool || c[4] || "", updates.contact || c[5] || "",
    updates.logoUrl || c[6] || "", c[7] || "", updates.registerUrl || c[8] || "",
  ];
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.venues}!A${sr}:I${sr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [updated] },
  });
  return respond(200, { success: true });
}

function getWeekNumber(d) {
  d = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
}

async function getVenueMatches(venueName, params) {
  const sheets = getSheets();
  const tab = venueTabName(venueName);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!A2:J` }).catch(() => ({ data: { values: [] } }));
  const rows = res.data.values || [];
  let matches = rows.map((r) => ({
    week: r[0] || "", date: r[1] || "", p1t1: r[2] || "", p2t1: r[3] || "", p1t2: r[4] || "", p2t2: r[5] || "",
    scoreT1: parseInt(r[6]) || 0, scoreT2: parseInt(r[7]) || 0, gender: (r[8] || "M").toUpperCase(), sourceUrl: r[9] || "",
  }));
  if (params.week) matches = matches.filter((m) => m.week === params.week);
  if (params.gender) matches = matches.filter((m) => m.gender === params.gender.toUpperCase());
  return respond(200, { matches, venue: venueName });
}

async function addVenueMatch(venueName, body) {
  const { matches } = body;
  if (!matches || !matches.length) return respond(400, { error: "matches array required" });
  const sheets = getSheets();
  const tab = venueTabName(venueName);
  const now = new Date().toISOString().split("T")[0];
  const weekNum = getWeekNumber(new Date());
  
  const rows = matches.map((m) => [
    m.week || `W${weekNum}`, m.date || now, m.p1t1 || "", m.p2t1 || "", m.p1t2 || "", m.p2t2 || "",
    m.scoreT1 || 0, m.scoreT2 || 0, (m.gender || "M").toUpperCase(), m.sourceUrl || ""
  ]);

  try {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${tab}!A:J`, valueInputOption: "USER_ENTERED",
      requestBody: { values: rows },
    });
  } catch (err) {
    return respond(500, { error: `Failed to write to venue tab. Make sure tab ${tab} exists.` });
  }

  // Create new players if they don't exist + keep every player's clubs list current
  const newPlayers = [];
  let clubsUpdated = 0;
  try {
    const allPlayersNames = [...new Set(matches.flatMap((m) => [m.p1t1, m.p2t1, m.p1t2, m.p2t2]).filter(Boolean))];
    // Read name (col A) + clubs (col H) so we can append the venue to existing players.
    const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:H` });
    const pRows = pRes.data.values || [];
    const idx = {}; // lowercaseName -> { row: sheetRowNumber|null, clubs: string }
    pRows.forEach((r, i) => { idx[(r[0] || "").toLowerCase()] = { row: i + 2, clubs: r[7] || "" }; });

    const isoNow = new Date().toISOString();
    const seedElo = parseInt(body.startElo) || levelToElo(body.level) || 1200;
    const clubUpdates = []; // batched column-H writes for existing players

    for (const p of allPlayersNames) {
      const key = p.toLowerCase();
      if (!idx[key]) {
        // brand-new player — seed clubs with this venue
        newPlayers.push(p);
        await sheets.spreadsheets.values.append({
          spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED",
          requestBody: { values: [[ p, "", "FALSE", p, "M", "", "", venueName, isoNow ]] },
        });
        await sheets.spreadsheets.values.append({
          spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
          requestBody: { values: [["INITIAL", p, seedElo, 0, 0, 0, isoNow]] },
        });
        idx[key] = { row: null, clubs: venueName }; // mark as seen this batch
      } else {
        // existing player — append this venue to clubs if not already there
        const merged = mergeClub(idx[key].clubs, venueName);
        if (merged !== null && idx[key].row) {
          idx[key].clubs = merged;
          clubUpdates.push({ range: `${TABS.players}!H${idx[key].row}`, values: [[merged]] });
        }
      }
    }

    if (clubUpdates.length) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: SHEET_ID,
        requestBody: { valueInputOption: "USER_ENTERED", data: clubUpdates },
      });
      clubsUpdated = clubUpdates.length;
    }
  } catch(e) { console.warn("Player auto-create / clubs update error:", e) }

  return respond(200, { success: true, added: rows.length, newPlayers, clubsUpdated });
}

// One-shot backfill. Two distinct sources, two distinct columns:
//   - Column H (clubs)       <- venue/community a player has played venue matches at
//   - Column K (tournaments) <- named tournament EVENTS a player has entered
// Manually-entered values already in either cell are preserved (kept first).
async function syncPlayerClubs() {
  const sheets = getSheets();

  // mergeSet: combine an existing comma cell with a Set of new labels, preserving order
  // (existing manual entries first, then new ones), deduped case-insensitively.
  const mergeSet = (cell, set) => {
    const existing = String(cell || "").split(",").map((s) => s.trim()).filter(Boolean);
    const seen = new Set(existing.map((s) => s.toLowerCase()));
    const out = [...existing];
    set.forEach((v) => { if (!seen.has(String(v).toLowerCase())) { out.push(v); seen.add(String(v).toLowerCase()); } });
    return out.join(", ");
  };

  // 1. Venue/community: scan each venue match tab (players in cols C/D/E/F = idx 2..5)
  const vRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.venues}!A2:A` });
  const venueNames = (vRes.data.values || []).map((r) => r[0]).filter(Boolean);
  const venueByPlayer = {}; // lowercaseName -> Set(venueName)
  for (const vName of venueNames) {
    const tab = venueTabName(vName);
    const r = await sheets.spreadsheets.values
      .get({ spreadsheetId: SHEET_ID, range: `${tab}!A2:F` })
      .catch(() => ({ data: { values: [] } }));
    for (const row of (r.data.values || [])) {
      [row[2], row[3], row[4], row[5]].filter(Boolean).forEach((pname) => {
        const key = String(pname).trim().toLowerCase();
        if (!key) return;
        (venueByPlayer[key] || (venueByPlayer[key] = new Set())).add(vName);
      });
    }
  }

  // 2. Tournaments: entrant players get the EVENT NAME of the tournament they entered.
  //    Chain: Tournament_Entrants.Tournament_ID -> Tournaments.Event_ID -> Tournament_Events.Name
  const tournByPlayer = {}; // lowercaseName -> Set(eventName)
  let tournamentEntrants = 0;
  try {
    // Event_ID(0), Name(1) -> label = event Name only (venue is intentionally NOT recorded)
    const evRes = await sheets.spreadsheets.values
      .get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:B` })
      .catch(() => ({ data: { values: [] } }));
    const eventName = {}; // Event_ID -> tournament label
    (evRes.data.values || []).forEach((r) => {
      if (r[0]) eventName[r[0]] = (r[1] && String(r[1]).trim()) || "";
    });

    // Tournament_ID(0), Event_ID(1)
    const tRes = await sheets.spreadsheets.values
      .get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:B` })
      .catch(() => ({ data: { values: [] } }));
    const tourEvent = {}; // Tournament_ID -> Event_ID
    (tRes.data.values || []).forEach((r) => { if (r[0]) tourEvent[r[0]] = r[1] || ""; });

    // Tournament_ID(0), Entrant_ID(1), Player1_Name(2), _(3), Player2_Name(4)
    const enRes = await sheets.spreadsheets.values
      .get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:E` })
      .catch(() => ({ data: { values: [] } }));
    (enRes.data.values || []).forEach((r) => {
      const label = eventName[tourEvent[r[0]]];
      if (!label) return;
      [r[2], r[4]].filter(Boolean).forEach((pname) => {
        const key = String(pname).trim().toLowerCase();
        if (!key) return;
        (tournByPlayer[key] || (tournByPlayer[key] = new Set())).add(label);
        tournamentEntrants++;
      });
    });
  } catch (e) { console.warn("Tournament clubs scan error:", e); }

  // 3. Read players A:K, write H (venue/community) and K (tournaments) separately.
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const pRows = pRes.data.values || [];
  const updates = [];
  let clubsChanged = 0, tournChanged = 0;
  pRows.forEach((row, i) => {
    const key = (row[0] || "").trim().toLowerCase();
    const rowNum = i + 2;

    const vset = venueByPlayer[key];
    if (vset && vset.size) {
      const joined = mergeSet(row[7], vset);
      if (joined !== String(row[7] || "")) { updates.push({ range: `${TABS.players}!H${rowNum}`, values: [[joined]] }); clubsChanged++; }
    }

    const tset = tournByPlayer[key];
    if (tset && tset.size) {
      const joined = mergeSet(row[10], tset);
      if (joined !== String(row[10] || "")) { updates.push({ range: `${TABS.players}!K${rowNum}`, values: [[joined]] }); tournChanged++; }
    }
  });

  if (updates.length) {
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: SHEET_ID,
      requestBody: { valueInputOption: "USER_ENTERED", data: updates },
    });
  }

  return respond(200, {
    success: true,
    engine: "clubs-sync-v3",
    venuesScanned: venueNames.length,
    tournamentEntrantsScanned: tournamentEntrants,
    clubsUpdated: clubsChanged,
    tournamentsUpdated: tournChanged,
  });
}

async function getVenueWeeklyRanking(venueName, params) {
  const week = params.week || `W${getWeekNumber(new Date())}`;
  const sheets = getSheets();
  const tab = venueTabName(venueName);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!A2:I` }).catch(() => ({ data: { values: [] } }));
  const rows = res.data.values || [];
  const weekMatches = rows.filter((r) => r[0] === week);
  const stats = {};
  
  weekMatches.forEach((r) => {
    const t1 = [r[2], r[3]].filter(Boolean);
    const t2 = [r[4], r[5]].filter(Boolean);
    const s1 = parseInt(r[6]) || 0;
    const s2 = parseInt(r[7]) || 0;
    const gender = (r[8] || "M").toUpperCase();
    
    [...t1, ...t2].forEach((p) => { if (!stats[p]) stats[p] = { w: 0, l: 0, played: 0, gender }; });
    if (s1 > s2) {
      t1.forEach((p) => { stats[p].w++; stats[p].played++; });
      t2.forEach((p) => { stats[p].l++; stats[p].played++; });
    } else if (s2 > s1) {
      t2.forEach((p) => { stats[p].w++; stats[p].played++; });
      t1.forEach((p) => { stats[p].l++; stats[p].played++; });
    } else {
      [...t1, ...t2].forEach((p) => { stats[p].played++; });
    }
  });

  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const eRows = eRes.data.values || [];
  const latestElo = {};
  eRows.forEach((r) => { if (r[1]) latestElo[r[1].toLowerCase()] = parseInt(r[2]) || 1350; });

  // Join the global Players tab so the leaderboard can show photos/display names.
  // Match by normalised name (case/space-insensitive) to survive minor mismatches.
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` }).catch(() => ({ data: { values: [] } }));
  const info = {};
  (pRes.data.values || []).forEach((r) => {
    if (!r[0]) return;
    info[normName(r[0])] = { displayName: r[3] || r[0], verified: r[2] === "TRUE", photoUrl: r[6] || "", region: r[5] || "" };
  });

  let ranking = Object.keys(stats).map((p) => {
    const gi = info[normName(p)] || {};
    return {
      name: p, displayName: gi.displayName || p, w: stats[p].w, l: stats[p].l, played: stats[p].played,
      gender: stats[p].gender, elo: latestElo[p.toLowerCase()] || 1350,
      photoUrl: gi.photoUrl || "", verified: !!gi.verified, region: gi.region || "",
    };
  });

  ranking.sort((a, b) => b.w - a.w || b.elo - a.elo);
  if (params.gender) ranking = ranking.filter((p) => p.gender === params.gender.toUpperCase());
  return respond(200, { week, venue: venueName, ranking });
}

// ── SESSIONS ──
async function saveSession(body) {
  const { sessionName, venue, sourceUrl, matchCount, playerCount, players, matches, elo_results } = body;
  const sheets = getSheets();
  const sessionId = `SES_${Date.now()}`;
  const now = new Date().toISOString();
  
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A:I`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[ sessionId, sessionName || "Manual Entry", sourceUrl || "", "Americano", "N/A", venue || "Unknown", playerCount || 0, matchCount || 0, now ]] },
  });

  if (elo_results && elo_results.length > 0) {
    const eloRows = elo_results.map(r => [
        sessionId, r.player, r.new_elo || 1350, r.elo_change || 0, 
        r.w || 0, r.l || 0, now
    ]);
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
      requestBody: { values: eloRows },
    });
  }

  return respond(200, { success: true, sessionId });
}

async function listSessions(params) {
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A2:I` });
  const rows = res.data.values || [];
  let sessions = rows.map((r) => ({
    id: r[0], name: r[1], sourceUrl: r[2], format: r[3], courts: r[4], venue: r[5], playerCount: r[6], roundCount: r[7], createdAt: r[8],
  }));
  if (params.venue) sessions = sessions.filter((s) => s.venue.toLowerCase().includes(params.venue.toLowerCase()));
  return respond(200, { sessions });
}

// ── ELO / LEADERBOARD ──
async function getLatestElo() {
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const rows = res.data.values || [];
  const latest = {};
  rows.forEach((r) => {
    if (r[1]) {
      latest[r[1]] = { sessionId: r[0], elo: parseInt(r[2]) || 1350, delta: parseInt(r[3]) || 0, w: parseInt(r[4]) || 0, l: parseInt(r[5]) || 0, timestamp: r[6] || "" };
    }
  });
  return respond(200, { players: latest });
}

async function getEloHistory(player) {
  if (!player) return respond(400, { error: "player param required" });
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const rows = res.data.values || [];
  const history = rows.filter((r) => r[1]?.toLowerCase() === player.toLowerCase()).map((r) => ({
    sessionId: r[0], elo: parseInt(r[2]) || 1350, delta: parseInt(r[3]) || 0, w: parseInt(r[4]) || 0, l: parseInt(r[5]) || 0, timestamp: r[6] || "",
  }));
  return respond(200, { player, history });
}

function getTierName(elo) {
  if (elo >= 3000) return "Platinum";
  if (elo >= 2500) return "Gold";
  if (elo >= 2100) return "Silver";
  if (elo >= 1800) return "Upper Bronze";
  if (elo >= 1500) return "Bronze";
  if (elo >= 1200) return "Lower Bronze";
  if (elo >= 900) return "Upper Beginner";
  return "Beginner";
}

async function getNationalLeaderboard(params) {
  const sheets = getSheets();
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const pRows = pRes.data.values || [];
  const playersInfo = {};
  pRows.forEach((r) => {
    if (r[0]) {
      playersInfo[r[0].toLowerCase()] = {
        name: r[0], ig: r[1] || "", verified: r[2] === "TRUE",
        displayName: r[3] || r[0], gender: (r[4] || "M").toUpperCase(),
        region: r[5] || "", photoUrl: r[6] || "", clubs: r[7] || "", winnerAt: r[9] || "", tournaments: r[10] || "",
      };
    }
  });

  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const eRows = eRes.data.values || [];

  // Build full stats per player from ELO_Log
  // Each row: [sessionId, name, elo, delta, w, l, timestamp]
  const playerStats = {};
  eRows.forEach((r) => {
    if (!r[1]) return;
    const k = r[1].toLowerCase();
    if (!playerStats[k]) {
      playerStats[k] = {
        elo: 1350,
        totalW: 0,
        totalL: 0,
        history: [],   // [{delta, timestamp}] for streak calculation
      };
    }
    const elo    = parseInt(r[2]) || 1350;
    const delta  = parseInt(r[3]) || 0;
    const w      = parseInt(r[4]) || 0;
    const l      = parseInt(r[5]) || 0;
    const ts     = r[6] || "";

    // Always update to latest ELO (rows are in append order, last = current)
    if (r[0] !== "INITIAL") {
      playerStats[k].elo     = elo;
      playerStats[k].totalW += w;
      playerStats[k].totalL += l;
      playerStats[k].history.push({ delta, timestamp: ts });
    } else {
      // INITIAL row: only set ELO if no other row yet
      if (playerStats[k].history.length === 0) {
        playerStats[k].elo = elo;
      }
    }
  });

  // Compute winRate + streak per player
  Object.keys(playerStats).forEach((k) => {
    const ps = playerStats[k];
    const totalMatches = ps.totalW + ps.totalL;
    ps.totalMatches = totalMatches;
    ps.winRate = totalMatches > 0 ? Math.round((ps.totalW / totalMatches) * 100) : 0;

    // Streak: walk history backwards
    let streak = 0, streakType = "";
    for (let i = ps.history.length - 1; i >= 0; i--) {
      const d = ps.history[i].delta;
      if (d > 0) {
        if (streakType === "" || streakType === "W") { streak++; streakType = "W"; } else break;
      } else if (d < 0) {
        if (streakType === "" || streakType === "L") { streak++; streakType = "L"; } else break;
      } else break; // delta 0 = draw / calibration row, stop streak
    }
    ps.streak = streak > 0 ? `${streak}${streakType}` : "—";
    delete ps.history; // don't send raw history in leaderboard response
  });

  let leaderboard = Object.keys(playerStats).map((k) => {
    const ps  = playerStats[k];
    const elo = ps.elo;
    const info = playersInfo[k] || { name: k, displayName: k, gender: "M", region: "", clubs: "", verified: false, photoUrl: "", winnerAt: "", tournaments: "" };
    return {
      ...info,
      elo,
      level:        getTierName(elo),
      totalMatches: ps.totalMatches,
      totalW:       ps.totalW,
      totalL:       ps.totalL,
      winRate:      ps.winRate,
      streak:       ps.streak,
    };
  });

  leaderboard.sort((a, b) => b.elo - a.elo);

  if (params.gender) leaderboard = leaderboard.filter((p) => p.gender === params.gender.toUpperCase());
  if (params.region) leaderboard = leaderboard.filter((p) => p.region.toLowerCase().includes(params.region.toLowerCase()));
  if (params.level) leaderboard = leaderboard.filter((p) => p.level.toLowerCase().replace(/\s/g, "") === params.level.toLowerCase().replace(/\s/g, ""));
  
  if (params.search) {
    const q = params.search.toLowerCase();
    leaderboard = leaderboard.filter((p) => p.name.toLowerCase().includes(q) || p.displayName.toLowerCase().includes(q));
  }
  
  if (params.venue) {
    const v = params.venue.toLowerCase();
    leaderboard = leaderboard.filter((p) => (p.clubs || "").toLowerCase().includes(v));
  }

  const page = parseInt(params.page) || 1;
  const limit = parseInt(params.limit) || 20;
  const start = (page - 1) * limit;
  const paginated = leaderboard.slice(start, start + limit);

  return respond(200, {
    leaderboard: paginated, total: leaderboard.length, page, limit,
    totalPages: Math.ceil(leaderboard.length / limit)
  });
}

// ── PARSE AMERICANO-PADEL.COM (FETCH FIX) ──
async function parseAmericanoUrl({ url, venue, gender }) {
  if (!url) return respond(400, { error: "URL is required" });
  if (!url.includes("americano-padel.com/r/"))
    return respond(400, { error: "Only americano-padel.com URLs supported" });
  try {
    const fetchUrl = url.includes("?ln=") ? url : `${url}?ln=en`;
    
    // Menggunakan fetch untuk handle redirect
    const response = await fetch(fetchUrl, {
      headers: { 
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8"
      }
    });

    if (!response.ok) throw new Error(`Server responded with status: ${response.status}`);
    const html = await response.text();

    const titleMatch = html.match(/<h1[^>]*>([^<]+)<\/h1>/i) || html.match(/<title>([^<]+)<\/title>/i);
    let sessionName = titleMatch ? titleMatch[1].replace("Americano Padel app - ", "").trim() : "Imported Session";

    const standings = [];
    const standingsRegex = /<td[^>]*player-pos[^>]*>\s*(\d+)\.\s*<\/td>\s*<td>([^<]+)<\/td>\s*<td[^>]*win-loss-tie[^>]*>\s*(\d+)-(\d+)-(\d+)\s*<\/td>\s*<td[^>]*points-diff[^>]*>\s*([^<]+)<\/td>[\s\S]*?<span class="points">\s*(\d+)\s*<\/span>/gi;
    let sM;
    while ((sM = standingsRegex.exec(html)) !== null) {
      standings.push({
        rank: parseInt(sM[1]), name: sM[2].trim(),
        w: parseInt(sM[3]), l: parseInt(sM[4]), t: parseInt(sM[5]),
        diff: parseInt(sM[6]), points: parseInt(sM[7]),
      });
    }

    const matches = [];
    const roundBlocks = html.split(/Round\s+#(\d+)/i);
    
    for (let i = 1; i < roundBlocks.length; i += 2) {
      const roundNum = parseInt(roundBlocks[i]);
      const block = roundBlocks[i + 1] || "";
      const courtBlocks = block.split(/Court\s+(\d+)/i);
      
      for (let j = 1; j < courtBlocks.length; j += 2) {
        const courtNum = parseInt(courtBlocks[j]);
        const cb = courtBlocks[j + 1] || "";

        const nameRegex = /<div[^>]*class="[^"]*team[12][^"]*"[^>]*>\s*([^<]+)\s*<\/div>/gi;
        const names = [];
        let nM;
        while ((nM = nameRegex.exec(cb)) !== null) names.push(nM[1].trim());

        const scoreRegex = /<div[^>]*id="match_\d+_team_[12]_result"[^>]*>\s*(\d+)\s*<\/div>/gi;
        const scores = [];
        let scM;
        while ((scM = scoreRegex.exec(cb)) !== null) scores.push(parseInt(scM[1], 10));

        if (names.length >= 4 && scores.length >= 2) {
          matches.push({
            round: roundNum, court: courtNum,
            p1t1: names[0], p2t1: names[1],
            p1t2: names[2], p2t2: names[3],
            scoreT1: scores[0], scoreT2: scores[1],
            gender: gender || "M",
          });
        }
      }
    }

    const allPlayers = standings.length > 0 ? standings.map((s) => s.name) : [...new Set(matches.flatMap((m) => [m.p1t1, m.p2t1, m.p1t2, m.p2t2]))];

    return respond(200, {
      success: true, sessionName, sourceUrl: url,
      playerCount: allPlayers.length, matchCount: matches.length,
      players: allPlayers, standings, matches,
    });
  } catch (err) {
    console.error("Parse error:", err);
    return respond(500, { error: `Failed to parse: ${err.message}` });
  }
}

// ── ADMINS ──
async function getAdmins() {
  const sheets = getSheets();
  await ensureAdminsTab(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A2:E` });
  const rows = res.data.values || [];
  const admins = rows.map((r) => { const role = String(r[2] || "venue_admin").toLowerCase().trim();
    return { username: r[0], role, venue: r[3] || "", events: role === "event_admin" ? eventListOf(r[3]) : [], createdAt: r[4] || "" }; });
  return respond(200, { admins });
}
// Kolom venue (D) menyimpan: nama venue (venue_admin) ATAU daftar eventId
// (event_admin, dipisah koma). Password DI-HASH.
function adminVenueField(body, fallback) {
  if (Array.isArray(body.events)) return body.events.filter(Boolean).join(",");
  if (body.venue != null) return String(body.venue);
  return fallback || "";
}
async function addAdmin(body) {
  const { username, password, role } = body;
  if (!username || !password) return respond(400, { error: "username and password required" });
  const sheets = getSheets();
  await ensureAdminsTab(sheets);
  const existing = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A2:E` });
  const rows = existing.data.values || [];
  const wantRole = String(role || "venue_admin").toLowerCase().trim();
  // Bootstrap: admin pertama boleh tanpa auth; selanjutnya wajib token superadmin.
  if (rows.length > 0 && !isSuperadmin(body)) return respond(403, { error: "Hanya superadmin yang bisa menambah admin." });
  if (rows.some((r) => (r[0] || "").trim() === username.trim())) return respond(409, { error: "Username sudah ada." });
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.admins}!A:E`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[username.trim(), hashPassword(password), wantRole, adminVenueField(body, ""), now]] },
  });
  return respond(200, { success: true });
}
async function adminUpdate(body) {
  const username = String((body && body.username) || "").trim();
  if (!username) return respond(400, { error: "username wajib" });
  const sheets = getSheets(); await ensureAdminsTab(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A2:E` });
  const rows = res.data.values || [];
  const idx = rows.findIndex((r) => (r[0] || "").trim() === username);
  if (idx < 0) return respond(404, { error: "Admin tidak ditemukan." });
  const sr = idx + 2, c = rows[idx];
  const role = body.role != null ? String(body.role).toLowerCase().trim() : String(c[2] || "venue_admin");
  const venue = adminVenueField(body, c[3] || "");
  const pw = body.password ? hashPassword(body.password) : (c[1] || "");
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A${sr}:E${sr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[username, pw, role, venue, c[4] || new Date().toISOString()]] } });
  return respond(200, { success: true });
}
async function adminDelete(body) {
  const username = String((body && body.username) || "").trim();
  if (!username) return respond(400, { error: "username wajib" });
  const sheets = getSheets(); await ensureAdminsTab(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.admins}!A2:E` });
  const rows = res.data.values || [];
  const idx = rows.findIndex((r) => (r[0] || "").trim() === username);
  if (idx < 0) return respond(404, { error: "Admin tidak ditemukan." });
  const isSuper = (r) => String(r[2] || "").toLowerCase().trim() === "superadmin";
  if (isSuper(rows[idx]) && rows.filter(isSuper).length <= 1) return respond(400, { error: "Tidak bisa menghapus superadmin terakhir." });
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID, fields: "sheets(properties(sheetId,title))" });
  const sh = (meta.data.sheets || []).find((s) => s.properties.title === TABS.admins);
  if (sh) await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ deleteDimension: { range: { sheetId: sh.properties.sheetId, dimension: "ROWS", startIndex: idx + 1, endIndex: idx + 2 } } } ] } });
  return respond(200, { success: true });
}
async function getSettings() {
  const sheets = getSheets();
  try {
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: SHEET_ID,
      range: "Settings!A2:B",
    });
    const rows = res.data.values || [];
    const settings = {};
    rows.forEach((r) => { if (r[0]) settings[r[0]] = r[1] || ""; });
    return respond(200, { settings });
  } catch (e) {
    // Settings tab may not exist yet — return defaults
    return respond(200, { settings: {} });
  }
}
// Upsert a single key/value into the Settings tab (self-bootstrapping). Used to
// pin the "live" courts event so the bare /court1../courtN links resolve to it.
async function setSetting(body) {
  const key = String((body && body.key) || "").trim();
  if (!key) return respond(400, { error: "key required" });
  const value = body && body.value != null ? String(body.value) : "";
  const sheets = getSheets();
  // Ensure the Settings tab exists (with a header row).
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  if (!existing.includes("Settings")) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: SHEET_ID,
      requestBody: { requests: [{ addSheet: { properties: { title: "Settings" } } }] },
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: "Settings!A1", valueInputOption: "RAW",
      requestBody: { values: [["Key", "Value"]] },
    });
  }
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: "Settings!A2:B" });
  const rows = res.data.values || [];
  const i = rows.findIndex((r) => r[0] === key);
  if (i === -1) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: "Settings!A:B", valueInputOption: "RAW",
      requestBody: { values: [[key, value]] },
    });
  } else {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `Settings!A${i + 2}:B${i + 2}`, valueInputOption: "RAW",
      requestBody: { values: [[key, value]] },
    });
  }
  return respond(200, { success: true, key, value });
}
// Slug used for the friendly /tv/<slug> and /mobile/<slug> URLs. Mirrors the
// client slugify() in tv.html/mobile.html so a stored slug and a name-derived one
// resolve identically.
function eventSlugify(s) {
  return String(s || "").toLowerCase().trim().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 80);
}
// Rename an event's DISPLAY name without changing its public /tv & /mobile URL.
// The slug lives in the events table (col W). Precedence: an explicit body.slug,
// then the already-stored slug, then a slug frozen from the CURRENT (pre-rename)
// name — so every screen shows the new name while existing links keep working.
async function tRenameEvent(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:W` });
  const rows = r.data.values || [];
  const idx = rows.findIndex((x) => x[0] === id);
  if (idx === -1) return respond(404, { error: "Event not found" });
  const oldName = String(rows[idx][1] || "");
  const storedSlug = String(rows[idx][22] || "").trim();
  const newName = String((body && body.name) || "").trim();
  if (!newName) return respond(400, { error: "Nama event tidak boleh kosong." });
  const wanted = (body && body.slug != null) ? eventSlugify(body.slug) : "";
  const slug = wanted || storedSlug || eventSlugify(oldName) || eventSlugify(id) || String(id).toLowerCase();
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!B${idx + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[newName]] },
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!W${idx + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[slug]] },
  });
  // Optional: update the event date (col D) and/or venue (col C) when provided.
  // Date is written RAW as "YYYY-MM-DD" so the boards parse it verbatim.
  let date = rows[idx][3] || "";
  if (body && body.date != null) {
    date = String(body.date).trim();
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_events}!D${idx + 2}`,
      valueInputOption: "RAW", requestBody: { values: [[date]] },
    });
  }
  if (body && body.venue != null) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_events}!C${idx + 2}`,
      valueInputOption: "USER_ENTERED", requestBody: { values: [[String(body.venue).trim()]] },
    });
  }
  return respond(200, { success: true, name: newName, slug, date });
}
// ==============================================================
// TOURNAMENT HANDLERS (Phase 1: events, tournaments, import, entrants)
// ==============================================================
async function tCreateEvent(body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const id = genId("EV");
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A:N`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[
      id, body.name || "Untitled Event", body.venue || "", body.date || "",
      body.startTime || "", parseInt(body.numCourts) || 1, parseInt(body.matchMinutes) || 15, now,
      "", "", "", "", "",            // I:M — reserved for public feed showcase
      body.adminUsername || "",      // N — owning admin
    ]] },
  });
  return respond(200, { success: true, eventId: id });
}

// ── PUBLIC FEED (Active PlayRank + Events + Event Highlight) ──
async function feedRows(sheets, range) {
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range });
    return res.data.values || [];
  } catch (e) {
    return [];
  }
}
function feedTrue(v) {
  return String(v == null ? "" : v).trim().toUpperCase() === "TRUE";
}
async function getPublicFeed() {
  const sheets = getSheets();
  const [pr, ev] = await Promise.all([
    feedRows(sheets, `${TABS.playrank_active}!A2:M`),
    feedRows(sheets, `${TABS.t_events}!A2:M`),
  ]);
  const activePlayrank = pr
    .filter((r) => r[0] || r[1])
    .map((r) => ({
      id: r[0] || "", title: r[1] || "", venue: r[2] || "", level: r[3] || "",
      gender: r[4] || "", format: r[5] || "", weekStart: r[6] || "", weekEnd: r[7] || "",
      status: (r[8] || "").toString().toLowerCase(), players: r[9] || "", leader: r[10] || "",
      url: r[11] || "", highlight: feedTrue(r[12]),
    }));
  const events = ev
    .filter((r) => r[0] || r[1])
    .map((r) => ({
      id: r[0] || "", name: r[1] || "", venue: r[2] || "", date: r[3] || "",
      startTime: r[4] || "", status: (r[8] || "").toString().toLowerCase(),
      // col K (index 10) now holds per-event court display names (JSON), not a feed
      // category, so it is intentionally not surfaced here.
      format: r[9] || "", category: "", url: r[11] || "", highlight: feedTrue(r[12]),
    }));
  const norm = []
    .concat(activePlayrank.map((p) => ({
      type: "playrank", title: p.title || p.venue, venue: p.venue,
      date: p.weekStart || p.weekEnd || "", status: p.status, url: p.url, highlight: p.highlight,
    })))
    .concat(events.map((e) => ({
      type: "tournament", title: e.name, venue: e.venue,
      date: e.date || "", status: e.status, url: e.url, highlight: e.highlight,
    })));
  let highlight = norm.filter((x) => x.highlight);
  if (!highlight.length) {
    const rank = { live: 0, active: 0, upcoming: 1 };
    highlight = norm
      .filter((x) => x.status !== "completed" && x.status !== "finished")
      .sort((a, b) =>
        (rank[a.status] == null ? 2 : rank[a.status]) - (rank[b.status] == null ? 2 : rank[b.status]) ||
        String(a.date).localeCompare(String(b.date))
      );
  } else {
    highlight = highlight.sort((a, b) => String(a.date).localeCompare(String(b.date)));
  }
  highlight = highlight.slice(0, 3);
  return respond(200, { activePlayrank, events, highlight });
}

// Per-event TV LED theme: a small JSON of color overrides stored in event col I
// (index 8). Only known keys with hex values are honored. Empty => default theme.
function parseTvTheme(raw) {
  const s = String(raw || "").trim();
  if (!s) return null;
  let o; try { o = JSON.parse(s); } catch (e) { return null; }
  if (!o || typeof o !== "object") return null;
  const allow = ["bg", "panel", "line", "text", "muted", "accent", "accent2"];
  const out = {};
  for (const k of allow) { const v = String(o[k] || "").trim(); if (/^#[0-9a-fA-F]{3,8}$/.test(v)) out[k] = v; }
  return Object.keys(out).length ? out : null;
}
// Save (or clear) an event's TV LED color theme to event col I. Sanitizes to known
// keys with hex values; an empty/invalid theme clears the cell (back to default).
// Reassign an event's owning admin (col N). This controls who sees the event in
// the engine's event list (non-superadmins only see events they own). Mirrors the
// event-scoped update pattern of tSetTvTheme; no auth/token change.
async function tAssignAdmin(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:A` });
  const idx = (r.data.values || []).findIndex((x) => x[0] === id);
  if (idx === -1) return respond(404, { error: "Event not found" });
  const adminUsername = String((body && body.adminUsername) || "").trim();
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!N${idx + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[adminUsername]] },
  });
  return respond(200, { success: true, adminUsername });
}
async function tSetTvTheme(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:A` });
  const idx = (r.data.values || []).findIndex((x) => x[0] === id);
  if (idx === -1) return respond(404, { error: "Event not found" });
  const allow = ["bg", "panel", "line", "text", "muted", "accent", "accent2"];
  const t = (body && body.theme && typeof body.theme === "object") ? body.theme : {};
  const clean = {};
  for (const k of allow) { const v = String(t[k] || "").trim(); if (/^#[0-9a-fA-F]{3,8}$/.test(v)) clean[k] = v; }
  const json = Object.keys(clean).length ? JSON.stringify(clean) : "";
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!I${idx + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[json]] },
  });
  return respond(200, { success: true, theme: Object.keys(clean).length ? clean : null });
}
// Per-event court display names { "1":"Linea Court", ... } are stored on the event's own
// row in Tournament_Events column K (index 10) as a JSON string — the same proven write
// pattern as the TV theme (col I). This sheet cannot create new tabs (addSheet silently
// no-ops on the pinned googleapis) and cannot widen a grid, so a dedicated tab or a far
// column is unreliable; col K is an existing in-grid column that is written nowhere else
// (it was reserved as an unused public-feed "category" slot). Display-only; court numbers
// stay the source of truth.
const CN_COL = "K";          // Tournament_Events column K
const CN_IDX = 10;           // ...its 0-based index
function cnParse(raw) {
  if (!raw) return {};
  try { const m = JSON.parse(raw); return (m && typeof m === "object") ? m : {}; } catch (e) { return {}; }
}
async function tSetCourtNames(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:A` });
  const idx = (r.data.values || []).findIndex((x) => x[0] === id);
  if (idx === -1) return respond(404, { error: "Event not found" });
  const m = (body && body.courtNames && typeof body.courtNames === "object") ? body.courtNames : {};
  const clean = {};
  for (const k of Object.keys(m)) { const key = String(k).trim(); const name = String(m[k] || "").trim().slice(0, 60); if (key && name) clean[key] = name; }
  const json = Object.keys(clean).length ? JSON.stringify(clean) : "";
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_events}!${CN_COL}${idx + 2}`,
    valueInputOption: "RAW", requestBody: { values: [[json]] },
  });
  return respond(200, { success: true, courtNames: clean });
}
async function tGetCourtNames(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:${CN_COL}` });
  const row = (r.data.values || []).find((x) => x[0] === id);
  return respond(200, { courtNames: row ? cnParse(row[CN_IDX]) : {} });
}
async function tListEvents(params = {}) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:W` });
  let events = (r.data.values || []).map((x) => ({
    eventId: x[0], name: x[1], venue: x[2], date: x[3], startTime: x[4],
    numCourts: parseInt(x[5]) || 0, matchMinutes: parseInt(x[6]) || 15, createdAt: x[7],
    tvTheme: parseTvTheme(x[8]),   // col I — TV LED color theme
    adminUsername: x[13] || "",   // col N — owning admin
    // Frozen public URL slug (events col W): an admin can rename the event without
    // moving its /tv & /mobile URL. Falls back to the name-derived slug when unset.
    slug: String(x[22] || "").trim() || eventSlugify(x[1]),
    // cols O:V — up to 4 optional break windows
    breaks: [0, 1, 2, 3].map((i) => ({ start: x[14 + i * 2] || "", end: x[15 + i * 2] || "" })).filter((b) => b.start || b.end),
    breakStart: x[14] || "", breakEnd: x[15] || "",   // legacy single-break compat
  }));
  // Per-admin scoping for the engine: a regular admin sees ONLY the events they
  // created; a superadmin sees every event. Ownerless/legacy events are visible
  // only to superadmins (a regular admin can no longer see them).
  // Note: `admin` is only sent by the authenticated engine; public callers (mobile/
  // TV/check-in slug resolution) send no admin and still get the full list.
  const admin = (params.admin || "").trim();
  const role = (params.role || "").trim().toLowerCase();
  if (admin && role !== "superadmin") {
    events = events.filter((e) => e.adminUsername === admin);
  }
  return respond(200, { events });
}

// ---- Panel Panitia (no-login committee dashboard) ----
// Stateless, non-guessable link: "<slug>-<6 chars of HMAC(eventId)>". No storage,
// so it works on the Supabase shim (the Settings tab isn't mapped there) and the
// link stays stable per event. The HMAC secret keeps the suffix from being guessed.
function panitiaSecret() {
  return process.env.SUPABASE_SERVICE_KEY || process.env.GOOGLE_PRIVATE_KEY || process.env.GOOGLE_SHEET_ID || "tp-panitia-fallback";
}
function panitiaMakeToken(eventId, slug) {
  const crypto = require("crypto");
  const dig = crypto.createHmac("sha256", panitiaSecret()).update("panitia:" + String(eventId)).digest();
  const abc = "abcdefghijkmnpqrstuvwxyz23456789"; // no ambiguous 0/o/1/l
  let suffix = ""; for (let i = 0; i < 6; i++) suffix += abc[dig[i] % abc.length];
  return slug + "-" + suffix;
}
// GET /api/panitia/ensure/<eventId> → return the committee link for an event.
async function panitiaEnsure(eventId) {
  eventId = String(eventId || "").trim();
  if (!eventId) return respond(400, { error: "eventId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:W` });
  const row = (evRes.data.values || []).find((x) => x[0] === eventId);
  if (!row) return respond(404, { error: "Event not found" });
  const slug = String(row[22] || "").trim() || eventSlugify(row[1]);
  const token = panitiaMakeToken(eventId, slug);
  return respond(200, { token, slug, url: "/panitia/" + token });
}
// GET /api/panitia/<token> → resolve token to a public, read-only event summary.
async function panitiaData(token) {
  token = String(token || "").trim();
  if (!token) return respond(400, { error: "token required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:W` });
  const rows = evRes.data.values || [];
  let x = null;
  for (const r of rows) {
    const s = String(r[22] || "").trim() || eventSlugify(r[1]);
    if (panitiaMakeToken(r[0], s) === token) { x = r; break; }
  }
  if (!x) return respond(404, { error: "Panel tidak ditemukan atau link sudah diganti." });
  const eventId = x[0];
  const slug = String(x[22] || "").trim() || eventSlugify(x[1]);
  const numCourts = parseInt(x[5]) || 0;
  let categories = 0, pairs = 0;
  try {
    const tRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:B` });
    const tids = (tRes.data.values || []).filter((r) => r[1] === eventId).map((r) => r[0]);
    categories = tids.length;
    const tset = new Set(tids);
    const enRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:A` });
    pairs = (enRes.data.values || []).filter((r) => tset.has(r[0])).length;
  } catch (e) { /* counts are best-effort */ }
  return respond(200, {
    token, eventId, name: x[1] || "", venue: x[2] || "", date: x[3] || "",
    startTime: x[4] || "", numCourts, matchMinutes: parseInt(x[6]) || 15, slug, categories, pairs,
  });
}

async function tCreateTournament(body) {
  if (!body.eventId) return respond(400, { error: "eventId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const id = genId("TM");
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A:J`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[
      id, body.eventId, catCode(body.category), String(body.level || "lower_bronze").toLowerCase().trim(),
      String(body.format || "SINGLE").toUpperCase(), parseInt(body.groupSizeTarget) || 4,
      parseInt(body.advancersPerGroup) || 2, "SETUP", body.adminUsername || "", now,
    ]] },
  });
  // Sistem peringkat grup (opsional, dipilih saat setup), disimpan di Settings agar
  // tidak mengubah skema kolom. rankMode: "points" (3-1-0) atau "wins" (default).
  // tieMode: pemisah saat seri — "pct" (persentase/dokumen) atau "pd" (lama, default).
  const rankMode = normRankMode(body.rankMode);
  const tieMode = normTieMode(body.tieMode);
  // Skor per match: "bo3" (best-of-3 set) atau "single" (default). Disimpan di Settings.
  const scoreMode = normScoreMode(body.scoreMode);
  try {
    if (rankMode === "points") await setSetting({ key: "rankMode_" + id, value: "points" });
    if (tieMode === "pct") await setSetting({ key: "tieMode_" + id, value: "pct" });
    if (scoreMode === "bo3") await setSetting({ key: "scoreMode_" + id, value: "bo3" });
  } catch (e) {}
  return respond(200, { success: true, tournamentId: id, rankMode, tieMode, scoreMode });
}

// Fix a mistakenly-chosen category level fast. Updates the category's level and
// re-seeds the STARTING ELO of the players this category created as new (their
// INITIAL ELO_Log row) plus the entrant/group seed averages. Groups & the
// schedule are untouched — they don't depend on level (the draw is random).
async function tUpdateLevel(id, body) {
  const newLevel = String((body && body.level) || "").toLowerCase().trim();
  if (!newLevel) return respond(400, { error: "Level wajib diisi" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const t = await tGetTournamentRow(sheets, id);
  if (!t) return respond(404, { error: "Tournament not found" });
  const newStart = levelToElo(newLevel);
  const oldStart = levelToElo(t.tournament.level);

  // 1) Update the category's Level column (D).
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!D${t.rowIndex}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[newLevel]] },
  });

  const [enRes, elRes, grRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:H` }),
  ]);
  const enRows = enRes.data.values || [], elRows = elRes.data.values || [], grRows = grRes.data.values || [];

  // Players this category created as NEW (entrant flags cols H/I).
  const newPlayers = new Set();
  for (const r of enRows) {
    if (r[0] !== id) continue;
    if ((r[7] || "") === "TRUE" && r[2]) newPlayers.add(normName(r[2]));
    if ((r[8] || "") === "TRUE" && r[4]) newPlayers.add(normName(r[4]));
  }

  // 2) Re-seed those players' INITIAL ELO_Log row to the new level's ELO.
  const eloUpdates = [];
  let reseeded = 0;
  for (let i = 0; i < elRows.length; i++) {
    const r = elRows[i];
    if (String(r[0] || "").toUpperCase() !== "INITIAL") continue;
    if (!newPlayers.has(normName(r[1]))) continue;
    if (parseInt(r[2]) === newStart) continue;
    const row = r.slice(); while (row.length < 7) row.push("");
    row[2] = newStart;
    eloUpdates.push({ range: `${TABS.elo_log}!A${i + 2}:G${i + 2}`, values: [row] });
    reseeded++;
  }
  if (eloUpdates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: eloUpdates } });

  // Current ELO per player: latest from ELO_Log, then override new players to newStart.
  const eloByName = new Map();
  for (const r of elRows) { const v = parseInt(r[2]); if (!isNaN(v)) eloByName.set(normName(r[1]), v); }
  for (const nm of newPlayers) eloByName.set(nm, newStart);
  const curElo = (nm) => (eloByName.has(nm) ? eloByName.get(nm) : newStart);

  // 3) Recompute entrant seeds (avg of the pair's current ELO).
  const seedUpdates = [];
  let updatedEntrants = 0;
  for (let i = 0; i < enRows.length; i++) {
    const r = enRows[i];
    if (r[0] !== id) continue;
    const seed = Math.round((curElo(normName(r[2])) + curElo(normName(r[4]))) / 2);
    if (parseInt(r[6]) === seed) continue;
    const row = r.slice(); while (row.length < 11) row.push("");
    row[6] = seed;
    seedUpdates.push({ range: `${TABS.t_entrants}!A${i + 2}:K${i + 2}`, values: [row] });
    updatedEntrants++;
  }
  if (seedUpdates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: seedUpdates } });

  // 4) Keep the group cards' seed numbers consistent (display only — membership
  //    and schedule are left exactly as drawn).
  const groupUpdates = [];
  for (let i = 0; i < grRows.length; i++) {
    const r = grRows[i];
    if (r[0] !== id) continue;
    const seed = Math.round((curElo(normName(r[4])) + curElo(normName(r[5]))) / 2);
    if (parseInt(r[6]) === seed) continue;
    const row = r.slice(); while (row.length < 8) row.push("");
    row[6] = seed;
    groupUpdates.push({ range: `${TABS.t_groups}!A${i + 2}:H${i + 2}`, values: [row] });
  }
  if (groupUpdates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: groupUpdates } });

  return respond(200, { success: true, level: newLevel, startElo: newStart, oldStartElo: oldStart, reseededPlayers: reseeded, updatedEntrants });
}

async function tListTournaments(params) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  // Ownership guard: a non-superadmin may only list categories of an event they own.
  const gAdmin = (params.admin || "").trim();
  const gRole = (params.role || "").trim().toLowerCase();
  if (gAdmin && gRole !== "superadmin" && params.eventId) {
    const er = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:N` });
    const ev = (er.data.values || []).find((x) => x[0] === params.eventId);
    if (!ev || (ev[13] || "") !== gAdmin) return respond(403, { error: "Not your tournament" });
  }
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:K` });
  let rows = r.data.values || [];
  if (params.eventId) rows = rows.filter((x) => x[1] === params.eventId);
  const tournaments = rows.map((x) => ({
    tournamentId: x[0], eventId: x[1], category: x[2], level: x[3], format: x[4],
    groupSizeTarget: parseInt(x[5]) || 4, advancersPerGroup: parseInt(x[6]) || 2,
    status: x[7], adminUsername: x[8], createdAt: x[9], startTime: normClock(x[10]) || "",
  }));
  return respond(200, { tournaments });
}

async function tGetTournamentRow(sheets, id) {
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const rows = r.data.values || [];
  const idx = rows.findIndex((x) => x[0] === id);
  if (idx === -1) return null;
  const x = rows[idx];
  return {
    rowIndex: idx + 2,
    tournament: {
      tournamentId: x[0], eventId: x[1], category: x[2], level: x[3], format: x[4],
      groupSizeTarget: parseInt(x[5]) || 4, advancersPerGroup: parseInt(x[6]) || 2,
      status: x[7], adminUsername: x[8], createdAt: x[9],
    },
  };
}

async function tGetTournament(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const t = await tGetTournamentRow(sheets, id);
  if (!t) return respond(404, { error: "Tournament not found" });
  const enr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:A` });
  const entrantCount = (enr.data.values || []).filter((x) => x[0] === id).length;
  const sMap = await readRankModes(sheets);
  const rankMode = rankModeFor(sMap, id), tieMode = tieModeFor(sMap, id), scoreMode = scoreModeFor(sMap, id);
  return respond(200, { tournament: { ...t.tournament, rankMode, tieMode, scoreMode }, entrantCount });
}

// Add one participant pair to Form_Responses (the tab the import reads). Lets
// admins register pairs from an in-app form instead of typing into the sheet.
// The optional `tournament` tag isolates the pair to a specific event so the
// import picks up exactly these rows (see tImport's per-tournament isolation).
async function tAddFormEntry(body) {
  const b = body || {};
  const p1 = String(b.player1_name || "").trim();
  const p2 = String(b.player2_name || "").trim();
  const category = String(b.category || "").trim();
  if (!p1 && !p2) return respond(400, { error: "Minimal satu nama pemain wajib diisi" });
  if (!category) return respond(400, { error: "Kategori wajib dipilih" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const now = new Date().toISOString();
  const row = [
    now, category, p1, String(b.player1_ig || "").trim(),
    p2, String(b.player2_ig || "").trim(),
    String(b.contact_wa || "").trim(), String(b.tournament || "").trim(),
  ];
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_form}!A:H`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [row] },
  });
  return respond(200, { ok: true });
}

// Bulk add many participant pairs at once (paste-from-Excel). One append call.
async function tAddFormEntries(body) {
  const b = body || {};
  const category = String(b.category || "").trim();
  const tournament = String(b.tournament || "").trim();
  if (!category) return respond(400, { error: "Kategori wajib dipilih" });
  const rows = Array.isArray(b.rows) ? b.rows : [];
  const now = new Date().toISOString();
  const values = [];
  for (const r of rows) {
    const p1 = String((r && r.player1_name) || "").trim();
    const p2 = String((r && r.player2_name) || "").trim();
    if (!p1 && !p2) continue;
    values.push([
      now, category, p1, String((r && r.player1_ig) || "").trim(),
      p2, String((r && r.player2_ig) || "").trim(),
      String((r && r.contact_wa) || "").trim(), tournament,
      String((r && r.team_name) || "").trim(),
    ]);
  }
  if (!values.length) return respond(400, { error: "Tidak ada baris peserta yang valid" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_form}!A:I`, valueInputOption: "USER_ENTERED",
    requestBody: { values },
  });
  return respond(200, { ok: true, added: values.length });
}

// ---- Smart (no-AI) name matching for import de-dup ----
// Stronger normalization than normName: strip accents & punctuation too, so
// "Budi  Santoso!" and "budi santoso" compare equal.
function fuzzyNorm(s) {
  return String(s || "").toLowerCase().normalize("NFKD").replace(/[̀-ͯ]/g, "")
    .replace(/[^a-z0-9\s]/g, " ").replace(/\s+/g, " ").trim();
}
function levDist(a, b) {
  a = a || ""; b = b || "";
  if (a === b) return 0;
  const m = a.length, n = b.length;
  if (!m) return n; if (!n) return m;
  let prev = Array.from({ length: n + 1 }, (_, i) => i);
  for (let i = 1; i <= m; i++) {
    let cur = [i];
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
    }
    prev = cur;
  }
  return prev[n];
}
// Score how likely two names are the same person (0 = no, higher = stronger).
// Deterministic heuristics only — no AI. Threshold applied by the caller.
function nameSimilarity(aRaw, bRaw) {
  const a = fuzzyNorm(aRaw), b = fuzzyNorm(bRaw);
  if (!a || !b) return 0;
  if (a === b) return 100;
  const ta = a.split(" ").filter(Boolean), tb = b.split(" ").filter(Boolean);
  // Same words, any order (e.g. "santoso budi" ↔ "budi santoso").
  if (ta.length === tb.length && [...ta].sort().join(" ") === [...tb].sort().join(" ")) return 95;
  // Token prefix / initials: every token of the shorter name matches a distinct
  // token of the longer (equal, or one a prefix of the other, min 1 char).
  // Requires the shorter side to have ≥2 tokens so a lone first name can't match
  // every "X something".
  const [shortT, longT] = ta.length <= tb.length ? [ta, tb] : [tb, ta];
  if (shortT.length >= 2) {
    const used = new Array(longT.length).fill(false);
    let ok = true;
    for (const s of shortT) {
      let hit = -1;
      for (let j = 0; j < longT.length; j++) {
        if (used[j]) continue;
        const l = longT[j];
        if (s === l || (s.length >= 1 && (l.startsWith(s) || s.startsWith(l)))) { hit = j; break; }
      }
      if (hit === -1) { ok = false; break; }
      used[hit] = true;
    }
    if (ok) return 85;
  }
  // Whole-string typo tolerance (short edit distance on compact forms).
  const ca = a.replace(/\s+/g, ""), cb = b.replace(/\s+/g, "");
  if (Math.min(ca.length, cb.length) >= 4) {
    const d = levDist(ca, cb);
    if (d <= 2) return 80 - d * 2;
    // One name is fully contained in the other and lengths are close.
    if ((ca.includes(cb) || cb.includes(ca)) && Math.abs(ca.length - cb.length) <= 4) return 72;
  }
  return 0;
}

// Import pairs from Form_Responses for this tournament's category.
// Existing Trekkr players keep their last ELO; unknown names are auto-created at the category level ELO.
// opts.preview: don't write — return a name-resolution report (exact / suggest / new).
// opts.overrides: { normName(importName): { action:"link", to:"<canonical>" } | { action:"new" } }
//   applied on commit so admins can merge a fuzzy match into an existing player.
async function tImport(id, opts) {
  opts = opts || {};
  const preview = !!opts.preview;
  const overrides = opts.overrides || {};
  const sheets = getSheets();
  await ensureTabs(sheets);
  const t = await tGetTournamentRow(sheets, id);
  if (!t) return respond(404, { error: "Tournament not found" });
  const category = t.tournament.category;
  const tourLevel = t.tournament.level;
  const startElo = levelToElo(t.tournament.level);

  const [pRes, eRes, fRes, enRes, evRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_form}!A2:I` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:B` }),
  ]);
  const pRows = pRes.data.values || [];
  const eRows = eRes.data.values || [];
  const fRows = fRes.data.values || [];
  const enRows = enRes.data.values || [];
  // Resolve the human event name so admins can tag Form_Responses rows with
  // the tournament/event name (not just the internal ID).
  const evRow = (evRes.data.values || []).find((x) => x[0] === t.tournament.eventId);
  const eventName = evRow ? evRow[1] || "" : "";

  const playerByName = new Map();
  for (const r of pRows) playerByName.set(normName(r[0]), { name: r[0], displayName: r[3] || r[0] });
  const eloByName = new Map();
  for (const r of eRows) { const v = parseInt(r[2]); if (!isNaN(v)) eloByName.set(normName(r[1]), v); }

  const existingPairs = new Set();
  for (const r of enRows) { if (r[0] === id) existingPairs.add([normName(r[2]), normName(r[4])].sort().join("|")); }

  const now = new Date().toISOString();
  const newPlayerRows = [], newEloRows = [], newEntrantRows = [];
  const createdThisRun = new Set();
  let matched = 0, created = 0, skipped = 0;

  const eloOf = (nm) => (eloByName.has(nm) ? eloByName.get(nm) : startElo);
  // Best fuzzy candidate for a name that has no exact match. Returns the existing
  // player most likely to be the same person, or null. Only real (pre-existing)
  // players are considered, never rows created earlier in this same run.
  function fuzzyBest(rawName) {
    const nm = normName(rawName);
    let best = null, bestScore = 0;
    for (const [pnm, info] of playerByName) {
      if (pnm === nm || createdThisRun.has(pnm)) continue;
      const sc = nameSimilarity(rawName, info.name);
      if (sc > bestScore) { bestScore = sc; best = info; }
    }
    if (best && bestScore >= 72) return { name: best.name, elo: eloOf(normName(best.name)), score: bestScore };
    return null;
  }

  function resolvePlayer(rawName, ig) {
    const nm = normName(rawName);
    if (!nm) return null;
    // Admin override from the preview step (merge into an existing player, or
    // force-create a new one for a fuzzy suggestion they rejected).
    const ov = overrides[nm];
    if (ov && ov.action === "link" && ov.to) {
      const tnm = normName(ov.to);
      if (playerByName.has(tnm)) {
        matched++;
        return { name: playerByName.get(tnm).name, elo: eloOf(tnm), isNew: false };
      }
    }
    if ((!ov || ov.action !== "new") && playerByName.has(nm)) {
      matched++;
      return { name: playerByName.get(nm).name, elo: eloOf(nm), isNew: false };
    }
    const cleanName = titleCaseName(rawName); // standardise new player names on write
    created++;
    createdThisRun.add(nm);
    newPlayerRows.push([cleanName, ig || "", ig ? "TRUE" : "FALSE", cleanName, catGenderOf(category), "", "", "", now]);
    newEloRows.push(["INITIAL", cleanName, startElo, 0, 0, 0, now]);
    eloByName.set(nm, startElo);
    playerByName.set(nm, { name: cleanName, displayName: cleanName });
    return { name: cleanName, elo: startElo, isNew: true };
  }

  // Per-tournament isolation via the optional "Tournament" tag (col H).
  // A row belongs to this tournament when its tag matches the tournament's
  // name or ID. Rules (all backward-compatible — an untagged sheet behaves
  // exactly as before, so a running tournament is never disturbed):
  //   • If ANY row is tagged for THIS tournament → strict mode: import only
  //     those tagged rows. New tournament B just tags its own rows and stays
  //     fully isolated from A's rows.
  //   • Otherwise (legacy) → import by category, but skip rows explicitly
  //     tagged for a DIFFERENT tournament, so B's tagged rows never leak into
  //     an untagged import of A.
  const tName = normName(eventName);
  const tId = String(id).toLowerCase();
  const evId = String(t.tournament.eventId || "").toLowerCase();
  const belongsToThis = (f) => { const tg = normName(f[7] || ""); return !!tg && (tg === tName || tg === tId || tg === evId); };
  const taggedForOther = (f) => { const tg = normName(f[7] || ""); return !!tg && !belongsToThis(f); };
  const strictMode = fRows.some(belongsToThis);
  const included = (f) => {
    const pc = parseFormCategory(f[1]);
    if (pc.cat !== category) return false;
    if (pc.level && !levelMatches(pc.level, tourLevel)) return false;
    if (strictMode ? !belongsToThis(f) : taggedForOther(f)) return false;
    return true;
  };
  const selectedRows = fRows.filter(included);

  // PREVIEW: classify each unique participant name without writing anything, so
  // the engine can show the admin which imported names match an existing player
  // exactly, which look like the same person (needs a merge decision), and which
  // are brand new.
  if (preview) {
    const seen = new Map(); // normName -> classification
    for (const f of selectedRows) {
      for (const raw of [f[2], f[4]]) {
        const nm = normName(raw);
        if (!nm || seen.has(nm)) continue;
        if (playerByName.has(nm)) {
          seen.set(nm, { importName: String(raw).trim(), status: "exact", player: { name: playerByName.get(nm).name, elo: eloOf(nm) } });
        } else {
          const cand = fuzzyBest(raw);
          if (cand) seen.set(nm, { importName: String(raw).trim(), status: "suggest", candidate: { name: cand.name, elo: cand.elo } });
          else seen.set(nm, { importName: String(raw).trim(), status: "new" });
        }
      }
    }
    const all = [...seen.values()];
    return respond(200, {
      preview: true,
      pairs: selectedRows.length,
      suggestions: all.filter((x) => x.status === "suggest"),
      exactCount: all.filter((x) => x.status === "exact").length,
      newNames: all.filter((x) => x.status === "new").map((x) => x.importName),
    });
  }

  for (const f of selectedRows) {
    const p1 = resolvePlayer(f[2], f[3]);
    const p2 = resolvePlayer(f[4], f[5]);
    if (!p1 || !p2) continue;
    const key = [normName(p1.name), normName(p2.name)].sort().join("|");
    if (existingPairs.has(key)) { skipped++; continue; }
    existingPairs.add(key);
    const seed = Math.round((p1.elo + p2.elo) / 2);
    newEntrantRows.push([
      id, genId("EN"), p1.name, f[3] || "", p2.name, f[5] || "", seed,
      p1.isNew ? "TRUE" : "FALSE", p2.isNew ? "TRUE" : "FALSE", now,
      String(f[8] || "").trim(),   // K — nama tim (dari Form_Responses)
    ]);
  }

  if (newPlayerRows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED", requestBody: { values: newPlayerRows } });
  if (newEloRows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: newEloRows } });
  if (newEntrantRows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A:K`, valueInputOption: "USER_ENTERED", requestBody: { values: newEntrantRows } });

  return respond(200, {
    success: true, imported: newEntrantRows.length, newPlayers: newPlayerRows.length,
    matchedNames: matched, skippedDuplicates: skipped, startElo,
  });
}

async function tListEntrants(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const entrants = (r.data.values || []).filter((x) => x[0] === id).map((x) => ({
    tournamentId: x[0], entrantId: x[1], player1Name: x[2], player1Ig: x[3],
    player2Name: x[4], player2Ig: x[5], seedElo: parseInt(x[6]) || 0,
    isNewP1: x[7] === "TRUE", isNewP2: x[8] === "TRUE", createdAt: x[9],
    teamName: x[10] || "",
  }));
  return respond(200, { entrants });
}

async function tUpdateEntrant(body) {
  const { entrantId, updates } = body;
  if (!entrantId || !updates) return respond(400, { error: "entrantId and updates required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const rows = r.data.values || [];
  const idx = rows.findIndex((x) => x[1] === entrantId);
  if (idx === -1) return respond(404, { error: "Entrant not found" });
  const row = rows[idx];
  while (row.length < 11) row.push("");
  const map = { player1Name: 2, player1Ig: 3, player2Name: 4, player2Ig: 5, seedElo: 6, teamName: 10 };
  for (const [k, v] of Object.entries(updates)) { if (k in map) row[map[k]] = v; }
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A${idx + 2}:K${idx + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [row] },
  });
  return respond(200, { success: true });
}

// ==============================================================
// TOURNAMENT HANDLERS (Phase 2: group draw & read/sync)
// ==============================================================
async function rewriteGroups(sheets, id, newRows) {
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:H` });
  const rows = r.data.values || [];
  const keep = rows.filter((x) => x[0] !== id);
  const all = keep.concat(newRows);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:H` });
  if (all.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2`, valueInputOption: "USER_ENTERED",
      requestBody: { values: all },
    });
  }
}

// Random draw of entrants into balanced groups; overwrites this tournament's group rows.
async function tDrawGroups(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const t = await tGetTournamentRow(sheets, id);
  if (!t) return respond(404, { error: "Tournament not found" });
  const enr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const entrants = (enr.data.values || []).filter((x) => x[0] === id);
  if (!entrants.length) return respond(400, { error: "Belum ada peserta untuk diundi" });

  const sizes = computeGroupSizes(entrants.length, t.tournament.groupSizeTarget);
  const shuffled = shuffle(entrants);
  const newRows = [], summary = [];
  let cursor = 0;
  for (let gi = 0; gi < sizes.length; gi++) {
    const label = groupLabel(gi);
    const members = shuffled.slice(cursor, cursor + sizes[gi]);
    cursor += sizes[gi];
    for (const e of members) {
      // Persist the custom team name (entrants col K) into the group row (col H)
      // so the Sheet's Tournament_Groups tab carries it too.
      newRows.push([id, t.tournament.category, label, e[1], e[2], e[4], parseInt(e[6]) || 0, e[10] || ""]);
    }
    const matches = (sizes[gi] * (sizes[gi] - 1)) / 2;
    summary.push({
      label, size: sizes[gi], matches,
      members: members.map((e) => ({ entrantId: e[1], player1Name: e[2], player2Name: e[4], seedElo: parseInt(e[6]) || 0, teamName: e[10] || "" })),
    });
  }
  await rewriteGroups(sheets, id, newRows);
  return respond(200, { success: true, groupCount: sizes.length, sizes, groups: summary });
}

// Read current groups for a tournament (also used as "sync from sheet" after manual edits).
// Resolve the CURRENT names/seed/team of every entrant for a set of tournament ids,
// keyed by entrantId. Group and match rows only store an entrantId reference (plus a
// name snapshot taken at draw time); player names live in Tournament_Entrants. Reading
// through this map means an edit in the Players step (tUpdateEntrant) shows up in the
// group view, schedule, standings and the public board without a re-draw.
function buildEntrantNameMap(enrRows, tids) {
  const set = new Set(Array.isArray(tids) ? tids : [tids]);
  const m = new Map();
  for (const x of (enrRows || [])) {
    if (!x || !set.has(x[0]) || !x[1]) continue;
    m.set(x[1], { p1: String(x[2] || "").trim(), p2: String(x[4] || "").trim(), seedElo: parseInt(x[6]) || 0, teamName: String(x[10] || "").trim() });
  }
  return m;
}
async function loadEntrantNameMap(sheets, tids) {
  const er = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  return buildEntrantNameMap(er.data.values, tids);
}

async function tGetGroups(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const br = await sheets.spreadsheets.values.batchGet({ spreadsheetId: SHEET_ID, ranges: [`${TABS.t_groups}!A2:H`, `${TABS.t_entrants}!A2:K`] });
  const vr = br.data.valueRanges || [];
  const grpRows = (vr[0] && vr[0].values) || [], enrRows = (vr[1] && vr[1].values) || [];
  const rows = grpRows.filter((x) => x[0] === id);
  // Names/seed/team resolved from the LIVE entrant record (by entrantId); the group
  // row's own snapshot columns are only a fallback for entrants no longer present.
  // Raw entrant text is shown as-is (no Display_Name alias) per the tournament policy.
  const nm = buildEntrantNameMap(enrRows, id);
  const map = new Map();
  for (const x of rows) {
    const label = x[2] || "?";
    if (!map.has(label)) map.set(label, []);
    const e = nm.get(x[3]);
    const p1 = e ? e.p1 : (x[4] || ""), p2 = e ? e.p2 : (x[5] || "");
    map.get(label).push({ entrantId: x[3], player1Name: p1, player2Name: p2, seedElo: e ? e.seedElo : (parseInt(x[6]) || 0), display: `${p1} + ${p2}`, teamName: e ? e.teamName : (x[7] || "").trim() });
  }
  const groups = [...map.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([label, members]) => ({
    label, size: members.length, matches: (members.length * (members.length - 1)) / 2, members,
  }));
  return respond(200, { groups });
}

// Persist a MANUAL group arrangement (the in-app replacement for the old
// "edit in Google Sheet then sync" flow). Body: { groups: [{ entrantIds: [...] }] }.
// The client only decides WHICH group each entrant sits in; every entrant's data
// (names / seed ELO / team name) is re-read from Tournament_Entrants, so the
// client can never corrupt it. Groups are relabelled A, B, C… in the order
// received and empty groups are dropped, keeping labels contiguous like the draw.
async function tSaveGroups(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const t = await tGetTournamentRow(sheets, id);
  if (!t) return respond(404, { error: "Tournament not found" });
  const groupsIn = body && Array.isArray(body.groups) ? body.groups : null;
  if (!groupsIn) return respond(400, { error: "groups[] required" });

  const enr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const byId = new Map();
  for (const e of enr.data.values || []) if (e[0] === id && e[1]) byId.set(String(e[1]), e);
  if (!byId.size) return respond(400, { error: "Belum ada peserta di kategori ini." });

  // Validate every assigned entrant is real, appears once, and that all entrants
  // end up placed — guards against a bad payload silently dropping pairs.
  const seen = new Set();
  const ordered = [];
  for (const g of groupsIn) {
    const ids = g && Array.isArray(g.entrantIds) ? g.entrantIds.map(String) : [];
    const members = [];
    for (const eid of ids) {
      if (!byId.has(eid)) return respond(400, { error: `Peserta tidak dikenal: ${eid}` });
      if (seen.has(eid)) return respond(400, { error: `Peserta terpakai dua kali: ${eid}` });
      seen.add(eid);
      members.push(eid);
    }
    if (members.length) ordered.push(members);
  }
  if (seen.size !== byId.size) return respond(400, { error: `Semua peserta harus masuk grup (baru ${seen.size} dari ${byId.size}).` });
  if (!ordered.length) return respond(400, { error: "Minimal satu grup harus berisi peserta." });

  const newRows = [], summary = [];
  ordered.forEach((members, gi) => {
    const label = groupLabel(gi);
    for (const eid of members) {
      const e = byId.get(eid);
      newRows.push([id, t.tournament.category, label, e[1], e[2], e[4], parseInt(e[6]) || 0, e[10] || ""]);
    }
    summary.push({
      label, size: members.length, matches: (members.length * (members.length - 1)) / 2,
      members: members.map((eid) => { const e = byId.get(eid); return { entrantId: e[1], player1Name: e[2], player2Name: e[4], seedElo: parseInt(e[6]) || 0, teamName: e[10] || "" }; }),
    });
  });
  await rewriteGroups(sheets, id, newRows);
  return respond(200, { success: true, groupCount: ordered.length, groups: summary });
}

// ==============================================================
// TOURNAMENT HANDLERS (Phase 3a: group-stage scheduler)
// ==============================================================
// Round-robin via circle method, returned as equal-sized rounds (each entrant plays <=1 per round).
function roundRobinRounds(ids) {
  let arr = ids.slice();
  const n = arr.length;
  if (n < 2) return [];
  if (n % 2 === 1) arr.push(null);
  const m = arr.length, R = m - 1, half = m / 2;
  let list = arr.slice();
  const rounds = [];
  for (let r = 0; r < R; r++) {
    const round = [];
    for (let i = 0; i < half; i++) {
      const a = list[i], b = list[m - 1 - i];
      if (a !== null && b !== null) round.push([a, b]);
    }
    rounds.push(round);
    const fixed = list[0], rest = list.slice(1);
    rest.unshift(rest.pop());
    list = [fixed, ...rest];
  }
  return rounds;
}
// Concatenate rounds starting at a given round offset (preserves <=2 consecutive guarantee).
function flattenRounds(rounds, offset) {
  const R = rounds.length, out = [];
  for (let i = 0; i < R; i++) for (const mt of rounds[(i + offset) % R]) out.push(mt);
  return out;
}
// Candidate court-orderings: round-offset x within-round rotation. Each keeps <=2 consecutive
// (rounds stay intact; any intra-round order keeps each entrant <=1 per round).
function buildOrderings(rounds) {
  const R = rounds.length;
  if (!R) return [[]];
  const maxLen = Math.max(1, ...rounds.map((r) => r.length));
  const out = [], seen = new Set();
  for (let off = 0; off < R; off++) {
    for (let rot = 0; rot < maxLen; rot++) {
      const order = [];
      for (let i = 0; i < R; i++) {
        const ri = (i + off) % R, round = rounds[ri], L = round.length;
        for (let k = 0; k < L; k++) { const [a, b] = round[(k + rot) % L]; order.push({ a, b, round: ri + 1 }); }
      }
      const sig = order.map((m) => m.a + "-" + m.b).join("|");
      if (!seen.has(sig)) { seen.add(sig); out.push(order); }
    }
  }
  return out;
}
// Greedy LPT: assign each group to the court that frees earliest (creates waves when groups > courts).
// ---- Player play-pattern rule: each pair should play in blocks of 2-3 consecutive
//      matches, never more than 3, and avoid single-then-rest unless forced. ----
function runLengths(order, ids) {
  const slotsOf = {}; ids.forEach((id) => (slotsOf[id] = []));
  order.forEach((m, idx) => { if (slotsOf[m.a]) slotsOf[m.a].push(idx); if (slotsOf[m.b]) slotsOf[m.b].push(idx); });
  const runs = {};
  for (const id of ids) {
    const s = slotsOf[id], rr = []; let cur = 0;
    for (let i = 0; i < s.length; i++) { if (i > 0 && s[i] === s[i - 1] + 1) cur++; else { if (cur > 0) rr.push(cur); cur = 1; } }
    if (cur > 0) rr.push(cur);
    runs[id] = rr;
  }
  return runs;
}
function patternPenalty(order, ids) {
  const runs = runLengths(order, ids); let pen = 0;
  for (const id of ids) for (const len of runs[id]) { if (len === 1) pen += 10; else if (len > 3) pen += (len - 3) * 8; }
  return pen;
}
function otherEnd(e, t) { return e.a === t ? e.b : e.a; }
// Greedy sequencer: keep carrying a team through consecutive matches until its run
// reaches 2-3, then switch to fresh teams. Produces 2-3 blocks, minimal singles.
function greedyCluster(edges, ids, startIdx, target) {
  target = target || 3;
  const M = edges.length; const used = new Array(M).fill(false);
  const deg = {}; ids.forEach((id) => (deg[id] = 0)); edges.forEach((e) => { deg[e.a]++; deg[e.b]++; });
  const order = []; const trail = {}; ids.forEach((id) => (trail[id] = 0));
  const incident = (t) => { const res = []; for (let i = 0; i < M; i++) if (!used[i] && (edges[i].a === t || edges[i].b === t)) res.push(i); return res; };
  const place = (i) => {
    used[i] = true; const e = edges[i]; const prev = order.length >= 1 ? order[order.length - 1] : null;
    order.push(e); deg[e.a]--; deg[e.b]--;
    const inPrev = (t) => prev && (prev.a === t || prev.b === t);
    const ta = inPrev(e.a) ? trail[e.a] + 1 : 1, tb = inPrev(e.b) ? trail[e.b] + 1 : 1;
    for (const id of ids) trail[id] = 0; trail[e.a] = ta; trail[e.b] = tb;
  };
  place(startIdx);
  while (order.length < M) {
    const prev = order[order.length - 1], p = prev.a, q = prev.b, tp = trail[p], tq = trail[q];
    const canCarry = (t, tr) => tr < target && incident(t).length > 0;
    const cp = canCarry(p, tp), cq = canCarry(q, tq);
    let carry = null;
    if (tp >= target && tq >= target) carry = null;
    else if (cp && cq) {
      if (tp === 1 && tq !== 1) carry = p;
      else if (tq === 1 && tp !== 1) carry = q;
      else if (tp === 1 && tq === 1) carry = (deg[p] >= deg[q] ? p : q);
      else carry = (tp <= tq ? p : q);
    } else if (cp) carry = p; else if (cq) carry = q; else carry = null;
    let pick = -1;
    if (carry != null) {
      const inc = incident(carry);
      inc.sort((i, j) => { const xi = otherEnd(edges[i], carry), xj = otherEnd(edges[j], carry); const ti = trail[xi] || 0, tj = trail[xj] || 0; if (ti !== tj) return ti - tj; return (deg[xj] || 0) - (deg[xi] || 0); });
      pick = inc[0];
    } else {
      let cands = []; for (let i = 0; i < M; i++) if (!used[i]) { const e = edges[i]; if (e.a !== p && e.b !== p && e.a !== q && e.b !== q) cands.push(i); }
      if (!cands.length) for (let i = 0; i < M; i++) if (!used[i]) cands.push(i);
      cands.sort((i, j) => (deg[edges[j].a] + deg[edges[j].b]) - (deg[edges[i].a] + deg[edges[i].b]));
      pick = cands[0];
    }
    if (pick < 0) for (let i = 0; i < M; i++) if (!used[i]) { pick = i; break; }
    place(pick);
  }
  return order;
}
function buildClusteredOrderings(rounds, ids, target) {
  const edges = []; rounds.forEach((r, ri) => r.forEach(([a, b]) => edges.push({ a, b, round: ri + 1 })));
  if (edges.length <= 1) return [edges.slice()];
  const out = [], seen = new Set();
  for (let s = 0; s < edges.length; s++) {
    const o = greedyCluster(edges, ids, s, target);
    if (o && o.length === edges.length) { const sig = o.map((m) => m.a + "-" + m.b).join("|"); if (!seen.has(sig)) { seen.add(sig); out.push(o); } }
  }
  if (!out.length) out.push(edges.slice());
  return out;
}
function patternTotal(groups) { let s = 0; for (const g of groups) s += patternPenalty(g.orderings[g.oi] || [], g.entrantIds); return s; }
// ---- Even-spread ordering (player-comfort objective) ----
// Replaces the old "block 2-3" objective. Within a single group on its own court, order the
// matches to: (1) never have a pair play >3 in a row [hard], (2) minimize "play-1-then-break"
// singles down to the unavoidable floor, then (3) minimize each pair's longest idle gap, then
// (4) shrink time-at-venue. Cuts the worst wait from ~105 min to ~75 min for a 6-team group.
function spreadStats(order, ids) {
  const slotsOf = {}; ids.forEach((id) => (slotsOf[id] = []));
  order.forEach((m, idx) => { if (slotsOf[m.a]) slotsOf[m.a].push(idx); if (slotsOf[m.b]) slotsOf[m.b].push(idx); });
  let maxGap = 0, singles = 0, over3 = 0, worstStay = 0;
  for (const id of ids) {
    const s = slotsOf[id]; let cur = 1; const runs = [];
    for (let i = 1; i < s.length; i++) { if (s[i] === s[i - 1] + 1) cur++; else { runs.push(cur); cur = 1; } }
    if (s.length) runs.push(cur);
    for (const L of runs) { if (L === 1) singles++; if (L > 3) over3 += (L - 3); }
    for (let i = 1; i < s.length; i++) { const g = s[i] - s[i - 1] - 1; if (g > maxGap) maxGap = g; }
    if (s.length) { const st = s[s.length - 1] - s[0] + 1; if (st > worstStay) worstStay = st; }
  }
  return { maxGap, singles, over3, worstStay };
}
function spreadCost(order, ids) {
  const f = spreadStats(order, ids);
  // Player-wait objective: never >3 in a row [hard, fatigue], then minimise the
  // LONGEST idle gap between a team's matches (the "waiting too long" complaint),
  // then keep total time-at-venue tight. Playing single matches with short rests
  // is fine, so singles are only a final tie-breaker.
  return f.over3 * 1e9 + f.maxGap * 1e6 + f.worstStay * 1e3 + f.singles * 1;
}
function spreadTotal(groups) { let s = 0; for (const g of groups) s += spreadCost(g.orderings[g.oi] || [], g.entrantIds); return s; }
// ---- Block-play objective: each team plays in consecutive blocks of `target`
//      (2 for groups of <=5, 3 for groups of >=6), never more than target, rest >=1 between blocks. ----
function blockTargetFor(n) { return n <= 5 ? 2 : 3; }
function blockCost(order, ids, target) {
  const slotsOf = {}; ids.forEach((id) => (slotsOf[id] = []));
  order.forEach((m, idx) => { if (slotsOf[m.a]) slotsOf[m.a].push(idx); if (slotsOf[m.b]) slotsOf[m.b].push(idx); });
  let cost = 0;
  for (const id of ids) {
    const s = slotsOf[id]; if (!s.length) continue;
    const runs = []; let cur = 1, worstGap = 0;
    for (let i = 1; i < s.length; i++) { const gap = s[i] - s[i - 1] - 1; if (gap > worstGap) worstGap = gap; if (gap === 0) cur++; else { runs.push(cur); cur = 1; } }
    runs.push(cur);
    for (const L of runs) { if (L > target) cost += (L - target) * 1e6; else if (L < target) cost += (target - L) * 200; }
    cost += worstGap * 40; // keep the rest between blocks short (>=1 match)
  }
  return cost;
}
function blockTotal(groups) { let s = 0; for (const g of groups) s += blockCost(g.orderings[g.oi] || [], g.entrantIds, g.target || blockTargetFor(g.entrantIds.length)); return s; }
// Local search (simulated annealing, swap + insertion moves) over the match order.
function evenSpreadOrderings(rounds, ids) {
  const edges = []; rounds.forEach((r, ri) => r.forEach(([a, b]) => edges.push({ a, b, round: ri + 1 })));
  const M = edges.length; if (M <= 1) return [edges.slice()];
  const idxOf = (e) => { for (let i = 0; i < M; i++) { const x = edges[i]; if ((x.a === e.a && x.b === e.b) || (x.a === e.b && x.b === e.a)) return i; } return 0; };
  const evalPerm = (perm) => spreadCost(perm.map((i) => edges[i]), ids);
  const iters = Math.min(38000, M * M * 220);
  const anneal = (start) => {
    let cur = start.slice(), cc = evalPerm(cur), best = cur.slice(), bc = cc, T = 5;
    for (let it = 0; it < iters; it++) {
      T *= 0.99993; const c = cur.slice();
      if (Math.random() < 0.5) { const i = Math.floor(Math.random() * M); let j = Math.floor(Math.random() * M); if (i === j) continue; const t = c[i]; c[i] = c[j]; c[j] = t; }
      else { const i = Math.floor(Math.random() * M); const x = c.splice(i, 1)[0]; const j = Math.floor(Math.random() * M); c.splice(j, 0, x); }
      const k = evalPerm(c);
      if (k < cc || Math.random() < Math.exp((cc - k) / (T * 900))) { cur = c; cc = k; if (k < bc) { bc = k; best = c.slice(); } }
    }
    return best;
  };
  const starts = [];
  buildClusteredOrderings(rounds, ids).slice(0, 3).forEach((o) => starts.push(o.map(idxOf)));
  for (let r = 0; r < 6; r++) { const p = [...Array(M).keys()]; for (let i = M - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1));[p[i], p[j]] = [p[j], p[i]]; } starts.push(p); }
  const seen = new Set(), cands = [];
  for (const s of starts) { const best = anneal(s); const order = best.map((i) => edges[i]); const sig = order.map((m) => m.a + "-" + m.b).join("|"); if (!seen.has(sig)) { seen.add(sig); cands.push(order); } }
  cands.sort((a, b) => spreadCost(a, ids) - spreadCost(b, ids));
  return cands.length ? cands : [edges.slice()];
}
// Choose orderings to (1) avoid cross-court player clashes, then (2) keep good play patterns.
function optimizeOrderings(groups, namesMap) {
  const cost = () => totalClashes(groups, namesMap).clashes * 1e12 + spreadTotal(groups);
  let best = cost();
  for (let pass = 0; pass < 5; pass++) {
    let improved = false;
    for (const g of groups) {
      const N = (g.orderings || []).length; if (N < 2) continue;
      let bestOi = g.oi, bestC = best;
      for (let o = 0; o < N; o++) { g.oi = o; const c = cost(); if (c < bestC) { bestC = c; bestOi = o; } }
      g.oi = bestOi; if (bestC < best) { best = bestC; improved = true; }
    }
    if (!improved) break;
  }
  return best;
}
// Parse a list of court numbers ("3,4,5,6" or [3,4,5,6]). Falls back to 1..n when empty.
function parseCourtNumbers(input, n) {
  let arr = Array.isArray(input)
    ? input.map((x) => parseInt(x))
    : String(input == null ? "" : input).split(/[^0-9]+/).map((x) => parseInt(x));
  arr = arr.filter((x) => !isNaN(x) && x > 0);
  arr = arr.filter((v, i) => arr.indexOf(v) === i); // dedupe, keep order
  if (!arr.length) arr = Array.from({ length: Math.max(1, n || 1) }, (_, i) => i + 1);
  return arr;
}
function assignGroupsToCourts(groups, numCourts) {
  const C = Math.max(1, numCourts);
  const courts = Array.from({ length: C }, () => 0);
  // Assign in group order (key = tid|label) so courts fill wave by wave:
  // first C groups -> wave 1 (A,B,...), next C -> wave 2 (C,D,...), etc.
  const sorted = groups.slice().sort((a, b) => String(a.key).localeCompare(String(b.key), undefined, { numeric: true }));
  const assign = {};
  sorted.forEach((g, i) => {
    const ci = i % C;
    assign[g.key] = { court: ci + 1, startSlot: courts[ci] };
    courts[ci] += g.length;
  });
  return assign;
}
// Normalize a clock value that may come back from Sheets in odd formats
// ("8:00", "08:00:00", "8.00", "8:00 AM") into a clean 24h "HH:MM".
function normClock(v) {
  let s = String(v == null ? "" : v).trim();
  if (!s) return "";
  const ap = /(am|pm)/i.exec(s);
  s = s.replace(/\s*(am|pm)/i, "").trim();
  const p = s.split(/[:.]/);
  let h = parseInt(p[0], 10), m = parseInt(p[1], 10);
  if (isNaN(h)) return "";
  if (isNaN(m)) m = 0;
  if (ap) { const pm = /pm/i.test(ap[0]); if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
  h = ((h % 24) + 24) % 24; m = ((m % 60) + 60) % 60;
  return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
}
// Normalise a date cell to canonical "YYYY-MM-DD". Accepts ISO, YYYY/M/D,
// day-first D/M/YYYY (Indonesian locale), and Google Sheets serial numbers.
// Returns "" for blank and null for an unparseable value.
function normDate(v) {
  let s = String(v == null ? "" : v).trim();
  if (!s) return "";
  // Google Sheets serial (days since 1899-12-30) if a cell was auto-formatted as a date.
  if (/^\d+(\.\d+)?$/.test(s)) {
    const n = Number(s);
    if (n > 59 && n < 100000) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
      return d.toISOString().slice(0, 10);
    }
    return null;
  }
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/); // YYYY-MM-DD / YYYY/M/D
  if (m) { const mo = +m[2], d = +m[3]; if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return `${m[1]}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`; return null; }
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/); // D/M/YYYY (day-first)
  if (m) { const d = +m[1], mo = +m[2]; if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return `${m[3]}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}`; return null; }
  return null;
}
function addMinutesToTime(hhmm, minutes) {
  const parts = String(hhmm || "09:00").split(":");
  let total = (parseInt(parts[0]) || 0) * 60 + (parseInt(parts[1]) || 0) + minutes;
  total = ((total % 1440) + 1440) % 1440;
  return `${String(Math.floor(total / 60)).padStart(2, "0")}:${String(total % 60).padStart(2, "0")}`;
}
// Count player clashes (same player in 2+ matches at the same absolute slot, across courts).
function totalClashes(groups, namesMap) {
  const slot = new Map();
  for (const g of groups) {
    const order = g.orderings[g.oi || 0] || [];
    for (let j = 0; j < order.length; j++) {
      const players = [...(namesMap[order[j].a] || []), ...(namesMap[order[j].b] || [])].filter(Boolean);
      const s = g.startSlot + j;
      if (!slot.has(s)) slot.set(s, []);
      slot.get(s).push(players);
    }
  }
  let clashes = 0;
  const detail = [];
  for (const [s, arr] of slot) {
    const count = {};
    for (const players of arr) for (const p of players) count[normName(p)] = (count[normName(p)] || 0) + 1;
    const clashed = Object.keys(count).filter((p) => count[p] > 1);
    if (clashed.length) { clashes += clashed.length; detail.push({ slot: s, players: clashed }); }
  }
  return { clashes, detail };
}
// Coordinate descent over each group's round-offset to minimise clashes (best-effort).
function reduceClashes(groups, namesMap) {
  let best = totalClashes(groups, namesMap).clashes;
  for (let pass = 0; pass < 4 && best > 0; pass++) {
    let improved = false;
    for (const g of groups) {
      const N = (g.orderings || []).length;
      if (N < 2) continue;
      let bestOi = g.oi || 0, bestC = best;
      for (let o = 0; o < N; o++) {
        g.oi = o;
        const c = totalClashes(groups, namesMap).clashes;
        if (c < bestC) { bestC = c; bestOi = o; }
      }
      g.oi = bestOi;
      if (bestC < best) { best = bestC; improved = true; }
    }
    if (!improved) break;
  }
  return best;
}
// Normalise a match row to the full 17-column width (A..Q) so bulk rewrites keep
// every column — including Scheduled_Date (Q) — aligned to its own match's data.
function padMatchRow(r) {
  const c = Array.isArray(r) ? r.slice() : [];
  while (c.length < 17) c.push("");
  return c;
}
function mapMatchRow(x) {
  return {
    tournamentId: x[0], matchId: x[1], stage: x[2], groupLabel: x[3], bracket: x[4], round: x[5],
    court: parseInt(x[6]) || 0, slot: parseInt(x[7]) || 0, time: x[8], entrantA: x[9], entrantB: x[10],
    scoreA: x[11], scoreB: x[12], winner: x[13], status: x[14], updatedAt: x[15], date: x[16] || "",
  };
}
// Duplicate Match_ID safety: served matchIds are tagged with their sheet row
// ("rawId::<rowNumber>") so writes resolve to the exact row even if two rows share rawId.
const MID_SEP = "::";
function encMatchId(rawId, rowNum) { return rowNum ? `${rawId}${MID_SEP}${rowNum}` : rawId; }
function decMatchId(s) {
  s = String(s == null ? "" : s);
  const i = s.indexOf(MID_SEP);
  if (i === -1) return { rawId: s, row: 0 };
  return { rawId: s.slice(0, i), row: parseInt(s.slice(i + MID_SEP.length)) || 0 };
}
// Resolve a (possibly row-tagged) matchId to the exact row index. Falls back to
// first-match-by-rawId for legacy/untagged ids. tid (optional) further disambiguates.
function resolveMatchIdx(rows, matchId, tid) {
  const { rawId, row } = decMatchId(matchId);
  if (row >= 2) {
    const idx = row - 2;
    if (idx >= 0 && idx < rows.length && rows[idx] && rows[idx][1] === rawId && (!tid || rows[idx][0] === tid)) return idx;
  }
  return rows.findIndex((x) => x && x[1] === rawId && (!tid || x[0] === tid));
}
async function rewriteEventGroupMatches(sheets, tids, newRows) {
  // Read/clear/write the FULL A2:Q range (incl. Scheduled_Date, col Q). Reading only
  // A2:P here left column Q orphaned: rows got reordered/regenerated but the dates
  // stayed pinned to their old physical positions, so dates bound to the wrong match.
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const rows = r.data.values || [];
  // Keep valid rows only: drop this event's GROUP rows (being rewritten) AND any
  // orphaned/garbage rows with no Tournament_ID or Match_ID (leftover shells).
  const keep = rows.filter((x) => x[0] && x[1] && !(tids.includes(x[0]) && x[2] === "GROUP"));
  const all = keep.concat(newRows).map(padMatchRow);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  if (all.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2`, valueInputOption: "RAW",
      requestBody: { values: all },
    });
  }
}
// ---- Grid-parallel scheduler (engine "grid-parallel-v1") ----------------------
// Places EVERY group match on a global court x slot grid so all courts are used
// (a group's matches run in parallel across courts, one round's matches never
// share a player). Constraints kept hard: a player/team never appears twice in
// one slot (incl. across categories), never more than `numCourts` matches/slot,
// and a match never starts before its category's batch offset. `mode` shapes each
// team's pattern:
//   • "intense" — blocks of up to 3 consecutive matches, then a rest, repeat.
//   • "normal"  — spread out; prioritise the most-overdue team so nobody idles
//                 long (keeps the worst wait well under an hour).
function schedTokens(m, namesMap) {
  const set = new Set();
  set.add("E:" + m.a); set.add("E:" + m.b);
  for (const nm of (namesMap[m.a] || [])) if (nm) set.add("P:" + normName(nm));
  for (const nm of (namesMap[m.b] || [])) if (nm) set.add("P:" + normName(nm));
  return set;
}
function placeMatchesGrid(matches, numCourts, mode, opts) {
  opts = opts || {};
  const C = Math.max(1, numCourts);
  const ALL = Array.from({ length: C }, (_, i) => i + 1);
  // Each match may carry: m.courts (allowed court positions, default all), m.locked
  // (pin the group to m.home court, no hopping), m.home (that home court position).
  const courtsOf = (m) => (m.courts && m.courts.length) ? m.courts : ALL;
  const TARGET = 3; // absolute ceiling on consecutive matches for a team (fatigue cap)
  // Default play order ("normal") caps a team at 2 matches in a row; the opt-in
  // "intense" (blocks of 3) and "efficient" (tight packing) modes still allow up to 3.
  // Per-match so a mixed-mode event honours each category's own cap.
  const capFor = (m) => ((m.mode || mode) === "normal" ? 2 : TARGET);
  const N = matches.length;
  const placed = new Array(N).fill(null);
  const last = new Map(), runLen = new Map(), lastCourt = new Map();
  const remainInGroup = new Map();
  matches.forEach((m) => remainInGroup.set(m.gi, (remainInGroup.get(m.gi) || 0) + 1));
  const contigRun = (tok, slot) => (last.get(tok) === slot - 1) ? (runLen.get(tok) || 0) : 0;
  const gapOf = (tok, slot) => last.has(tok) ? (slot - last.get(tok) - 1) : slot;
  let done = 0, slot = 0;
  const HARDCAP = N * 4 + 20;
  while (done < N && slot < HARDCAP) {
    const cand = [];
    for (let i = 0; i < N; i++) { if (placed[i]) continue; const m = matches[i]; if ((m.offset || 0) > slot) continue; cand.push(i); }
    const scoreOf = (i) => {
      const m = matches[i], ta = "E:" + m.a, tb = "E:" + m.b;
      const ra = contigRun(ta, slot), rb = contigRun(tb, slot);
      const ga = gapOf(ta, slot), gb = gapOf(tb, slot);
      const rem = remainInGroup.get(m.gi) || 0;
      const mmode = m.mode || mode; // per-category override, falling back to the grid default
      if (mmode === "intense") {
        let s = 0;
        s += (ra === 1 ? 90 : ra === 2 ? 140 : 0) + (rb === 1 ? 90 : rb === 2 ? 140 : 0);
        const startedA = last.has(ta), startedB = last.has(tb);
        s += (startedA ? ga * ga * 6 : ga * 3) + (startedB ? gb * gb * 6 : gb * 3);
        s += rem * 0.5;
        return s;
      }
      if (mmode === "efficient") {
        // Pack every court each slot → shortest total duration. Drive selection by the
        // group with the MOST matches left, so the long pole shrinks evenly; the slot
        // loop below fills up to C courts, so two disjoint matches of one group run in
        // parallel on a spare court and the "extra court" lead rotates to the next group
        // as each group's remaining count drops. The hard 3-in-a-row cap (TARGET) still
        // applies in the slot loop, so no team is overworked.
        let s = 0;
        s += rem * 100;                                   // balance groups → minimise makespan
        s += (ga + gb) * 2;                               // tiny rest nudge when a court is otherwise free
        s -= (ra >= 2 ? 40 : 0) + (rb >= 2 ? 40 : 0);     // don't force the 3-cap unless needed
        return s;
      }
      let s = 0; // normal: spread, most-overdue first
      s += ga * ga * 10 + gb * gb * 10;
      s -= (ra > 0 ? ra * 25 : 0) + (rb > 0 ? rb * 25 : 0);
      s += rem * 0.5;
      return s;
    };
    cand.sort((i, j) => scoreOf(j) - scoreOf(i));
    const usedTokens = new Set(), slotCourtUsed = new Set(), chosen = [];
    for (const i of cand) {
      if (chosen.length >= C) break;
      const m = matches[i];
      let ok = true; for (const tk of m.tokens) if (usedTokens.has(tk)) { ok = false; break; }
      if (!ok) continue;
      const cap = capFor(m); // normal: 2 in a row max; intense/efficient: 3
      if (contigRun("E:" + m.a, slot) >= cap || contigRun("E:" + m.b, slot) >= cap) continue; // force a rest
      // Pick a court: locked -> its home court; else keep a continuing team's court, then any free allowed court.
      let court = 0;
      if (m.locked && m.home) { if (!slotCourtUsed.has(m.home)) court = m.home; }
      else {
        const allowed = courtsOf(m);
        for (const t of ["E:" + m.a, "E:" + m.b]) { if (last.get(t) === slot - 1) { const c = lastCourt.get(t); if (c && allowed.includes(c) && !slotCourtUsed.has(c)) { court = c; break; } } }
        if (!court) { for (const c of allowed) if (!slotCourtUsed.has(c)) { court = c; break; } }
      }
      if (!court) continue; // no allowed court free this slot
      chosen.push({ i, court }); slotCourtUsed.add(court); for (const tk of m.tokens) usedTokens.add(tk);
    }
    for (const { i, court } of chosen) {
      const m = matches[i];
      placed[i] = { slot, court }; done++;
      for (const t of ["E:" + m.a, "E:" + m.b]) { const r = contigRun(t, slot); runLen.set(t, r + 1); last.set(t, slot); lastCourt.set(t, court); }
      remainInGroup.set(m.gi, (remainInGroup.get(m.gi) || 1) - 1);
    }
    slot++;
  }
  // Safety: never leave a match unplaced (shouldn't happen with HARDCAP headroom).
  for (let i = 0; i < N; i++) if (!placed[i]) { placed[i] = { slot, court: courtsOf(matches[i])[0] || 1 }; slot++; }
  return placed;
}

// Home-court + shared-overflow placement for the "Efficient" play mode. Each group stays
// on its own home court (m.home); any spare courts (m.overflow) are shared and rotate
// between groups for a second, non-conflicting match per slot — so the spare court is
// filled and the category finishes sooner, while every home court keeps one group's
// identity (court 1 = group A, court 2 = group B, …; court 5 = whoever holds it). Hard
// rules kept: one match per court per slot, one match per player/team per slot (incl.
// across categories via tokens), the 3-in-a-row fatigue cap, and category start offsets.
function placeMatchesGridEfficient(matches, numCourts, opts) {
  opts = opts || {};
  const C = Math.max(1, numCourts);
  const N = matches.length;
  const placed = new Array(N).fill(null);
  const TARGET = 3; // never more than 3 consecutive matches for a team
  const byGroup = new Map();
  matches.forEach((m, i) => { if (!byGroup.has(m.gi)) byGroup.set(m.gi, []); byGroup.get(m.gi).push(i); });
  const remain = new Map(); for (const [g, arr] of byGroup) remain.set(g, arr.length);
  const last = new Map(), runLen = new Map();
  const contig = (tok, slot) => (last.get(tok) === slot - 1) ? (runLen.get(tok) || 0) : 0;
  const groupIds = Array.from(byGroup.keys());
  const G = groupIds.length || 1;
  const gIndex = new Map(); groupIds.forEach((g, i) => gIndex.set(g, i));
  // earliest-round unplaced match of group g that fits this slot (offset, tokens, fatigue)
  const pick = (g, usedTokens, slot) => {
    for (const i of byGroup.get(g)) {
      if (placed[i]) continue;
      const m = matches[i];
      if ((m.offset || 0) > slot) continue;
      let ok = true; for (const tk of m.tokens) if (usedTokens.has(tk)) { ok = false; break; }
      if (!ok) continue;
      if (contig("E:" + m.a, slot) >= TARGET || contig("E:" + m.b, slot) >= TARGET) continue;
      return i;
    }
    return -1;
  };
  let done = 0, slot = 0;
  const HARDCAP = N * 4 + 50;
  while (done < N && slot < HARDCAP) {
    const usedTokens = new Set(), usedCourts = new Set();
    const put = (i, court) => {
      const m = matches[i];
      placed[i] = { slot, court }; usedCourts.add(court);
      for (const tk of m.tokens) usedTokens.add(tk);
      for (const t of ["E:" + m.a, "E:" + m.b]) { const r = contig(t, slot); runLen.set(t, r + 1); last.set(t, slot); }
      remain.set(m.gi, (remain.get(m.gi) || 1) - 1); done++;
    };
    // PASS 1 — each group plays one match on its own home court.
    for (const g of groupIds) {
      const arr = byGroup.get(g); if (!arr.length) continue;
      const home = matches[arr[0]].home || (gIndex.get(g) % C) + 1;
      if (usedCourts.has(home)) continue;
      const i = pick(g, usedTokens, slot);
      if (i >= 0) put(i, home);
    }
    // PASS 2 — shared overflow courts: rotate groups (by slot), prefer the most-overdue.
    const overflowCourts = [];
    for (const g of groupIds) { const arr = byGroup.get(g); if (arr.length) { const ov = matches[arr[0]].overflow || []; for (const c of ov) if (!overflowCourts.includes(c)) overflowCourts.push(c); } }
    overflowCourts.sort((a, b) => a - b);
    for (const oc of overflowCourts) {
      if (usedCourts.has(oc)) continue;
      const order = groupIds.slice().sort((x, y) => {
        const rr = (remain.get(y) || 0) - (remain.get(x) || 0); if (rr) return rr;
        const rx = (((gIndex.get(x) - slot) % G) + G) % G, ry = (((gIndex.get(y) - slot) % G) + G) % G;
        return rx - ry;
      });
      for (const g of order) {
        const ov = matches[byGroup.get(g)[0]].overflow || [];
        if (!ov.includes(oc)) continue;
        const i = pick(g, usedTokens, slot);
        if (i >= 0) { put(i, oc); break; }
      }
    }
    slot++;
  }
  // Safety: never leave a match unplaced.
  for (let i = 0; i < N; i++) if (!placed[i]) { const m = matches[i]; placed[i] = { slot, court: m.home || 1 }; slot++; }
  return placed;
}

// Generate the full group-stage schedule for an event (all categories share the court pool).
async function tScheduleEvent(eventId, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:V` });
  const evRows = evRes.data.values || [];
  const evIdx = evRows.findIndex((x) => x[0] === eventId);
  if (evIdx === -1) return respond(404, { error: "Event not found" });
  const evRow = evRows[evIdx];
  // Allow caller (step 6) to override the event's schedule params; persist the new values so the whole app stays consistent.
  const b = body || {};
  // lockGroups: force the "locked" home-court layout (1 group = 1 court, filled in
  // group order) so groups run in clean waves — A–D in batch 1, E–H in batch 2 —
  // instead of being split across courts to shave the finish time.
  const forceLock = b.lockGroups === true || b.lockGroups === "true";
  // Per-category override of the batch-by-group-order layout: { tid: true|false }.
  // A category present here uses its own value; categories absent fall back to the
  // event-wide `lockGroups` default. Lets one category run in clean waves (A–D then
  // E–H) while another in the same event splits its groups across courts in parallel.
  const catLockIn = (b.categoryLock && typeof b.categoryLock === "object") ? b.categoryLock : null;
  const lockFor = (tid) => (catLockIn && Object.prototype.hasOwnProperty.call(catLockIn, tid)) ? (catLockIn[tid] === true || catLockIn[tid] === "true") : forceLock;
  const startTime = normClock((b.startTime && String(b.startTime).trim()) || evRow[4]) || "09:00";
  const numCourtsRaw = parseInt(b.numCourts) || parseInt(evRow[5]) || 1;
  const courtNums = parseCourtNumbers(b.courtNumbers, numCourtsRaw);
  const numCourts = courtNums.length;
  const matchMinutes = parseInt(b.matchMinutes) || parseInt(evRow[6]) || 15;
  const hm2min = (t) => { const p = String(t || "").trim().split(":"); if (p.length < 2) return null; const h = parseInt(p[0]), m = parseInt(p[1]); return (isNaN(h) || isNaN(m)) ? null : h * 60 + m; };
  const min2hm = (x) => { x = ((Math.round(x) % 1440) + 1440) % 1440; return String(Math.floor(x / 60)).padStart(2, "0") + ":" + String(x % 60).padStart(2, "0"); };
  const startMin = hm2min(startTime) || 0;
  // Up to 4 optional break windows (cols O:V). Accept the new `breaks` array, the
  // legacy single breakStart/breakEnd, or fall back to the stored windows.
  const breakProvided = Array.isArray(b.breaks) || (b.breakStart != null) || (b.breakEnd != null);
  let breaks;
  if (Array.isArray(b.breaks)) breaks = b.breaks.slice(0, 4).map((x) => ({ start: normClock(x && x.start) || "", end: normClock(x && x.end) || "" }));
  else if (b.breakStart != null || b.breakEnd != null) breaks = [{ start: normClock(b.breakStart) || "", end: normClock(b.breakEnd) || "" }];
  else breaks = [0, 1, 2, 3].map((i) => ({ start: normClock(evRow[14 + i * 2]) || "", end: normClock(evRow[15 + i * 2]) || "" }));
  while (breaks.length < 4) breaks.push({ start: "", end: "" });
  // Valid windows -> cumulative shift. A break's start is entered in final wall-clock
  // time; convert to the pre-break ("natural") timeline by subtracting earlier breaks.
  const valid = breaks.map((x) => ({ s: hm2min(x.start), e: hm2min(x.end) })).filter((x) => x.s != null && x.e != null && x.e > x.s).sort((a, b2) => a.s - b2.s);
  const natBreaks = []; let acc = 0;
  for (const bk of valid) { natBreaks.push({ nat: bk.s - acc, dur: bk.e - bk.s }); acc += bk.e - bk.s; }
  // Slot -> wall-clock time, pushing matches past every break they fall on/after.
  const slotTime = (absSlot) => { const tN = startMin + absSlot * matchMinutes; let add = 0; for (const nb of natBreaks) if (tN >= nb.nat) add += nb.dur; return min2hm(tN + add); };
  const overridden = (b.startTime != null && String(b.startTime).trim() !== "") || b.numCourts != null || b.matchMinutes != null || (b.courtNumbers != null && String(b.courtNumbers).trim() !== "");
  if (overridden || breakProvided) {
    while (evRow.length < 22) evRow.push("");
    evRow[4] = startTime; evRow[5] = numCourts; evRow[6] = matchMinutes;
    for (let i = 0; i < 4; i++) { evRow[14 + i * 2] = breaks[i].start; evRow[15 + i * 2] = breaks[i].end; }
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A${evIdx + 2}:V${evIdx + 2}`,
      valueInputOption: "USER_ENTERED", requestBody: { values: [evRow] },
    });
  }
  const breaksOut = breaks.filter((x) => x.start || x.end);

  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:K` });
  const allTr = trRes.data.values || [];
  const tournaments = allTr.filter((x) => x[1] === eventId);
  if (!tournaments.length) return respond(400, { error: "Belum ada kategori di event ini" });
  const tids = tournaments.map((x) => x[0]);

  const grRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` });
  const grRows = (grRes.data.values || []).filter((x) => tids.includes(x[0]));
  if (!grRows.length) return respond(400, { error: "Belum ada grup. Undi grup tiap kategori dulu." });

  const namesMap = {};
  const gmap = new Map();
  for (const x of grRows) {
    const key = `${x[0]}|${x[2]}`;
    if (!gmap.has(key)) gmap.set(key, { key, tid: x[0], label: x[2], category: x[1], entrantIds: [], offset: 0 });
    gmap.get(key).entrantIds.push(x[3]);
    namesMap[x[3]] = [x[4] || "", x[5] || ""];
  }
  const groups = [...gmap.values()];
  for (const g of groups) g.rounds = roundRobinRounds(g.entrantIds); // matches are placed on the global grid below

  // ----- Per-category (batch) start times. Stored in Tournaments!K; may be
  // overridden by body.categoryStarts { tid: "HH:MM" }. Categories that share a
  // start time share the court grid (= old single-batch behavior). A later start
  // packs that category into its own window on the same courts. -----
  const catStartsIn = (b.categoryStarts && typeof b.categoryStarts === "object") ? b.categoryStarts : null;
  // catMode (multi-category events): "parallel" = all categories start together and
  // share the courts; "sequential" = play categories one after another (each starts
  // after the previous finishes — estimated, but an explicit override still wins).
  // Absent => legacy behavior (stored / override per-category start).
  const catMode = String(b.catMode || "").toLowerCase();
  const catStart = {};
  for (const t of tids) {
    const stored = normClock((tournaments.find((x) => x[0] === t) || [])[10]) || "";
    const ov = catStartsIn ? (normClock(catStartsIn[t]) || "") : "";
    catStart[t] = ov || stored || startTime;
  }
  if (catMode === "parallel" && tids.length > 1) {
    for (const t of tids) catStart[t] = startTime; // all together, share courts
  } else if (catMode === "sequential" && tids.length > 1) {
    // Chain categories: category k starts where category k-1 ends. Duration estimated
    // from its match count spread over the courts (>= the longest group's rounds).
    let cursorMin = startMin;
    for (const t of tids) {
      const ov = catStartsIn ? (normClock(catStartsIn[t]) || "") : "";
      const stMin = ov ? (hm2min(ov) != null ? hm2min(ov) : cursorMin) : cursorMin;
      catStart[t] = min2hm(stMin);
      const cg = groups.filter((g) => g.tid === t);
      const matchCount = cg.reduce((s, g) => s + (g.rounds || []).reduce((a, r) => a + r.length, 0), 0);
      const maxRounds = cg.reduce((m, g) => Math.max(m, (g.rounds || []).length), 0);
      const spanSlots = Math.max(maxRounds, Math.ceil(matchCount / Math.max(1, numCourts)));
      cursorMin = stMin + spanSlots * matchMinutes;
    }
  }
  // Persist resolved per-category starts to Tournaments!K (blank when == event start,
  // so shared/parallel categories stay blank). Only when a mode or override is given.
  if (catMode === "parallel" || catMode === "sequential" || catStartsIn) {
    for (const t of tids) {
      const rc = normClock(catStart[t]) || "";
      const ns = (catMode === "parallel" || rc === (normClock(startTime) || "")) ? "" : rc;
      const idx = allTr.findIndex((x) => x[0] === t);
      if (idx === -1) continue;
      if (ns !== (normClock(allTr[idx][10] || "") || "")) {
        await sheets.spreadsheets.values.update({
          spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!K${idx + 2}`,
          valueInputOption: "USER_ENTERED", requestBody: { values: [[ns]] },
        });
      }
    }
  }

  // Per-group batch offset (in slots from the event start). Categories with a
  // later start time only get scheduled from their offset onward.
  for (const g of groups) {
    const st = catStart[g.tid] || startTime;
    const bMin = hm2min(st); const bStartMin = (bMin == null ? startMin : bMin);
    g.offset = Math.max(0, Math.round((bStartMin - startMin) / matchMinutes));
    g.batchStartMin = bStartMin;
    g.isBase = (bStartMin === startMin);
  }

  // Play-pattern mode: "intense" (blocks of 3), "efficient" (pack every court for the
  // shortest total duration), or "normal" (spread, default).
  const modeRaw = String(b.mode || "").toLowerCase();
  const mode = modeRaw === "intense" ? "intense" : modeRaw === "efficient" ? "efficient" : "normal";
  // Per-category override of the play-pattern: { tid: "intense"|"normal" }. A category
  // present here uses its own value; absent categories fall back to the event-wide
  // `mode`. Lets one category (e.g. Men) run intense while another (Women) stays normal.
  const catModeIn = (b.categoryMode && typeof b.categoryMode === "object") ? b.categoryMode : null;
  const modeFor = (tid) => {
    const v = catModeIn && Object.prototype.hasOwnProperty.call(catModeIn, tid) ? String(catModeIn[tid] || "").toLowerCase() : "";
    return v === "intense" ? "intense" : v === "efficient" ? "efficient" : v === "normal" ? "normal" : mode;
  };
  const gapCap = Math.max(2, Math.round(60 / matchMinutes)); // ~1 hour, in slots

  // ----- Optional per-category court assignment. body.categoryCourts { tid: "1,2,3,4" }
  // confines a category to a fixed set of courts so categories don't intermix
  // (e.g. Women on 1-4, Fixed Mixed on 5-7). Blank => that category may use all
  // courts. Court numbers are matched against the event's court list. -----
  const allPositions = Array.from({ length: numCourts }, (_, i) => i + 1);
  const catCourtsIn = (b.categoryCourts && typeof b.categoryCourts === "object") ? b.categoryCourts : null;
  const specToPositions = (spec) => {
    const nums = String(spec == null ? "" : spec).split(/[^0-9]+/).map((x) => parseInt(x)).filter((x) => !isNaN(x) && x > 0);
    const pos = [];
    for (const n of nums) { const idx = courtNums.indexOf(n); if (idx >= 0 && !pos.includes(idx + 1)) pos.push(idx + 1); }
    return pos;
  };
  for (const g of groups) {
    const pos = catCourtsIn ? specToPositions(catCourtsIn[g.tid]) : [];
    g.allowed = pos.length ? pos : allPositions;
  }

  // Flatten every group's round-robin matches (each match carries its allowed courts).
  groups.forEach((g, gi) => { g._gi = gi; });
  const allMatches = [];
  groups.forEach((g) => {
    g.rounds.forEach((r, ri) => {
      for (const [a, bId] of r) {
        const m = { gi: g._gi, a, b: bId, round: ri + 1, offset: g.offset, courts: g.allowed, mode: modeFor(g.tid) };
        m.tokens = schedTokens(m, namesMap);
        allMatches.push(m);
      }
    });
  });

  // Split groups into court-pools (groups sharing the same allowed-court set).
  // Categories on disjoint courts run in parallel; within a pool we pick the
  // better layout: "locked" (1 group = 1 home court, no hopping) vs "parallel"
  // (split groups across the pool's courts). Splitting only helps when it finishes
  // sooner, so shorter makespan wins; on a tie prefer locked (no needless hopping).
  const spanOf = (pl) => pl.reduce((mx, p) => Math.max(mx, p.slot), 0);
  const pools = new Map();
  for (const g of groups) {
    const sig = g.allowed.slice().sort((a, c) => a - c).join(",");
    if (!pools.has(sig)) pools.set(sig, { allowed: g.allowed.slice().sort((a, c) => a - c), groups: [] });
    pools.get(sig).groups.push(g);
  }
  let anyLocked = false, anyParallel = false;
  for (const pool of pools.values()) {
    const poolC = pool.allowed.length;
    // Decide the layout PER CATEGORY inside the pool, so two categories sharing the
    // same courts can each pick batch-by-group-order (clean A–D then E–H waves) or
    // parallel (groups split across courts), independently of one another.
    const byTid = new Map();
    pool.groups.forEach((g) => { if (!byTid.has(g.tid)) byTid.set(g.tid, []); byTid.get(g.tid).push(g); });
    for (const [tid, catGroupsRaw] of byTid) {
      const catGroups = catGroupsRaw.slice().sort((a, c) => String(a.key).localeCompare(String(c.key), undefined, { numeric: true }));
      const sub = allMatches.filter((m) => catGroups.includes(groups[m.gi]));
      const setLock = (v) => sub.forEach((m) => { m.locked = v; });
      // "Efficient" play mode: always run this category parallel across every court
      // (incl. the spare) so a group can take 2 courts at once and the pool finishes
      // fastest. It overrides batch-by-group-order, whose 1-group-per-court waves would
      // leave a spare court idle.
      const catIsEff = sub.length > 0 && sub.every((m) => (m.mode || mode) === "efficient");
      if (catIsEff) {
        // Home-court + shared overflow: each group owns a court (A->1, B->2, …); any
        // courts beyond the group count become shared "overflow" courts that rotate
        // between groups for a second, non-conflicting match per slot. Keeps every home
        // court to one group's identity while filling the spare court to cut duration.
        const G = catGroups.length;
        const overflow = (G < poolC) ? pool.allowed.slice(G) : [];
        catGroups.forEach((g, i) => { g.home = pool.allowed[i % poolC]; });
        for (const m of sub) { m.home = groups[m.gi].home; m.overflow = overflow; m.locked = true; }
        if (overflow.length) anyParallel = true; else anyLocked = true;
      } else if (lockFor(tid)) {
        // TRUE batches: groups A,B,C,D run in wave 1 on the pool's courts, then
        // E,F,G,H in wave 2, etc. Each wave only starts after the previous wave's
        // longest group finishes (hard barrier), offset from THIS CATEGORY's own
        // start slot — so a later category (e.g. Fixed Mixed at 12 PM) still opens
        // with its own A-D, independent of the morning categories on the same courts.
        const mcount = new Map(); sub.forEach((m) => mcount.set(m.gi, (mcount.get(m.gi) || 0) + 1));
        const waveSpan = [];
        catGroups.forEach((g, i) => { const w = Math.floor(i / poolC); waveSpan[w] = Math.max(waveSpan[w] || 0, mcount.get(g._gi) || 0); });
        const waveStart = []; { let acc = 0; for (let w = 0; w < waveSpan.length; w++) { waveStart[w] = acc; acc += waveSpan[w] || 0; } }
        catGroups.forEach((g, i) => { g.home = pool.allowed[i % poolC]; g._waveStart = waveStart[Math.floor(i / poolC)] || 0; });
        for (const m of sub) { const g = groups[m.gi]; m.home = g.home; m.offset = (g.offset || 0) + (g._waveStart || 0); }
        setLock(true); anyLocked = true;
      } else {
        // home court per group, cycling through the pool's courts; pick locked vs
        // parallel for THIS category by whichever finishes sooner (ties -> locked).
        catGroups.forEach((g, i) => { g.home = pool.allowed[i % poolC]; });
        for (const m of sub) m.home = groups[m.gi].home;
        setLock(true); const spanLock = spanOf(placeMatchesGrid(sub, numCourts, mode, { gapCap }));
        setLock(false); const spanFree = spanOf(placeMatchesGrid(sub, numCourts, mode, { gapCap }));
        const useLock = spanLock <= spanFree;
        setLock(useLock);
        if (useLock) anyLocked = true; else anyParallel = true;
      }
    }
  }
  // When every match is "Efficient", use the home-court + shared-overflow placer (fixed
  // home courts, spare courts rotated). Mixed events (some non-efficient categories) keep
  // the general grid placer, which is unchanged.
  const allEfficient = allMatches.length > 0 && allMatches.every((m) => (m.mode || mode) === "efficient");
  const placed = allEfficient
    ? placeMatchesGridEfficient(allMatches, numCourts, { gapCap })
    : placeMatchesGrid(allMatches, numCourts, mode, { gapCap });
  const courtLayout = allEfficient ? "overflow" : (anyLocked && anyParallel) ? "mixed" : anyParallel ? "parallel" : "locked";

  const now = new Date().toISOString();
  const newRows = [];
  let count = 0;
  // Base groups follow the event timeline incl. breaks (slotTime). Later batches
  // count from their own start (breaks apply to the base/morning window).
  for (let i = 0; i < allMatches.length; i++) {
    const m = allMatches[i], g = groups[m.gi], pos = placed[i];
    const absSlot = pos.slot;
    const court = courtNums[pos.court - 1];
    const time = g.isBase ? slotTime(absSlot) : min2hm(g.batchStartMin + (absSlot - g.offset) * matchMinutes);
    newRows.push([g.tid, genId("MT"), "GROUP", g.label, "", m.round, court, absSlot, time, m.a, m.b, "", "", "", "SCHEDULED", now]);
    count++;
  }

  // Player clashes at the same slot (should be empty — the grid keeps every
  // player/team to one match per slot, including across categories).
  const slotMap = new Map();
  for (let i = 0; i < allMatches.length; i++) {
    const m = allMatches[i], s = placed[i].slot;
    if (!slotMap.has(s)) slotMap.set(s, {});
    const cnt = slotMap.get(s);
    for (const nm of [...(namesMap[m.a] || []), ...(namesMap[m.b] || [])].filter(Boolean)) cnt[normName(nm)] = (cnt[normName(nm)] || 0) + 1;
  }
  const clashes = [];
  for (const [s, cnt] of slotMap) { const who = Object.keys(cnt).filter((p) => cnt[p] > 1); if (who.length) clashes.push({ slot: s, time: slotTime(s), players: who }); }
  clashes.sort((a, b2) => a.slot - b2.slot);
  // Court double-booking (never expected on the single grid, but verify).
  const cellUse = new Map();
  for (const r of newRows) { const k = r[6] + "|" + r[7]; cellUse.set(k, (cellUse.get(k) || 0) + 1); }
  const courtCollisions = [];
  for (const [k, c] of cellUse) if (c > 1) { const [ct, sl] = k.split("|"); courtCollisions.push({ court: +ct, slot: +sl, time: slotTime(+sl) }); }
  const slotsUsed = new Set(newRows.map((r) => r[7])).size;

  await rewriteEventGroupMatches(sheets, tids, newRows);
  return respond(200, {
    success: true, engine: "grid-parallel-v1", mode, courtLayout, lockGroups: forceLock, scheduledMatches: count, groups: groups.length, numCourts, courts: courtNums, startTime, matchMinutes,
    slotsUsed, breaks: breaksOut, breakStart: breaksOut[0] ? breaksOut[0].start : "", breakEnd: breaksOut[0] ? breaksOut[0].end : "", clashes, clashCount: clashes.length,
    categoryStarts: catStart, courtCollisions, courtCollisionCount: courtCollisions.length,
  });
}
// All matches for one tournament (admin per-category view).
async function tListMatches(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const matches = (r.data.values || [])
    .map((x, i) => ({ ...mapMatchRow(x), _row: i + 2 }))
    .filter((m) => m.tournamentId === id)
    .sort((a, b) => a.slot - b.slot || a.court - b.court)
    .map((m) => { const o = { ...m, matchId: encMatchId(m.matchId, m._row) }; delete o._row; return o; });
  return respond(200, { matches });
}
// Event-wide schedule with team names resolved (for mobile/TV later).
async function tGetEventSchedule(eventId) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const trs = (trRes.data.values || []).filter((x) => x[1] === eventId);
  const tids = trs.map((x) => x[0]);
  const catByTid = {};
  for (const x of trs) catByTid[x[0]] = x[2];
  const grRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` });
  // Names resolved live from the entrant record (by entrantId); the group snapshot is
  // the fallback for entrants no longer present. Raw entrant text, no alias.
  const nm = await loadEntrantNameMap(sheets, tids);
  const names = {};
  for (const x of (grRes.data.values || [])) if (tids.includes(x[0])) names[x[3]] = `${x[4] || ""} + ${x[5] || ""}`;
  for (const [eid, e] of nm) names[eid] = `${e.p1} + ${e.p2}`;
  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const matches = (mRes.data.values || []).filter((x) => tids.includes(x[0]) && x[2] === "GROUP").map((x) => ({
    ...mapMatchRow(x), category: catByTid[x[0]] || "", teamA: names[x[9]] || x[9], teamB: names[x[10]] || x[10],
  })).sort((a, b) => a.slot - b.slot || a.court - b.court);
  return respond(200, { matches });
}

// Whole-event clash & integrity check (all categories, group + playoff). Read-only:
// it changes nothing, only reports. Covers (per the admin's checklist):
//  1. every team in a group plays the same number of matches (= teams-1),
//  2. every pair in a group meets exactly once (missing / duplicate pairings),
//  3. no team (pair) is booked in two matches at the same time (two courts at once),
//  4. which courts sit idle at each scheduled time,
//  5. court clashes (one court, two matches) and player clashes (one person, two
//     matches at once — including across categories).
async function tEventClashCheck(eventId) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const { tids, catByTid } = await eventCatsAndNames(sheets, eventId);
  if (!tids.length) return respond(400, { error: "Belum ada kategori di event ini." });
  // Group rosters + per-entrant player names (live entrant record preferred, group
  // snapshot as fallback) so clashes read with real names and cross-category people match.
  const grRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` });
  const dmap = await loadDisplayNames(sheets);
  const nmMap = await loadEntrantNameMap(sheets, tids);
  const groupRoster = new Map(); // "tid|group" -> [{eid, team}]
  const teamLabel = {}; const playersOf = {}; // eid -> "p1 + p2" ; eid -> [normName,…]
  for (const x of (grRes.data.values || [])) {
    if (!tids.includes(x[0])) continue;
    const tid = x[0], grp = x[2] || "", eid = x[3];
    const live = nmMap.get(eid);
    const p1 = (live && live.p1) || x[4] || "", p2 = (live && live.p2) || x[5] || "";
    teamLabel[eid] = displayPair(dmap, p1, p2);
    playersOf[eid] = [p1, p2].filter(Boolean).map(normName);
    const key = tid + "|" + grp;
    if (!groupRoster.has(key)) groupRoster.set(key, []);
    groupRoster.get(key).push({ eid, team: teamLabel[eid] });
  }
  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const matches = (mRes.data.values || []).map(mapMatchRow).filter((m) => tids.includes(m.tournamentId));
  const nm = (eid) => teamLabel[eid] || (nmMap.get(eid) ? `${nmMap.get(eid).p1} + ${nmMap.get(eid).p2}` : (eid || ""));
  const catOf = (tid) => catByTid[tid] || tid;
  const pushTo = (map, k, v) => { if (!map.has(k)) map.set(k, []); map.get(k).push(v); };

  // ---- A) group round-robin integrity ----
  const groupIntegrity = [];
  for (const [key, teams] of groupRoster) {
    const [tid, grp] = key.split("|");
    const n = teams.length, expectedPerTeam = n - 1, expectedPairs = (n * (n - 1)) / 2;
    const eids = teams.map((t) => t.eid);
    const eidSet = new Set(eids);
    const gm = matches.filter((m) => m.tournamentId === tid && m.stage === "GROUP" && (m.groupLabel || "") === grp);
    const pairCount = new Map(); const teamCount = {}; eids.forEach((e) => { teamCount[e] = 0; });
    for (const m of gm) {
      const a = m.entrantA, b = m.entrantB; if (!a || !b) continue;
      pairCount.set([a, b].sort().join("~"), (pairCount.get([a, b].sort().join("~")) || 0) + 1);
      if (a in teamCount) teamCount[a]++; if (b in teamCount) teamCount[b]++;
    }
    const issues = [];
    for (let i = 0; i < eids.length; i++) for (let j = i + 1; j < eids.length; j++) {
      const c = pairCount.get([eids[i], eids[j]].sort().join("~")) || 0;
      if (c === 0) issues.push({ type: "missing", a: nm(eids[i]), b: nm(eids[j]) });
      else if (c > 1) issues.push({ type: "duplicate", a: nm(eids[i]), b: nm(eids[j]), count: c });
    }
    for (const [pk, c] of pairCount) { const [a, b] = pk.split("~"); if (!eidSet.has(a) || !eidSet.has(b)) issues.push({ type: "foreign", a: nm(a), b: nm(b), count: c }); }
    for (const t of teams) { const played = teamCount[t.eid] || 0; if (played !== expectedPerTeam) issues.push({ type: "count", team: t.team, played, expected: expectedPerTeam }); }
    groupIntegrity.push({ category: catOf(tid), group: grp, teams: n, expectedPerTeam, expectedPairs, scheduledMatches: gm.length, ok: issues.length === 0, issues });
  }

  // ---- scheduling clashes (group + playoff) ----
  const scheduled = matches.filter((m) => m.court > 0 && String(m.time || "").trim() !== "" && m.status !== "BYE");
  const tkey = (m) => (m.date || "") + " " + (normClock(m.time) || m.time);
  const mlabel = (m) => ({ category: catOf(m.tournamentId), stage: m.stage, label: m.stage === "PLAYOFF" ? `${m.bracket || ""} R${m.round || ""}`.trim() : (m.groupLabel || ""), teamA: nm(m.entrantA), teamB: nm(m.entrantB), court: m.court, time: normClock(m.time) || m.time, date: m.date || "" });

  const byCell = new Map(); // date+time+court -> matches  (court clash)
  const byTime = new Map(); // date+time -> matches         (player clash / idle)
  for (const m of scheduled) { pushTo(byCell, tkey(m) + "|C" + m.court, m); pushTo(byTime, tkey(m), m); }

  const courtClashes = [];
  for (const [k, arr] of byCell) if (arr.length > 1) { const t = k.split("|C")[0], c = +k.split("|C")[1]; courtClashes.push({ time: t, court: c, matches: arr.map(mlabel) }); }

  const courtUniverse = [...new Set(scheduled.map((m) => m.court).filter((x) => x > 0))].sort((a, b) => a - b);
  const playerClashes = [], teamClashes = [], idle = [];
  for (const [t, arr] of byTime) {
    const seen = {}; // normName -> matches
    const teamSeen = {}; // eid -> matches
    for (const m of arr) for (const eid of [m.entrantA, m.entrantB]) {
      if (!eid) continue;
      (teamSeen[eid] = teamSeen[eid] || []).push(m);
      for (const pn of (playersOf[eid] || [])) (seen[pn] = seen[pn] || []).push(m);
    }
    for (const pn in seen) if (seen[pn].length > 1) playerClashes.push({ time: t, player: pn, matches: seen[pn].map(mlabel) });
    for (const eid in teamSeen) if (teamSeen[eid].length > 1) teamClashes.push({ time: t, team: nm(eid), courts: [...new Set(teamSeen[eid].map((x) => x.court))], matches: teamSeen[eid].map(mlabel) });
    const used = new Set(arr.map((m) => m.court));
    const free = courtUniverse.filter((c) => !used.has(c));
    if (free.length) idle.push({ time: t, idleCourts: free, usedCourts: [...used].sort((a, b) => a - b) });
  }
  const byT = (a, b) => String(a.time).localeCompare(String(b.time));
  courtClashes.sort(byT); playerClashes.sort(byT); teamClashes.sort(byT); idle.sort(byT);
  const unscheduled = matches.filter((m) => m.status !== "BYE" && (!(m.court > 0) || String(m.time || "").trim() === "")).length;

  return respond(200, {
    courts: courtUniverse,
    summary: {
      groupIssues: groupIntegrity.reduce((s, g) => s + g.issues.length, 0),
      courtClashes: courtClashes.length,
      playerClashes: playerClashes.length,
      teamDoubleBooked: teamClashes.length,
      idleTimes: idle.length,
      unscheduled,
      clean: groupIntegrity.every((g) => g.ok) && !courtClashes.length && !playerClashes.length && !teamClashes.length,
    },
    groupIntegrity, courtClashes, playerClashes, teamClashes, idle,
  });
}

// ==============================================================
// TOURNAMENT HANDLERS (Phase 3b: standings & score entry)
// ==============================================================
// Sistem poin (dipakai bila rankMode = "points"): menang 3, seri 1, kalah 0.
const WIN_PTS = 3, DRAW_PTS = 1;
function pointsOf(s) { return (s.wins || 0) * WIN_PTS + (s.draws || 0) * DRAW_PTS; }
function normRankMode(m) { return String(m || "").toLowerCase().trim() === "points" ? "points" : "wins"; }
// Mode skor per match: "single" (1 angka/tim, game — default & perilaku lama) atau
// "bo3" (best-of-3 set). Di mode bo3 scoreA/scoreB menyimpan JUMLAH SET yang dimenangkan
// (0/1/2) — jadi winner, status DONE, dan standings (wins → selisih set) tetap pakai
// logika yang sama; rincian game per set disimpan terpisah (Settings: sets_<matchId>).
function normScoreMode(m) { const s = String(m || "").toLowerCase().trim(); return s === "bo3" ? "bo3" : (s === "tennis" ? "tennis" : "single"); }
// Parse a per-category tennis config blob (tennis_<tid> in Settings). Null if unset/invalid.
function parseTennisCfg(v) { try { const o = JSON.parse(v || ""); return o && typeof o === "object" ? o : null; } catch (e) { return null; } }
// Mode pemisah seri (tiebreak), dipilih saat setup turnamen:
//   "pd"  (default, "lama")  → seri: head-to-head (semua ukuran) → PD → PF → PA
//   "pct" ("persentase", dokumen) → seri 2 pair: head-to-head; seri 3+ pair: % game → PD → PF → PA
function normTieMode(m) { return String(m || "").toLowerCase().trim() === "pct" ? "pct" : "pd"; }
// Standings for one group.
// `mode` (primary key):
//   "wins"   (default) → peringkat utama: jumlah MENANG
//   "points" (3-1-0)   → peringkat utama: POIN (menang 3, seri 1, kalah 0)
// `tieMode` (pemisah saat nilai utama sama): lihat normTieMode di atas.
// `wins`, `draws`, `losses`, `gf/ga/gd`, dan `points` selalu dihitung; hanya kunci
// pengurutan yang berubah, jadi mode "wins" + "pd" identik dengan perilaku lama.
function computeGroupStandings(matches, entrantIds, mode, tieMode) {
  const pointsMode = normRankMode(mode) === "points";
  const pctTie = normTieMode(tieMode) === "pct";
  const st = {};
  for (const id of entrantIds) st[id] = { entrantId: id, played: 0, wins: 0, losses: 0, draws: 0, gf: 0, ga: 0 };
  const has = (v) => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
  const done = matches.filter((m) => has(m.scoreA) && has(m.scoreB));
  for (const m of done) {
    const a = m.entrantA, b = m.entrantB, sa = Number(m.scoreA), sb = Number(m.scoreB);
    if (!st[a] || !st[b]) continue;
    st[a].played++; st[b].played++;
    st[a].gf += sa; st[a].ga += sb; st[b].gf += sb; st[b].ga += sa;
    if (sa > sb) { st[a].wins++; st[b].losses++; }
    else if (sb > sa) { st[b].wins++; st[a].losses++; }
    else { st[a].draws++; st[b].draws++; }
  }
  // Head-to-head diukur dengan metrik yang sama dengan mode (menang, atau poin).
  function h2h(id, subset) {
    let v = 0;
    for (const m of done) {
      const a = m.entrantA, b = m.entrantB, sa = Number(m.scoreA), sb = Number(m.scoreB);
      if (a === id && subset.has(b)) { v += sa > sb ? (pointsMode ? WIN_PTS : 1) : (pointsMode && sa === sb ? DRAW_PTS : 0); }
      else if (b === id && subset.has(a)) { v += sb > sa ? (pointsMode ? WIN_PTS : 1) : (pointsMode && sb === sa ? DRAW_PTS : 0); }
    }
    return v;
  }
  const key = (s) => pointsMode ? s.points : s.wins;
  // % game kemenangan = game menang / total game (gf/(gf+ga)) — dipakai saat seri 3+ (dokumen "Ketiga").
  const gpct = (s) => { const t = s.gf + s.ga; return t > 0 ? s.gf / t : 0; };
  const arr = Object.values(st);
  arr.forEach((s) => { s.gd = s.gf - s.ga; s.points = pointsOf(s); });
  arr.sort((x, y) => {
    if (key(y) !== key(x)) return key(y) - key(x);
    const subset = new Set(arr.filter((s) => key(s) === key(x)).map((s) => s.entrantId));
    if (pctTie) {
      // Mode persentase (dokumen): seri 2 → head-to-head ("Kedua"); seri 3+ → % game ("Ketiga").
      if (subset.size === 2) {
        const hx = h2h(x.entrantId, subset), hy = h2h(y.entrantId, subset);
        if (hy !== hx) return hy - hx;
      } else if (subset.size >= 3) {
        const gx = gpct(x), gy = gpct(y);
        if (gy !== gx) return gy - gx;
      }
    } else {
      // Mode lama (selisih poin): head-to-head (semua ukuran seri) → PD → PF → PA.
      const hx = h2h(x.entrantId, subset), hy = h2h(y.entrantId, subset);
      if (hy !== hx) return hy - hx;
    }
    if (y.gd !== x.gd) return y.gd - x.gd;   // PD (game difference)
    if (y.gf !== x.gf) return y.gf - x.gf;   // PF (games for)
    return x.ga - y.ga;                       // PA (games against, lower is better)
  });
  arr.forEach((s, i) => { s.rank = i + 1; });
  // Tie-breaker annotation (additive; does NOT change the order above). Groups
  // entrants that share the same primary key (wins, or points) into clusters and
  // records what separated them so the board can flag it: head-to-head for a pair,
  // or the deciding PD/PF/PA for a 3+ way tie. Fields: tieSize, tieBreak
  // ("h2h"|"pd"|"pf"|"pa"|"same"), h2h ("win"|"lose") for 2-way head-to-head.
  const clusters = [];
  let cur = [];
  for (const s of arr) {
    if (cur.length && key(cur[0]) === key(s)) cur.push(s);
    else { if (cur.length) clusters.push(cur); cur = [s]; }
  }
  if (cur.length) clusters.push(cur);
  const allSame = (vals) => vals.every((x) => x === vals[0]);
  for (const cl of clusters) {
    if (cl.length < 2) continue;
    const ids = new Set(cl.map((s) => s.entrantId));
    cl.forEach((s) => { s.tieSize = cl.length; });
    if (cl.length === 2) {
      // Seri 2 → head-to-head dulu di kedua mode, lalu PD/PF/PA.
      const [a, b] = cl;
      const ha = h2h(a.entrantId, ids), hb = h2h(b.entrantId, ids);
      if (ha !== hb) { a.tieBreak = b.tieBreak = "h2h"; a.h2h = "win"; b.h2h = "lose"; }
      else if (a.gd !== b.gd) { a.tieBreak = b.tieBreak = "pd"; }
      else if (a.gf !== b.gf) { a.tieBreak = b.tieBreak = "pf"; }
      else if (a.ga !== b.ga) { a.tieBreak = b.tieBreak = "pa"; }
      else { a.tieBreak = b.tieBreak = "same"; }
    } else if (pctTie) {
      // Seri 3+ (mode persentase, dokumen "Ketiga"): % game kemenangan dulu, lalu PD/PF/PA.
      let crit = "same";
      if (!allSame(cl.map((s) => gpct(s)))) crit = "gpct";
      else if (!allSame(cl.map((s) => s.gd))) crit = "pd";
      else if (!allSame(cl.map((s) => s.gf))) crit = "pf";
      else if (!allSame(cl.map((s) => s.ga))) crit = "pa";
      cl.forEach((s) => { s.tieBreak = crit; });
    } else {
      // Seri 3+ (mode lama/selisih poin): head-to-head (mini-liga antar tim seri) dulu, lalu PD/PF/PA.
      let crit = "same";
      if (!allSame(cl.map((s) => h2h(s.entrantId, ids)))) crit = "h2h";
      else if (!allSame(cl.map((s) => s.gd))) crit = "pd";
      else if (!allSame(cl.map((s) => s.gf))) crit = "pf";
      else if (!allSame(cl.map((s) => s.ga))) crit = "pa";
      cl.forEach((s) => { s.tieBreak = crit; });
    }
  }
  return arr;
}
// Baca peta setting mentah dari tab Settings (key → value). Dipakai untuk
// konfigurasi per-tournament: rankMode_<tid> dan tieMode_<tid>. Nama fungsi tetap
// `readRankModes` agar pemanggil lama tidak berubah; nilainya mentah, normalisasi
// terjadi di rankModeFor/tieModeFor.
async function readRankModes(sheets) {
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: "Settings!A2:B" });
    const map = {};
    (res.data.values || []).forEach((r) => { if (r[0]) map[r[0]] = r[1]; });
    return map;
  } catch (e) { return {}; }
}
function rankModeFor(map, tid) { return normRankMode((map || {})["rankMode_" + tid]); }
function tieModeFor(map, tid) { return normTieMode((map || {})["tieMode_" + tid]); }
function scoreModeFor(map, tid) { return normScoreMode((map || {})["scoreMode_" + tid]); }
async function tGetStandings(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const brS = await sheets.spreadsheets.values.batchGet({ spreadsheetId: SHEET_ID, ranges: [`${TABS.t_groups}!A2:G`, `${TABS.t_matches}!A2:P`, `${TABS.t_entrants}!A2:K`] });
  const vrS = brS.data.valueRanges || [];
  const grRows = ((vrS[0] && vrS[0].values) || []).filter((x) => x[0] === id);
  if (!grRows.length) return respond(200, { groups: [] });
  // Names resolved live from the entrant record (by entrantId); group snapshot is the fallback.
  const nm = buildEntrantNameMap((vrS[2] && vrS[2].values) || [], id);
  const names = {}, members = new Map();
  for (const x of grRows) {
    const label = x[2];
    if (!members.has(label)) members.set(label, []);
    members.get(label).push(x[3]);
    const e = nm.get(x[3]);
    names[x[3]] = e ? `${e.p1} + ${e.p2}` : `${x[4] || ""} + ${x[5] || ""}`;
  }
  const matches = ((vrS[1] && vrS[1].values) || []).filter((x) => x[0] === id && x[2] === "GROUP").map(mapMatchRow);
  const sMap = await readRankModes(sheets);
  const rankMode = rankModeFor(sMap, id), tieMode = tieModeFor(sMap, id);
  const groups = [];
  for (const [label, ids] of [...members.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    const gm = matches.filter((m) => m.groupLabel === label);
    const standings = computeGroupStandings(gm, ids, rankMode, tieMode).map((s) => ({ ...s, team: names[s.entrantId] || s.entrantId }));
    groups.push({ label, standings });
  }
  return respond(200, { groups, rankMode, tieMode });
}
async function tUpdateMatchScore(body) {
  const { matchId, scoreA, scoreB } = body;
  if (!matchId) return respond(400, { error: "matchId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await withSheetsRetry(() => sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }));
  const rows = r.data.values || [];
  const _tid = body.tournamentId;
  const idx = resolveMatchIdx(rows, matchId, _tid);
  if (idx === -1) return respond(404, { error: "Match not found" });
  const row = rows[idx];
  while (row.length < 16) row.push("");
  const sa = (scoreA === undefined || scoreA === null) ? "" : String(scoreA);
  const sb = (scoreB === undefined || scoreB === null) ? "" : String(scoreB);
  row[11] = sa; row[12] = sb;
  const numeric = sa !== "" && sb !== "" && !isNaN(Number(sa)) && !isNaN(Number(sb));
  let winner = "";
  if (numeric) { winner = Number(sa) > Number(sb) ? row[9] : Number(sb) > Number(sa) ? row[10] : ""; }
  row[13] = winner;
  row[14] = numeric ? "DONE" : "SCHEDULED";
  row[15] = new Date().toISOString();
  await withSheetsRetry(() => sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A${idx + 2}:P${idx + 2}`,
    valueInputOption: "RAW", requestBody: { values: [row] },
  }));
  // Best-of-3: scoreA/scoreB above carry the SET tally (sets won); the per-set game
  // detail (e.g. "6-4,3-6,6-2") is kept separately for display. Cleared on reset.
  if (body.setsDetail !== undefined) { try { await setSetting({ key: "sets_" + matchId, value: String(body.setsDetail || "") }); } catch (e) {} }
  // Auto playoff: when a group match completes and the tournament opted in, the
  // bracket is generated automatically the moment the group stage finishes.
  // Best-effort — never let it fail the score save. (`rows` already reflects this
  // save because `row` is a reference into it.)
  //
  // Two opt-in modes (col L auto-plan):
  //   - generate: create a fresh bracket when none exists yet (maybeAutoGeneratePlayoff).
  //   - reseed:   a bracket already exists with a hand-tuned schedule — only refresh its
  //               entrants from the final standings, keeping every time/court
  //               (maybeAutoReseedPlayoff). Used when the playoff rundown was laid out
  //               by hand and must survive the (re)seed.
  let autoPlayoffGenerated = false;
  if (row[2] === "GROUP" && row[14] === "DONE") {
    try { autoPlayoffGenerated = await maybeAutoGeneratePlayoff(sheets, row[0]); } catch (e) { /* best-effort */ }
    if (!autoPlayoffGenerated) { try { await maybeAutoReseedPlayoff(sheets, row[0]); } catch (e) { /* best-effort */ } }
  }
  return respond(200, { success: true, status: row[14], winner, autoPlayoffGenerated });
}

// ==============================================================
// TENNIS (point-by-point) SCORING — live state + per-category rule
// Fully additive: the live game/point state is stashed as a Settings key
// (pts_<matchId>, JSON) and the per-category rule as tennis_<tid>. The "big
// score" (sets won + per-set games) still flows through the existing
// tournament/match contract, so standings/bracket/ELO are untouched.
// ==============================================================
async function tGetMatchPoints(matchId) {
  matchId = String(matchId || "").trim();
  if (!matchId) return respond(400, { error: "matchId required" });
  const sheets = getSheets();
  const map = await readRankModes(sheets);
  let state = null;
  try { const raw = map["pts_" + matchId]; state = raw ? JSON.parse(raw) : null; } catch (e) { state = null; }
  return respond(200, { matchId, state }, { "Cache-Control": "no-store" });
}
// Store the full client-computed engine state, and (when the client sends a
// derived score) mirror it into the match row via the existing contract. While
// the match is still live we only refresh the per-set detail (sets_<matchId>) and
// leave the row SCHEDULED; on completion we finalise scoreA/scoreB = sets won.
async function tSaveMatchPoints(body) {
  const matchId = String((body && body.matchId) || "").trim();
  if (!matchId) return respond(400, { error: "matchId required" });
  if (!body || body.state === undefined) return respond(400, { error: "state required" });
  try { await setSetting({ key: "pts_" + matchId, value: JSON.stringify(body.state) }); } catch (e) {}
  const sc = body.score;
  if (sc && typeof sc === "object") {
    const isPlayoff = body.playoff === true || String(body.stage || "").toUpperCase() === "PLAYOFF";
    try {
      if (sc.done) {
        const upd = { matchId, tournamentId: body.tournamentId, scoreA: sc.scoreA, scoreB: sc.scoreB, setsDetail: sc.setsDetail };
        if (isPlayoff) await tUpdatePlayoffScore(upd); else await tUpdateMatchScore(upd);
      } else {
        // Live, not finished: keep the row SCHEDULED, just refresh the per-set detail.
        await setSetting({ key: "sets_" + matchId, value: String(sc.setsDetail || "") });
      }
    } catch (e) { /* best-effort; the pts_ blob is already saved */ }
  }
  return respond(200, { success: true, matchId, done: !!(sc && sc.done) });
}
// Opt a category into tennis scoring and store its rule config (sets, gamesPerSet,
// tiebreak, gameRule: adv|golden|star). scoreMode_<tid> flips to "tennis".
async function tSetTennisConfig(tid, body) {
  tid = String(tid || "").trim();
  if (!tid) return respond(400, { error: "tournamentId required" });
  const cfg = (body && body.config && typeof body.config === "object") ? body.config : {};
  try {
    await setSetting({ key: "tennis_" + tid, value: JSON.stringify(cfg) });
    await setSetting({ key: "scoreMode_" + tid, value: "tennis" });
  } catch (e) {}
  return respond(200, { success: true, tournamentId: tid, config: cfg });
}

// ==============================================================
// TOURNAMENT HANDLERS (Phase 4: playoff brackets)
// ==============================================================
function nextPow2(n) { let p = 1; while (p < n) p *= 2; return Math.max(1, p); }
// Standard bracket seed positions: size4 -> [1,4,2,3]; size8 -> [1,8,4,5,2,7,3,6].
function seedOrder(size) {
  if (size < 2) return [1].slice(0, size);
  let pots = [1, 2];
  const rounds = Math.log2(size);
  for (let r = 1; r < rounds; r++) {
    const sum = pots.length * 2 + 1, next = [];
    for (const p of pots) { next.push(p); next.push(sum - p); }
    pots = next;
  }
  return pots;
}
// Build all rounds from an ordered list of round-1 pairings (each [a,b], a/b = entrantId or null=bye).
// round1.length must be a power of 2. Byes pre-resolved & advanced.
function bracketFromRound1(round1, tier) {
  const m1 = round1.length;
  if (m1 < 1) return { matches: [], numRounds: 0, bronze: false, nQual: 0 };
  const numRounds = Math.log2(m1) + 1;
  const rounds = [];
  for (let r = 1; r <= numRounds; r++) {
    const cnt = m1 / Math.pow(2, r - 1), arr = [];
    for (let i = 0; i < cnt; i++) arr.push({ bracket: tier, round: r, idx: i, a: null, b: null, status: "SCHEDULED", winner: "" });
    rounds.push(arr);
  }
  for (let i = 0; i < m1; i++) { rounds[0][i].a = round1[i][0] || null; rounds[0][i].b = round1[i][1] || null; }
  const advance = (w, r, i) => { if (r >= numRounds) return; const m = rounds[r][Math.floor(i / 2)]; if (i % 2 === 0) m.a = w; else m.b = w; };
  for (let i = 0; i < m1; i++) {
    const m = rounds[0][i];
    if (m.a && !m.b) { m.winner = m.a; m.status = "BYE"; advance(m.a, 1, i); }
    else if (!m.a && m.b) { m.winner = m.b; m.status = "BYE"; advance(m.b, 1, i); }
  }
  const nQual = round1.reduce((n, p) => n + (p[0] ? 1 : 0) + (p[1] ? 1 : 0), 0);
  const bronze = nQual >= 4;
  const matches = [];
  for (const arr of rounds) for (const m of arr) matches.push(m);
  if (bronze) matches.push({ bracket: tier, round: "BRONZE", idx: 0, a: null, b: null, status: "SCHEDULED", winner: "" });
  return { matches, numRounds, bronze, size: 2 * m1, nQual };
}
// Performance seeding: place a flat seeded list (best first) into standard bracket slots.
// Avoid same-group pairings in the play-in (round 1). Only reshuffles the non-bye teams,
// so the top seeds keep their byes; two teams from the same group won't meet in round 1.
function avoidSameGroup(round1, groupOf) {
  if (!groupOf) return round1;
  const grp = (id) => (id ? (groupOf[id] || "") : "\u0000");
  const real = []; round1.forEach((m, i) => { if (m[0] && m[1]) real.push(i); });
  for (let pass = 0; pass < 6; pass++) {
    let changed = false;
    for (const i of real) {
      const m = round1[i];
      if (grp(m[0]) !== grp(m[1])) continue; // no clash
      for (const j of real) {
        if (j === i) continue;
        const n = round1[j];
        if (grp(m[0]) !== grp(n[1]) && grp(n[0]) !== grp(m[1])) { const t = m[1]; m[1] = n[1]; n[1] = t; changed = true; break; }
        if (grp(m[0]) !== grp(n[0]) && grp(n[1]) !== grp(m[1])) { const t = m[1]; m[1] = n[0]; n[0] = t; changed = true; break; }
      }
    }
    if (!changed) break;
  }
  return round1;
}
// GUARANTEE (when mathematically possible) that no round-1 (quarterfinal) match
// pits two teams from the same group. Each match keeps its higher seed as the
// "anchor"; we reassign the opponents (lower seeds) to anchors via an exact
// bipartite matching (Kuhn's algorithm) so every match has two different groups.
// A perfect matching always exists unless one group holds more than half the
// qualifiers (e.g. 5+ of 8) — a genuinely impossible case, where we fall back to
// the best-effort heuristic to minimise clashes.
function separateRound1(round1, groupOf) {
  if (!groupOf) return round1;
  const grp = (id) => (id ? (groupOf[id] || "") : "");
  const real = []; round1.forEach((m, i) => { if (m[0] && m[1]) real.push(i); });
  if (real.length < 2) return round1;
  const anchors = real.map((i) => round1[i][0]);
  const opps = real.map((i) => round1[i][1]);
  const n = real.length;
  const allowed = opps.map((o) => anchors.map((a) => grp(o) !== grp(a)));
  const slotOpp = new Array(n).fill(-1); // anchor slot -> opponent index
  const tryK = (o, seen) => {
    for (let a = 0; a < n; a++) {
      if (allowed[o][a] && !seen[a]) {
        seen[a] = true;
        if (slotOpp[a] === -1 || tryK(slotOpp[a], seen)) { slotOpp[a] = o; return true; }
      }
    }
    return false;
  };
  let matched = 0;
  for (let o = 0; o < n; o++) { if (tryK(o, new Array(n).fill(false))) matched++; }
  if (matched === n) { for (let a = 0; a < n; a++) round1[real[a]][1] = opps[slotOpp[a]]; return round1; }
  return avoidSameGroup(round1, groupOf); // not fully separable — do the best we can
}
// UEFA/World-Cup-style tiered placement + group separation. `entries` are in seed
// order (seed 1 = best), each { id, tier (1=group winner, 2=runner-up, 3+=wildcard),
// group }. Teams are first placed into the standard bracket seed slots (so winners are
// the top seeds and meet lower tiers, never each other, in round 1), then SWAPPED ONLY
// WITHIN THE SAME TIER to push same-group teams to meet as late as possible (opposite
// halves/quarters). Within-tier swaps keep the crossing/seeding fairness intact.
function seedLeavesSeparated(entries, size) {
  const order = seedOrder(size);                 // seed number (1..size) per bracket leaf
  const n = entries.length;
  const leaves = order.map((sn) => (sn <= n ? entries[sn - 1] : null));
  const rounds = Math.round(Math.log2(size));
  const meetR = (i, j) => { let r = 0; while ((i >> r) !== (j >> r)) r++; return r; }; // 1=R1 … rounds=final (opposite halves)
  const penalty = () => {
    const byG = {};
    leaves.forEach((e, i) => { if (e && e.group) (byG[e.group] = byG[e.group] || []).push(i); });
    let p = 0;
    for (const idxs of Object.values(byG)) {
      for (let a = 0; a < idxs.length; a++) for (let b = a + 1; b < idxs.length; b++) {
        p += (1 << (rounds - meetR(idxs[a], idxs[b]))); // earlier meeting ⇒ bigger penalty
      }
    }
    return p;
  };
  let cur = penalty(), improved = true, guard = 0;
  while (improved && guard++ < 300) {
    improved = false;
    for (let i = 0; i < size && !improved; i++) {
      const ei = leaves[i]; if (!ei) continue;
      for (let j = i + 1; j < size; j++) {
        const ej = leaves[j]; if (!ej || ej.tier !== ei.tier) continue; // swap within same tier only
        const t = leaves[i]; leaves[i] = leaves[j]; leaves[j] = t;
        const np = penalty();
        if (np < cur) { cur = np; improved = true; break; }
        leaves[i] = t; leaves[j] = ej; // revert
      }
    }
  }
  return leaves.map((e) => (e ? e.id : null));
}
function buildBracket(seeded, tier, groupOf, tierOf) {
  const nQual = seeded.length;
  if (nQual < 2) return { matches: [], numRounds: 0, bronze: false, nQual, soleWinner: nQual === 1 ? seeded[0] : null };
  const size = nextPow2(nQual);
  let round1;
  if (groupOf && tierOf) {
    // Tiered crossing + half/quarter group separation (overall-mode / wildcard brackets).
    const entries = seeded.map((id) => ({ id, tier: (tierOf[id] | 0) || 9, group: groupOf[id] || "" }));
    const leaves = seedLeavesSeparated(entries, size);
    round1 = [];
    for (let i = 0; i < size / 2; i++) round1.push([leaves[2 * i] || null, leaves[2 * i + 1] || null]);
  } else {
    const order = seedOrder(size);
    const pos = order.map((sn) => (sn <= nQual ? seeded[sn - 1] : null));
    round1 = [];
    for (let i = 0; i < size / 2; i++) round1.push([pos[2 * i] || null, pos[2 * i + 1] || null]);
    separateRound1(round1, groupOf);
  }
  return bracketFromRound1(round1, tier);
}
// World Cup style fixed cross seeding. groupsQual = per-group entrantIds in rank
// order (index 0 = group A, 1 = B, …). Applies only when every group has exactly
// 2 qualifiers and the group count is a power of 2 (2, 4, 8…).
//
// Groups are paired by HALF-OFFSET: partner(i) = (i + g/2) % g. So Winner(i) meets
// Runner-up(partner) and vice-versa, split into OPPOSITE bracket halves, so a group's
// winner & runner-up can only meet in the final. This gives:
//   2 groups → WA-RUB, WB-RUA
//   4 groups → WA-RUC, WB-RUD (partner A↔C, B↔D)
//   8 groups → WA-RUE, WB-RUF, WC-RUG, WD-RUH (partner A↔E, B↔F, C↔G, D↔H)
function crossSeedRound1(groupsQual) {
  const g = groupsQual.length;
  if (g < 2) return null;
  if ((g & (g - 1)) !== 0) return null;           // group count must be a power of 2
  if (!groupsQual.every((a) => a.length === 2)) return null; // exactly 2 per group
  const W = groupsQual.map((a) => a[0]), R = groupsQual.map((a) => a[1]);
  // Half-offset partner group: Winner A vs Runner-up E (8 groups), Winner A vs
  // Runner-up C (4 groups), Winner A vs Runner-up B (2 groups). It's an involution
  // (partner(partner(i))==i), so the sibling construction below still splits a group's
  // winner & runner-up into opposite bracket halves.
  const partner = (i) => (i + g / 2) % g;
  // Left half: winners of the low-half groups in standard bracket-seed order,
  // each vs the runner-up of its partner group.
  const lowGroups = seedOrder(g / 2).map((s) => s - 1);
  const left = lowGroups.map((i) => [W[i], R[partner(i)]]);
  // Right half: the sibling match of each left match ([W(partner), RU(group)]),
  // swapped within every quarter so partner teams land in opposite halves.
  const right = [];
  for (let k = 0; k < lowGroups.length; k += 2) {
    const a = lowGroups[k], b = lowGroups[k + 1];
    if (b !== undefined) { right.push([W[partner(b)], R[b]]); right.push([W[partner(a)], R[a]]); }
    else right.push([W[partner(a)], R[a]]);
  }
  return left.concat(right);
}
async function rewritePlayoffMatches(sheets, id, newRows) {
  // Full A2:Q range so Scheduled_Date (col Q) travels with each row through the
  // clear+rewrite; reading only A2:P orphaned dates onto the wrong matches.
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const rows = r.data.values || [];
  // Keep valid rows only: drop this tournament's PLAYOFF rows (being rewritten) AND
  // any orphaned/garbage rows with no Tournament_ID or Match_ID (leftover shells).
  const keep = rows.filter((x) => x[0] && x[1] && !(x[0] === id && x[2] === "PLAYOFF"));
  const all = keep.concat(newRows).map(padMatchRow);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  if (all.length) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2`, valueInputOption: "RAW", requestBody: { values: all },
    });
  }
}
// Compute current group standings for a tournament -> [{label, standings:[{entrantId,rank,wins,gd,gf}]}]
async function computeTournamentStandings(sheets, id) {
  const grRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` });
  const grRows = (grRes.data.values || []).filter((x) => x[0] === id);
  const members = new Map();
  for (const x of grRows) { const l = x[2]; if (!members.has(l)) members.set(l, []); members.get(l).push(x[3]); }
  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` });
  const matches = (mRes.data.values || []).filter((x) => x[0] === id && x[2] === "GROUP").map(mapMatchRow);
  const sMap = await readRankModes(sheets);
  const rankMode = rankModeFor(sMap, id), tieMode = tieModeFor(sMap, id);
  const out = [];
  for (const [label, ids] of [...members.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    const gm = matches.filter((m) => m.groupLabel === label);
    out.push({ label, standings: computeGroupStandings(gm, ids, rankMode, tieMode) });
  }
  return out;
}
const seedSort = (a, b) => a.rank - b.rank || b.wins - a.wins || b.gd - a.gd || b.gf - a.gf;

// Build the playoff bracket tier(s) from group standings, without touching the
// sheet. Shared by the real generator (tGeneratePlayoff) and the projection
// preview (buildPlayoffProjection), so both seed identically (cross-seed when
// every group has exactly N qualifiers and the group count is a power of 2).
// Returns { built:[{tier,b}], summary, champCount, prospCount }.
// Why crossSeedRound1() returned null (so the engine can tell the admin why the
// bracket fell back to plain seeding instead of Juara-vs-Runner-up crossing).
function crossFallbackReason(groupsQual) {
  const g = groupsQual.length;
  if (g < 2) return "Crossing perlu minimal 2 grup — pakai seeding biasa.";
  if ((g & (g - 1)) !== 0) return `Crossing perlu jumlah grup 2/4/8; sekarang ${g} grup — pakai seeding biasa.`;
  const bad = groupsQual.filter((a) => a.length !== 2).length;
  if (bad) return `Crossing perlu tepat 2 tim lolos tiap grup; ${bad} grup tidak — pakai seeding biasa.`;
  return "Crossing tidak dapat diterapkan — pakai seeding biasa.";
}
function buildPlayoffTiers(groups, format, N, crossOn) {
  crossOn = crossOn !== false; // default ON — World Cup cross-seed (Winner A vs Runner-up C, …)
  const champCount = groups.reduce((n, g) => n + g.standings.filter((s) => s.rank <= N).length, 0);
  const prospCount = groups.reduce((n, g) => n + g.standings.filter((s) => s.rank > N).length, 0);
  const built = [], summary = [];
  const emitTier = (tier, predicate) => {
    const groupsQual = groups.map((g) => g.standings.filter(predicate).sort((a, b) => a.rank - b.rank).map((s) => s.entrantId));
    const cross = crossOn ? crossSeedRound1(groupsQual) : null;
    let b, method, note = "";
    if (cross) { b = bracketFromRound1(cross, tier); method = "cross"; }
    else {
      const flat = [];
      const groupOf = {};
      groups.forEach((g) => g.standings.filter(predicate).forEach((s) => { flat.push(s); groupOf[s.entrantId] = g.label; }));
      flat.sort(seedSort);
      b = buildBracket(flat.map((s) => s.entrantId), tier, groupOf);
      method = "seed";
      // Explain WHY the requested cross-seed couldn't be applied, so the engine
      // can warn instead of silently producing a plain-seeded (non-cross) bracket.
      if (crossOn) note = crossFallbackReason(groupsQual);
    }
    built.push({ tier, b });
    summary.push({ tier, method, note, entrants: b.nQual, rounds: b.numRounds, bronze: b.bronze, matches: b.matches.length });
  };
  if (format === "SPLIT") {
    if (champCount >= 2) emitTier("CHAMPION", (s) => s.rank <= N);
    if (prospCount >= 2) emitTier("PROSPECT", (s) => s.rank > N);
  } else {
    if (champCount >= 2) emitTier("MAIN", (s) => s.rank <= N);
  }
  return { built, summary, champCount, prospCount };
}

// Overall qualification: pool every team across all groups, rank them globally
// (most wins → point diff → points for → fewer against), take the top `topN`
// by ranking, and seed them into a single MAIN bracket (performance seeding,
// with same-group round-1 avoidance). Ignores group position, so e.g. the best
// 8 teams overall advance even if 3 came from the same group.
function buildOverallTiers(groups, topN, mode, adv) {
  const pointsMode = normRankMode(mode) === "points";
  const mk = (s) => pointsMode ? (s.points != null ? s.points : pointsOf(s)) : s.wins;
  const byRec = (x, y) => (mk(y) - mk(x)) || (y.gd - x.gd) || (y.gf - x.gf) || (x.ga - y.ga);
  adv = (adv | 0) >= 1 ? (adv | 0) : 2;
  // Qualification rule: the top `adv` of EACH group qualify directly; any remaining
  // slots up to topN are filled by the best of the rest (wildcard — e.g. the best
  // 3rd-placed teams, by record). So group winners/runners-up are never pushed out
  // by a strong 3rd from another group.
  const groupOf = {}, direct = [], rest = [];
  groups.forEach((g) => g.standings.forEach((s) => {
    groupOf[s.entrantId] = g.label;
    if ((s.rank || 99) <= adv) direct.push(s); else rest.push(s);
  }));
  rest.sort(byRec);
  let quals;
  if ((topN | 0) <= direct.length) quals = direct.slice().sort(byRec).slice(0, topN | 0);
  else quals = direct.concat(rest.slice(0, (topN | 0) - direct.length));
  // Tiered seeding (UEFA/World-Cup style): group winners first (seeded among themselves
  // by record), then runners-up, then wildcards (best 3rd+). This makes winners the top
  // seeds who face a lower tier — never another winner — in the first knockout round.
  const tierOf = {}; quals.forEach((s) => { tierOf[s.entrantId] = (s.rank | 0) || 9; });
  const byTierRec = (x, y) => (((x.rank | 0) || 9) - ((y.rank | 0) || 9)) || byRec(x, y);
  const seeded = quals.slice().sort(byTierRec);
  const b = buildBracket(seeded.map((s) => s.entrantId), "MAIN", groupOf, tierOf);
  const built = b.nQual >= 2 ? [{ tier: "MAIN", b }] : [];
  const summary = built.map(({ tier, b }) => ({ tier, method: "overall", entrants: b.nQual, rounds: b.numRounds, bronze: b.bronze, matches: b.matches.length }));
  return { built, summary, qualified: b.nQual };
}
// Projected playoff bracket, computed from the group *structure* alone (labels
// + size + format + advancers), so spectators can preview the knockout path
// before any group score is in. Slots carry placeholder labels like
// "Winner Grup A" / "Runner-up Grup C" instead of real teams.
function playoffProjectionRankLabel(rank, label) {
  const word = rank === 1 ? "Winner" : rank === 2 ? "Runner-up" : `Peringkat ${rank}`;
  return `${word} Grup ${label}`;
}
// Overall-mode ("N besar") entrant labels for the nameless bracket projection.
// Direct qualifiers (top `adv` of their group) keep their group-position label
// ("Winner / Runner-up / Peringkat n Grup X"). Teams that got in on record across
// groups (wildcards) are shown by their OVERALL seed — "Wildcard · Unggulan 13" —
// mirroring buildOverallTiers' tiered seeding (winners → runners-up → wildcards),
// instead of a misleading within-group rank like "Peringkat 5 Grup A".
function overallEntrantLabels(groups, topN, adv, mode) {
  const out = {};
  for (const g of groups) for (const s of g.standings) out[s.entrantId] = playoffProjectionRankLabel(s.rank, g.label);
  const a = (adv | 0) >= 1 ? (adv | 0) : 2;
  const N = topN | 0;
  if (N < 2) return out;
  const pointsMode = normRankMode(mode) === "points";
  const mk = (s) => pointsMode ? (s.points != null ? s.points : pointsOf(s)) : s.wins;
  const byRec = (x, y) => (mk(y) - mk(x)) || (y.gd - x.gd) || (y.gf - x.gf) || (x.ga - y.ga);
  const direct = [], rest = [];
  for (const g of groups) for (const s of g.standings) ((s.rank || 99) <= a ? direct : rest).push(s);
  rest.sort(byRec);
  const quals = N <= direct.length ? direct.slice().sort(byRec).slice(0, N) : direct.concat(rest.slice(0, N - direct.length));
  const byTierRec = (x, y) => (((x.rank | 0) || 9) - ((y.rank | 0) || 9)) || byRec(x, y);
  quals.slice().sort(byTierRec).forEach((s, i) => {
    if ((s.rank || 99) > a) out[s.entrantId] = `Wildcard · Unggulan ${i + 1}`;
  });
  return out;
}
// Group-based seed placeholder labels for an n-slot bracket:
// "Winner Grup A", "Runner-up Grup A", "Winner Grup B", … (group-major).
// Falls back to "Unggulan i" only when no group labels are available.
function seedGroupLabels(n, groupLabels) {
  const labels = (groupLabels || []).filter((x) => x != null && x !== "");
  if (!labels.length) return Array.from({ length: n }, (_, i) => `Unggulan ${i + 1}`);
  const perGroup = Math.max(1, Math.ceil(n / labels.length));
  const out = [];
  for (let g = 0; g < labels.length && out.length < n; g++) {
    for (let r = 1; r <= perGroup && out.length < n; r++) out.push(playoffProjectionRankLabel(r, labels[g]));
  }
  while (out.length < n) out.push(`Unggulan ${out.length + 1}`);
  return out;
}
// Shape one built bracket into the projected-view tier object, mapping each
// slot token to its human placeholder label via lab().
function projectionTierView(tier, b, lab) {
  const view = (m) => ({
    matchId: "", round: m.round, idx: m.idx, court: "", time: "", date: "",
    teamA: lab(m.a), teamB: lab(m.b), entrantA: null, entrantB: null,
    scoreA: "", scoreB: "", winner: "", status: m.status, projected: true,
  });
  const rounds = [];
  for (let rr = 1; rr <= b.numRounds; rr++) {
    rounds.push({ round: rr, matches: b.matches.filter((m) => parseInt(m.round) === rr).sort((a, c) => a.idx - c.idx).map(view) });
  }
  const bronzeM = b.matches.find((m) => String(m.round) === "BRONZE");
  return { tier, numRounds: b.numRounds, nQual: b.nQual, rounds, bronze: bronzeM ? view(bronzeM) : null, podium: { champion: "", runnerUp: "", third: "" }, projected: true };
}
function buildPlayoffProjection(groupsInfo, format, N) {
  // groupsInfo: [{ label, size }] — one entry per group, size = teams in it.
  if (!groupsInfo.length) return [];
  const labelOf = {};
  const groups = groupsInfo.map((g) => ({
    label: g.label,
    standings: Array.from({ length: Math.max(0, g.size) }, (_, i) => {
      const rank = i + 1, id = `${g.label}#${rank}`;
      labelOf[id] = playoffProjectionRankLabel(rank, g.label);
      return { entrantId: id, rank, wins: 0, gd: 0, gf: 0 };
    }),
  }));
  const { built, summary } = buildPlayoffTiers(groups, format, N);
  const methodByTier = {}; summary.forEach((s) => { methodByTier[s.tier] = s.method; });
  // Label policy per tier:
  //  - Cross-seeded tiers (group count 2/4/8) are deterministic and always full — no BYE —
  //    so show the real crossing with group-position labels ("Juara Grup A vs Runner-up Grup C").
  //  - Plain-seeded tiers that are FULL (no BYE, e.g. a 16-team lower bracket) also show
  //    group-position labels ("Peringkat 3 Grup A"), so spectators see WHICH teams are in
  //    play rather than opaque seed numbers. The exact seat still firms up on final standings,
  //    but every slot is a real qualifier and the view sits under a "Simulasi" header.
  //  - Plain-seeded tiers WITH a BYE keep neutral seed numbers ("Unggulan N"): there the bye
  //    slots (and the top seats) are decided by the final standings, so naming a group would mislead.
  const seedLab = (tier) => {
    const pred = tier === "PROSPECT" ? (s) => s.rank > N : (s) => s.rank <= N;
    const flat = [];
    groups.forEach((g) => g.standings.filter(pred).forEach((s) => flat.push(s)));
    flat.sort(seedSort);
    const gmap = {}; flat.forEach((s, i) => { gmap[s.entrantId] = `Unggulan ${i + 1}`; });
    return (id) => (id ? (gmap[id] || "") : "");
  };
  const baseLab = (id) => (id ? (labelOf[id] || "") : "");
  const labFor = (tier, b) => {
    if (methodByTier[tier] === "cross") return baseLab;        // deterministic group cross
    const nq = b.nQual || 0;
    return nq === nextPow2(nq) ? baseLab : seedLab(tier);      // full → group labels; has BYE → neutral seeds
  };
  return built.map(({ tier, b }) => projectionTierView(tier, b, labFor(tier, b)));
}
// "Top N overall" projection: a single seeded MAIN bracket with placeholder
// seed labels ("Unggulan 1" vs "Unggulan N"), matching the buildOverallTiers
// generator. totalTeams caps N so we never project more slots than exist.
function buildOverallProjection(totalTeams, topN, groupLabels, adv) {
  const n = Math.min(Math.max(0, topN | 0), Math.max(0, totalTeams | 0));
  if (n < 2) return [];
  const labels = (groupLabels || []).filter((x) => x != null && x !== "");
  // No group labels → generic unggulan seeds, standard bracket (no separation possible).
  if (!labels.length) {
    const labelOf = {}, seeded = [];
    for (let i = 1; i <= n; i++) { const id = `S${i}`; labelOf[id] = `Unggulan ${i}`; seeded.push(id); }
    const b = buildBracket(seeded, "MAIN", null);
    return [projectionTierView("MAIN", b, (id) => (id ? labelOf[id] || "" : ""))];
  }
  // Tiered placeholders mirroring the real generator: winners (rank 1, every group),
  // then runners-up (rank 2), then 3rd-place wildcards, capped at n — with group info so
  // the preview gets the same crossing + half/quarter separation.
  const G = labels.length, labelOf = {}, groupOf = {}, tierOf = {}, seeded = [];
  let rank = 1;
  while (seeded.length < n) {
    for (let gi = 0; gi < G && seeded.length < n; gi++) {
      const g = labels[gi], id = `S${seeded.length + 1}`;
      labelOf[id] = `Unggulan ${seeded.length + 1}`;
      seeded.push(id); groupOf[id] = g; tierOf[id] = rank;
    }
    rank++;
  }
  const b = buildBracket(seeded, "MAIN", groupOf, tierOf);
  // Neutral seed labels only — real teams and exact seat/BYE positions depend on the
  // final overall standings, so the projection never names a group.
  return [projectionTierView("MAIN", b, (id) => (id ? labelOf[id] || "" : ""))];
}
// Nameless mirror of an already-generated real bracket: keeps the bracket's EXACT
// structure and pairings, only replacing each entrant with its group-position label
// ("Winner Grup A" vs "Runner-up Grup E") so player names stay hidden until the group
// stage is complete. entrantLabel maps entrantId -> placeholder. (Previously this
// re-derived a standard seed, which mis-showed cross-seeded pairings as Winner A vs
// Runner-up H.)
function projectionFromBrackets(brackets, entrantLabel) {
  const lab = (eid) => (eid ? (entrantLabel[eid] || "") : "");
  return (brackets || []).filter((t) => (t.nQual || 0) >= 2).map((t) => {
    // Preserve BYE status so the public/mobile board renders a bye slot as "BYE"
    // (dimmed, no opponent) instead of a confusing "TBD" against a phantom seed number.
    const conv = (m) => ({
      // Keep the scheduled time/court/date on the projection (names stay hidden) so the
      // board can show WHEN each projected round plays and estimate the playoff start.
      matchId: m.matchId || "", round: m.round, idx: m.idx, court: m.court || "", time: m.time || "", date: m.date || "",
      teamA: lab(m.entrantA), teamB: lab(m.entrantB), entrantA: null, entrantB: null,
      scoreA: "", scoreB: "", winner: "", status: m.status === "BYE" ? "BYE" : "SCHEDULED", projected: true,
    });
    const rounds = (t.rounds || []).map((r) => ({ round: r.round, matches: (r.matches || []).map(conv) }));
    return { tier: t.tier, numRounds: t.numRounds, nQual: t.nQual, rounds, bronze: t.bronze ? conv(t.bronze) : null, podium: { champion: "", runnerUp: "", third: "" }, projected: true };
  });
}
// Provisional "N besar" qualification panel shown above the bracket while the
// group stage runs (top-N overall mode). A team's name is revealed only once it
// has MATHEMATICALLY clinched a top-N spot; contested slots stay "TBC".
//
// Clinch is by wins (primary ranking key), and SAFE — a team is confirmed only
// when it cannot be pushed out of the top N in ANY completion of the remaining
// matches. Because teams in a group play each other, not everyone can win their
// remaining games; we therefore brute-force each group's remaining matches to
// get the true worst case (the old per-team "wins+remaining" bound was far too
// pessimistic and confirmed almost nobody). Ties in wins are counted as threats,
// so we never confirm prematurely.
// Build per-group win/remaining structs aligned with groupList.
function qpGroupStructs(groupList, groupMatches) {
  const has = (v) => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
  const groups = (groupList || []).map((g) => {
    const ids = (g.standings || []).map((s) => s.entrantId);
    const wins = {}; (g.standings || []).forEach((s) => { wins[s.entrantId] = s.wins || 0; });
    return { ids, wins, rem: [] };
  });
  const byLabel = {}; (groupList || []).forEach((g, i) => { byLabel[g.label] = groups[i]; });
  (groupMatches || []).forEach((m) => {
    if (has(m.scoreA) && has(m.scoreB)) return;
    const g = byLabel[m.groupLabel]; if (!g || !m.entrantA || !m.entrantB) return;
    g.rem.push([m.entrantA, m.entrantB]);
  });
  return groups;
}
// Max number of teams (id !== exclude) in group g that can finish with wins >= T
// over all completions of g's remaining matches. forcedLoser (if set) loses all
// its remaining matches (used to hold the team under test at its floor).
const QP_CAP = 16; // enumeration guard (2^16); huge early-stage groups fall back to naive
function qpGroupMaxAtOrAbove(g, T, exclude, forcedLoser) {
  const base = {}; g.ids.forEach((id) => { base[id] = g.wins[id] || 0; });
  const free = [];
  g.rem.forEach(([a, b]) => {
    if (forcedLoser && (a === forcedLoser || b === forcedLoser)) { const opp = a === forcedLoser ? b : a; base[opp] = (base[opp] || 0) + 1; }
    else free.push([a, b]);
  });
  const k = free.length;
  if (k > QP_CAP) { let c = 0; g.ids.forEach((id) => { if (id !== exclude) { const maxW = (base[id] || 0) + free.filter(([a, b]) => a === id || b === id).length; if (maxW >= T) c++; } }); return c; }
  let best = 0;
  for (let mask = 0; mask < (1 << k); mask++) {
    const w = Object.assign({}, base);
    for (let i = 0; i < k; i++) { const [a, b] = free[i]; const winner = (mask >> i) & 1 ? a : b; w[winner] = (w[winner] || 0) + 1; }
    let cnt = 0; for (const id of g.ids) { if (id !== exclude && (w[id] || 0) >= T) cnt++; }
    if (cnt > best) best = cnt;
  }
  return best;
}
const qpRank = (a, b) => (Number(b.clinched) - Number(a.clinched)) || (b.wins - a.wins) || (b.gd - a.gd) || (b.gf - a.gf);
// Overall "N besar" panel: top-N across all groups by ranking; a name shows only
// once the team has clinched a top-N overall spot (see clinch note above).
function buildQualifyPanel(groupList, groupMatches, N, nameFn, mode, adv) {
  if (!(N >= 2)) return null;
  adv = (adv | 0) >= 1 ? (adv | 0) : 2;
  // Qualification = top `adv` of each group (direct) + the best of the rest
  // (wildcard, e.g. best 3rd-placed teams) to fill up to N. Direct names are
  // revealed once that group has finished all its matches; wildcard names only
  // once EVERY group is complete (then the best remaining are known for sure).
  const gs = qpGroupStructs(groupList, groupMatches);
  const pointsMode = normRankMode(mode) === "points";
  const mk = (s) => pointsMode ? (s.points != null ? s.points : 0) : (s.wins || 0);
  const byRec = (x, y) => (mk(y) - mk(x)) || ((y.gd || 0) - (x.gd || 0)) || ((y.gf || 0) - (x.gf || 0)) || ((x.ga || 0) - (y.ga || 0));
  const direct = [], rest = [];
  (groupList || []).forEach((g, gi) => {
    const gc = gs[gi] && gs[gi].rem.length === 0;
    (g.standings || []).forEach((s) => {
      const rec = { entrantId: s.entrantId, group: g.label, gComplete: !!gc, wins: s.wins || 0, gd: s.gd || 0, gf: s.gf || 0, ga: s.ga || 0, points: s.points, rank: s.rank };
      if ((s.rank || 99) <= adv) direct.push(rec); else rest.push(rec);
    });
  });
  if (!direct.length && !rest.length) return null;
  const allComplete = gs.length > 0 && gs.every((g) => g.rem.length === 0) && (groupMatches || []).length > 0;
  const directCount = Math.min(N, direct.length);
  const wildCount = Math.max(0, N - directCount);
  const directSorted = direct.slice().sort(byRec).slice(0, directCount);
  const wildSorted = rest.slice().sort(byRec).slice(0, wildCount);
  const slots = []; let pos = 1;
  directSorted.forEach((r) => slots.push({ pos: pos++, kind: "direct", group: r.group,
    team: r.gComplete ? nameFn(r.entrantId) : "", entrantId: r.gComplete ? r.entrantId : "", confirmed: !!r.gComplete }));
  wildSorted.forEach((r) => slots.push({ pos: pos++, kind: "wildcard", group: r.group,
    team: allComplete ? nameFn(r.entrantId) : "", entrantId: allComplete ? r.entrantId : "", confirmed: !!allComplete }));
  while (slots.length < N) slots.push({ pos: pos++, kind: slots.length < directCount ? "direct" : "wildcard", group: "", team: "", entrantId: "", confirmed: false });
  return { mode: "overall", size: N, adv, directCount, wildCount, confirmed: slots.filter((s) => s.confirmed).length, slots };
}
// Per-group panel: for each group, the top-N teams that advance. A name shows
// once the team has clinched a top-N spot WITHIN ITS OWN GROUP (single-group
// worst case), else "TBC".
function buildQualifyPanelPerGroup(groupList, groupMatches, N, nameFn) {
  if (!(N >= 1)) return null;
  const groups = qpGroupStructs(groupList, groupMatches);
  const out = [];
  (groupList || []).forEach((gl, gi) => {
    const g = groups[gi];
    // A team's name is revealed only once its OWN group has finished ALL matches.
    // While a group still has matches to play, every slot stays "TBC" — even a
    // mathematically-safe leader — so no player name enters the board early.
    // Once the group is complete its standings are final, so the top-N (full
    // tiebreakers applied; gl.standings is already rank-ordered) are confirmed.
    const complete = (g.rem || []).length === 0;
    const finalTopN = complete ? new Set((gl.standings || []).slice(0, N).map((s) => s.entrantId)) : null;
    const teams = (gl.standings || []).map((s) => ({ entrantId: s.entrantId, wins: s.wins || 0, gd: s.gd || 0, gf: s.gf || 0 }));
    if (!teams.length) return;
    teams.forEach((x) => { x.clinched = !!(finalTopN && finalTopN.has(x.entrantId)); });
    teams.sort(qpRank);
    const slots = [];
    for (let i = 0; i < N; i++) { const t = teams[i]; slots.push({ pos: i + 1, team: t && t.clinched ? nameFn(t.entrantId) : "", entrantId: t && t.clinched ? t.entrantId : "", confirmed: !!(t && t.clinched) }); }
    out.push({ label: gl.label, confirmed: slots.filter((s) => s.confirmed).length, slots });
  });
  if (!out.length) return null;
  return { mode: "group", perGroupN: N, groups: out };
}
// Pick the projection that matches the tournament's intended playoff plan:
// top-N overall (seed labels) when topOverall >= 2, else per-group (group labels).
function playoffProjectionFor(groupsInfo, format, N, topOverall) {
  if ((topOverall | 0) >= 2) {
    const total = groupsInfo.reduce((s, g) => s + (g.size || 0), 0);
    return buildOverallProjection(total, topOverall, groupsInfo.map((g) => g.label), N);
  }
  return buildPlayoffProjection(groupsInfo, format, N);
}
// Persist the intended playoff plan (col K) so the simulation preview matches
// how the bracket will be generated: topOverall >= 2 → "N besar" seed bracket,
// otherwise per-group. Does not generate anything; only drives the projection.
async function tSetPlayoffPlan(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const topOverall = parseInt((body || {}).topOverall) || 0;
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:K` });
  const rows = r.data.values || [], i = rows.findIndex((x) => x[0] === id);
  if (i === -1) return respond(404, { error: "Tournament not found" });
  while (rows[i].length < 11) rows[i].push("");
  rows[i][10] = topOverall >= 2 ? String(topOverall) : "";
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A${i + 2}:K${i + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [rows[i]] },
  });
  return respond(200, { success: true, topOverall: topOverall >= 2 ? topOverall : 0 });
}
// Parse the stored Auto_Playoff cell (col L). Returns the plan object when auto
// generation is enabled, else null.
function parseAutoPlan(cell) {
  const s = String(cell || "").trim();
  if (!s) return null;
  try { const o = JSON.parse(s); return (o && o.auto) ? o : null; } catch (e) { return s.toUpperCase() === "AUTO" ? { auto: true } : null; }
}
// Enable/disable auto playoff generation for a tournament. When enabled the admin's
// playoff schedule + cross-seed choice are stored (col L) and reused the moment the
// group stage completes. No bracket is generated here.
async function tSetPlayoffAuto(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:L` });
  const rows = r.data.values || [], i = rows.findIndex((x) => x[0] === id);
  if (i === -1) return respond(404, { error: "Tournament not found" });
  const b = body || {};
  let cell = "";
  if (b.auto) {
    cell = JSON.stringify({
      auto: true,
      startTime: normClock(b.startTime) || "",
      numCourts: parseInt(b.numCourts) || 0,
      courtNumbers: String(b.courtNumbers || "").trim(),
      matchMinutes: parseInt(b.matchMinutes) || 0,
      date: String(b.date || "").trim(),
      crossSeed: b.crossSeed !== false,
      breaks: Array.isArray(b.breaks) ? b.breaks.slice(0, 2) : [],
    });
  }
  while (rows[i].length < 12) rows[i].push("");
  rows[i][11] = cell;
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A${i + 2}:L${i + 2}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [rows[i]] },
  });
  return respond(200, { success: true, auto: !!b.auto });
}
// Best-effort: after a group match is saved, if the tournament has auto playoff
// enabled, the group stage is fully done, and no bracket exists yet, generate it.
// matchRows = the freshly-updated Tournament_Matches rows (A2:P) from the caller.
async function maybeAutoGeneratePlayoff(sheets, id) {
  if (!id) return false;
  // Re-read matches fresh so concurrent score saves are reflected (avoids a race
  // where two clients each hold a stale snapshot missing the other's save).
  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` });
  const matchRows = mRes.data.values || [];
  if (matchRows.some((x) => x[0] === id && x[2] === "PLAYOFF")) return false; // already generated
  const grp = matchRows.filter((x) => x[0] === id && x[2] === "GROUP");
  const done = (x) => x[14] === "DONE" || (x[11] !== "" && x[12] !== "" && !isNaN(Number(x[11])) && !isNaN(Number(x[12])));
  if (!grp.length || !grp.every(done)) return false;
  const tRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:L` });
  const tRow = (tRes.data.values || []).find((x) => x[0] === id);
  if (!tRow) return false;
  const plan = parseAutoPlan(tRow[11]);
  if (!plan) return false;
  if (plan.mode === "reseed") return false; // reseed mode refreshes an existing hand-made bracket, never auto-creates one
  // Schedule from the stored plan, falling back to the event's settings.
  let evStart = "", evMin = 0, evDate = "";
  try {
    const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` });
    const ev = (evRes.data.values || []).find((x) => x[0] === tRow[1]);
    if (ev) { evStart = ev[4] || ""; evMin = parseInt(ev[6]) || 0; evDate = ev[3] || ""; }
  } catch (e) { /* ignore */ }
  const planBody = {
    startTime: plan.startTime || evStart || "09:00",
    numCourts: plan.numCourts || 0,           // tGeneratePlayoff reuses the group-stage courts
    courtNumbers: plan.courtNumbers || "",    // explicit playoff courts, blank = reuse group courts
    matchMinutes: plan.matchMinutes || evMin || 30,
    date: plan.date || evDate || "",
    breaks: Array.isArray(plan.breaks) ? plan.breaks : [],
    crossSeed: plan.crossSeed !== false,
    topOverall: parseInt(tRow[10]) || 0,
  };
  const res = await tGeneratePlayoff(id, planBody);
  return !!(res && res.statusCode === 200);
}
// Best-effort: refresh an EXISTING playoff bracket's entrants from the FINAL group
// standings the moment the group stage completes, WITHOUT rescheduling. Used for a
// bracket whose timeline was laid out by hand (a fixed rundown): the saved
// time/court/date/Match_ID of every slot are preserved, only the teams in each
// slot are re-seeded (same cross-seed the generator uses). Opt-in via col L
// {auto:true, mode:"reseed"}. Runs only when: a bracket already exists, every group
// match is scored, and NO playoff match has a score yet (never disturb a bracket
// that has already started). Because advancement is positional and the schedule is
// team-independent, swapping the seeds leaves the rundown intact.
async function maybeAutoReseedPlayoff(sheets, id) {
  if (!id) return false;
  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const allRows = mRes.data.values || [];
  const play = allRows.filter((x) => x[0] === id && x[2] === "PLAYOFF");
  if (!play.length) return false; // no bracket to reseed
  const grp = allRows.filter((x) => x[0] === id && x[2] === "GROUP");
  const done = (x) => x[14] === "DONE" || (x[11] !== "" && x[12] !== "" && !isNaN(Number(x[11])) && !isNaN(Number(x[12])));
  if (!grp.length || !grp.every(done)) return false; // group stage not complete
  const scored = (v) => v !== "" && v != null && !isNaN(Number(v));
  if (play.some((x) => scored(x[11]) || scored(x[12]))) return false; // playoff already underway
  const tRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:L` });
  const tRow = (tRes.data.values || []).find((x) => x[0] === id);
  if (!tRow) return false;
  const plan = parseAutoPlan(tRow[11]);
  if (!plan || plan.mode !== "reseed") return false; // opt-in, in-place mode only
  const format = tRow[4] || "SINGLE", N = parseInt(tRow[6]) || 2;
  const groups = await computeTournamentStandings(sheets, id);
  if (!groups.length) return false;
  const topOverall = parseInt(tRow[10]) || 0;
  let built;
  if (topOverall >= 2) built = buildOverallTiers(groups, topOverall, rankModeFor(await readRankModes(sheets), id), N).built;
  else built = buildPlayoffTiers(groups, format, N, plan.crossSeed !== false).built;
  if (!built.length) return false;
  // Freshly-built matches keyed by bracket|round|slot — the SAME shape the existing
  // bracket was generated with, so entrants map 1:1 onto the saved schedule.
  const key = (br, rd, sl) => `${br}|${rd}|${sl}`;
  const want = new Map();
  built.forEach(({ b }) => b.matches.forEach((m) => want.set(key(m.bracket, String(m.round), String(m.idx)), m)));
  // Never half-reseed: abort unless the saved slots and the rebuilt slots line up exactly.
  if (want.size !== play.length) return false;
  const newRows = play.map((x) => {
    const m = want.get(key(x[4], String(x[5]), String(x[7])));
    if (!m) return null;
    const r = x.slice(0, 17); while (r.length < 17) r.push(""); // keep Match_ID, court, slot, time, date
    r[9] = m.a || ""; r[10] = m.b || ""; r[11] = ""; r[12] = ""; r[13] = m.winner || ""; r[14] = m.status; r[15] = new Date().toISOString();
    return r;
  });
  if (newRows.some((r) => r === null)) return false; // a saved slot had no rebuilt match → abort
  await rewritePlayoffMatches(sheets, id, newRows);
  return true;
}
async function tGeneratePlayoff(id, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const tRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const tRow = (tRes.data.values || []).find((x) => x[0] === id);
  if (!tRow) return respond(404, { error: "Tournament not found" });
  const format = tRow[4] || "SINGLE", N = parseInt(tRow[6]) || 2;
  const b0 = body || {};
  // A manual seed order (knockout / "gugur langsung") builds a single-elimination
  // bracket straight from the entrants, so NO group stage is required. Group-based
  // and top-N seeding still need a completed group stage.
  const customOrder = Array.isArray(b0.seedOrder) ? b0.seedOrder.map((x) => String(x || "").trim()).filter(Boolean) : [];
  const groups = customOrder.length >= 2 ? [] : await computeTournamentStandings(sheets, id);
  if (customOrder.length < 2 && !groups.length) return respond(400, { error: "Belum ada grup/standing. Undi grup & input skor dulu." });

  const sched = {
    startTime: b0.startTime || "09:00",
    numCourts: parseInt(b0.numCourts) || 1,
    matchMinutes: parseInt(b0.matchMinutes) || 15,
    date: b0.date || "",
    // Up to 2 optional break windows for the playoff timeline.
    breaks: Array.isArray(b0.breaks) ? b0.breaks.slice(0, 2).map((x) => ({ start: normClock(x && x.start) || "", end: normClock(x && x.end) || "" })).filter((x) => x.start || x.end) : [],
  };
  // Reuse the same court numbers the group stage used (so playoff plays on courts 3-6 too).
  const mResP = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` });
  const courtPool = [...new Set((mResP.data.values || [])
    .filter((x) => x[0] === id && x[2] === "GROUP" && x[6] !== "" && x[6] != null)
    .map((x) => parseInt(x[6])).filter((x) => !isNaN(x)))].sort((a, b) => a - b);
  // Explicit per-category playoff courts (admin types e.g. "1,2,3,4" or "5") take
  // precedence, so categories can be confined to different courts and run concurrently
  // — e.g. MIXED playoff on courts 1-4 while WD playoff runs on court 5. Blank = reuse
  // the category's group-stage courts (the previous behaviour).
  const hasExplicitCourts = /\d/.test(String(b0.courtNumbers == null ? "" : b0.courtNumbers));
  sched.courtNums = hasExplicitCourts
    ? parseCourtNumbers(b0.courtNumbers, sched.numCourts)
    : (courtPool.length ? courtPool : parseCourtNumbers(b0.courtNumbers, sched.numCourts));
  sched.numCourts = sched.courtNums.length;

  // Optional "top N overall" qualification (best teams by ranking across all
  // groups), otherwise the default per-group advancement (top N/group).
  const topOverall = parseInt(b0.topOverall) || 0;
  // Modified / knockout bracket: an explicit custom seed order (array of entrantIds),
  // parsed above. The admin controls the seeding, so we keep the order as-is (no
  // same-group separation) and build a single MAIN bracket from it.
  let built, summary;
  if (customOrder.length >= 2) {
    const b = buildBracket(customOrder, "MAIN", null);
    if (b.nQual < 2) return respond(400, { error: "Perlu minimal 2 tim untuk playoff." });
    built = [{ tier: "MAIN", b }];
    summary = [{ tier: "MAIN", method: "custom", entrants: b.nQual, rounds: b.numRounds, bronze: b.bronze, matches: b.matches.length }];
  } else if (topOverall >= 2) {
    const r = buildOverallTiers(groups, topOverall, rankModeFor(await readRankModes(sheets), id), N);
    if (!r.built.length || r.qualified < 2) return respond(400, { error: "Perlu minimal 2 tim untuk playoff." });
    built = r.built; summary = r.summary;
  } else {
    // crossSeed toggle (default ON): ON = World Cup cross (Winner A vs Runner-up C, …);
    // OFF = plain rank seeding. Sent per generate from the engine.
    const crossOn = b0.crossSeed !== false;
    const r = buildPlayoffTiers(groups, format, N, crossOn);
    if (r.champCount < 2) {
      return respond(400, { error: format === "SPLIT" ? "Champion tier perlu minimal 2 tim." : `Perlu minimal 2 tim lolos (top ${N}/grup).` });
    }
    built = r.built; summary = r.summary;
  }

  const now = new Date().toISOString();
  const toRow = (m) => [id, genId("MT"), "PLAYOFF", "", m.bracket, m.round, m.court || "", m.idx, m.time || "", m.a || "", m.b || "", "", "", m.winner || "", m.status, now];

  schedulePlayoff(built, sched);
  const newRows = [];
  built.forEach(({ b }) => b.matches.forEach((m) => newRows.push(toRow(m))));

  await rewritePlayoffMatches(sheets, id, newRows);
  // Mark the fresh bracket's reseed-eligibility (col L) so it self-corrects from the
  // FINAL group standings the moment the group stage completes — the safety net that
  // keeps an early-generated bracket from freezing provisional seeds. Standard
  // group/overall seeding → mode "reseed" (schedule preserved, entrants refreshed on
  // completion). A hand-built custom seed order → mode "manual": it must stay exactly as
  // the admin arranged it, never auto-reseeded. Merges into any existing auto-plan so
  // stored auto-generate schedule fields survive.
  const isCustom = summary.some((s) => s.method === "custom");
  await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:L` }).then(async (r) => {
    const rows = r.data.values || [], i = rows.findIndex((x) => x[0] === id);
    if (i === -1) return;
    while (rows[i].length < 12) rows[i].push("");
    rows[i][7] = "PLAYOFF";
    rows[i][10] = topOverall >= 2 ? String(topOverall) : "";
    const prev = parseAutoPlan(rows[i][11]) || {};
    rows[i][11] = JSON.stringify(isCustom
      ? { ...prev, auto: true, mode: "manual" }
      : { ...prev, auto: true, mode: "reseed", crossSeed: b0.crossSeed !== false });
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A${i + 2}:L${i + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [rows[i]] } });
  });
  return respond(200, { success: true, format, brackets: summary, schedule: sched });
}
// Delete a tournament's generated playoff bracket so the board falls back to the
// simulation/projection again. Removes all PLAYOFF match rows and clears the
// tournament's PLAYOFF status; the saved simulation plan (top-N, col K) is kept.
async function tResetPlayoff(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  await rewritePlayoffMatches(sheets, id, []);
  // Clear the "PLAYOFF" status flag (col H) so the tournament is no longer marked
  // as in the knockout phase; keep the top-N plan (col K) intact.
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:K` });
  const rows = r.data.values || [], i = rows.findIndex((x) => x[0] === id);
  if (i !== -1 && (rows[i][7] || "") === "PLAYOFF") {
    while (rows[i].length < 11) rows[i].push("");
    rows[i][7] = "";
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A${i + 2}:K${i + 2}`,
      valueInputOption: "USER_ENTERED", requestBody: { values: [rows[i]] },
    });
  }
  return respond(200, { success: true });
}
// Delete an entire category (tournament): its rows across the operational tabs,
// and its entry in the linked registration form config (so the public form drops
// it immediately). Additive to the API surface; touches no ELO calculation.
async function tDeleteTournament(tid) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:K` });
  const trRows = trRes.data.values || [];
  const row = trRows.find((r) => r[0] === tid);
  if (!row) return respond(404, { error: "Kategori tidak ditemukan." });
  const eventId = row[1] || "";
  // Rewrite a tab keeping every row whose tournament_id (at tidCol) != tid.
  async function purge(tab, range, tidCol) {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!${range}` }).catch(() => ({ data: { values: [] } }));
    const rows = res.data.values || [];
    const keep = rows.filter((r) => (r[tidCol] || "") !== tid);
    if (keep.length === rows.length) return 0;
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${tab}!${range}` });
    if (keep.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${tab}!A2`, valueInputOption: "RAW", requestBody: { values: keep } });
    return rows.length - keep.length;
  }
  const removed = {
    tournaments: await purge(TABS.t_tournaments, "A2:K", 0),
    entrants: await purge(TABS.t_entrants, "A2:K", 0),
    groups: await purge(TABS.t_groups, "A2:H", 0),
    matches: await purge(TABS.t_matches, "A2:Q", 0),
    draws: await purge(TABS.draw_results, "A2:Q", 2),
    achievements: await purge(TABS.achievements, "A2:K", 6),
  };
  // Drop the category from the registration form config so the public form updates.
  try {
    const formId = regFormIdForEvent(eventId);
    const fRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
    const fRows = fRes.data.values || [];
    const idx = fRows.findIndex((r) => r[0] === formId);
    if (idx >= 0) {
      let cfg = {}; try { cfg = JSON.parse(fRows[idx][4] || "{}"); } catch (e) {}
      if (cfg.categories && cfg.categories[tid]) {
        delete cfg.categories[tid];
        while (fRows[idx].length < 7) fRows[idx].push("");
        fRows[idx][4] = JSON.stringify(cfg);
        fRows[idx][6] = new Date().toISOString();
        await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A${idx + 2}:G${idx + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [fRows[idx]] } });
      }
    }
  } catch (e) { console.error("Delete category reg-config cleanup:", e); }
  return respond(200, { success: true, tournamentId: tid, removed });
}
// Assign court + planned time to playoff matches, round-by-round across tiers (shared court pool).
// BYE matches get no court/time. Each tier's bronze is scheduled at that tier's final round level.
function schedulePlayoff(built, sched) {
  const courts = (sched.courtNums && sched.courtNums.length) ? sched.courtNums : Array.from({ length: Math.max(1, sched.numCourts || 1) }, (_, i) => i + 1);
  const C = courts.length;
  const dur = sched.matchMinutes || 15;
  // Optional break windows (up to 2): push any match at/after a break past it (cumulative).
  const hm = (t) => { const p = String(t || "").trim().split(":"); if (p.length < 2) return null; const h = parseInt(p[0]), m = parseInt(p[1]); return (isNaN(h) || isNaN(m)) ? null : h * 60 + m; };
  const mh = (x) => { x = ((Math.round(x) % 1440) + 1440) % 1440; return String(Math.floor(x / 60)).padStart(2, "0") + ":" + String(x % 60).padStart(2, "0"); };
  const startMin = hm(sched.startTime) || 0;
  const valid = (sched.breaks || []).map((b) => ({ s: hm(b.start), e: hm(b.end) })).filter((b) => b.s != null && b.e != null && b.e > b.s).sort((a, b) => a.s - b.s);
  const natBreaks = []; let acc = 0;
  for (const bk of valid) { natBreaks.push({ nat: bk.s - acc, dur: bk.e - bk.s }); acc += bk.e - bk.s; }
  const waveTime = (offsetSlots) => { const tN = startMin + offsetSlots * dur; let add = 0; for (const nb of natBreaks) if (tN >= nb.nat) add += nb.dur; return mh(tN + add); };
  const maxR = Math.max(0, ...built.map((t) => t.b.numRounds));
  let wave = 0;
  for (let L = 1; L <= maxR; L++) {
    const real = [];
    for (const t of built) {
      t.b.matches.forEach((m) => { if (typeof m.round === "number" && m.round === L && m.status !== "BYE") real.push(m); });
      if (L === t.b.numRounds) t.b.matches.forEach((m) => { if (String(m.round) === "BRONZE" && m.status !== "BYE") real.push(m); });
    }
    for (let j = 0; j < real.length; j++) {
      real[j].court = courts[j % C];
      real[j].time = waveTime(wave + Math.floor(j / C));
    }
    if (real.length) wave += Math.ceil(real.length / C);
  }
}
// Set court (and optionally planned time) on any match row.
// Relabel court numbers on EXISTING matches (no reschedule): keeps slots, times, scores, status.
// Repair duplicate Match_IDs in Tournament_Matches in place (via API).
// Only the Match_ID cell (column B) of duplicate rows is rewritten; scores and
// every other column are left untouched. The FIRST occurrence of each ID keeps it;
// later duplicates get a fresh unique ID. Optional body.tournamentId limits the scope.
async function tRepairMatchIds(body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const onlyTid = body && body.tournamentId ? String(body.tournamentId) : "";
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` });
  const rows = r.data.values || [];
  const seen = new Set();
  const changes = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i] || [];
    const id = row[1];
    if (!id) continue;
    if (seen.has(id)) {
      // duplicate -> only repair if within requested scope (or no scope given)
      if (onlyTid && String(row[0]) !== onlyTid) { continue; }
      let nid;
      do { nid = genId("MT"); } while (seen.has(nid));
      seen.add(nid);
      changes.push({
        cell: `${TABS.t_matches}!B${i + 2}`, newId: nid, oldId: id,
        tournamentId: row[0], group: row[3], slot: row[7], status: row[14],
      });
    } else {
      seen.add(id);
    }
  }
  if (changes.length) {
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: SHEET_ID,
      requestBody: {
        valueInputOption: "RAW",
        data: changes.map((c) => ({ range: c.cell, values: [[c.newId]] })),
      },
    });
  }
  return respond(200, { success: true, repaired: changes.length, changes });
}

async function tRemapCourts(eventId, body) {
  const sheets = getSheets();
  const b = body || {};
  const rawNums = (s) => String(s == null ? "" : s).split(/[^0-9]+/).map((x) => parseInt(x)).filter((x) => !isNaN(x) && x > 0);
  const m = {};
  if (b.map && typeof b.map === "object" && !Array.isArray(b.map)) {
    for (const k in b.map) { const a = parseInt(k), v = parseInt(b.map[k]); if (!isNaN(a) && !isNaN(v)) m[String(a)] = String(v); }
  } else {
    const from = rawNums(b.from), to = rawNums(b.to);
    if (!from.length || from.length !== to.length) return respond(400, { error: "Daftar 'dari' dan 'ke' harus sama banyak dan tidak kosong." });
    from.forEach((f, i) => { m[String(f)] = String(to[i]); });
  }
  if (!Object.keys(m).length) return respond(400, { error: "Pemetaan court kosong." });

  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const tids = (trRes.data.values || []).filter((x) => x[1] === eventId).map((x) => x[0]);
  if (!tids.length) return respond(404, { error: "Event tidak punya kategori." });

  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` });
  const rows = mRes.data.values || [];
  let changed = 0;
  for (const r of rows) {
    while (r.length < 16) r.push("");
    if (tids.includes(r[0]) && String(r[6]).trim() !== "") {
      const key = String(parseInt(r[6]));
      if (m[key] !== undefined && m[key] !== String(r[6])) { r[6] = m[key]; changed++; }
    }
  }
  if (changed) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P`,
      valueInputOption: "RAW", requestBody: { values: rows },
    });
  }
  return respond(200, { success: true, changed, map: m });
}

// ==============================================================
// SCHEDULE ROUND-TRIP: export all matches of an event to a friendly
// "Jadwal_Import" tab, let the admin edit Court/Tanggal/Jam in Google
// Sheets, then import the edits back (matched by Match_ID).
// ==============================================================
const SCHED_IMPORT_TAB = "Jadwal_Import";
const SCHED_IMPORT_HEADER = ["Match_ID", "Kategori", "Stage", "Grup/Babak", "Tim A", "Tim B", "Court", "Tanggal (YYYY-MM-DD)", "Jam (HH:MM)"];

// Create the import tab if missing; return its sheetId (gid).
async function ensureScheduleImportTab(sheets) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID, fields: "sheets(properties(sheetId,title))" });
  const sh = (meta.data.sheets || []).find((s) => s.properties.title === SCHED_IMPORT_TAB);
  if (sh) return sh.properties.sheetId;
  const res = await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title: SCHED_IMPORT_TAB } } }] },
  });
  return res.data.replies[0].addSheet.properties.sheetId;
}

// Resolve the event's categories + entrant-name map (entrantId -> "p1 + p2").
async function eventCatsAndNames(sheets, eventId) {
  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const trs = (trRes.data.values || []).filter((x) => x[1] === eventId);
  const tids = trs.map((x) => x[0]);
  const catByTid = {};
  trs.forEach((x) => { catByTid[x[0]] = x[2] || ""; });
  const grRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` });
  const dmap = await loadDisplayNames(sheets);
  const names = {};
  for (const x of (grRes.data.values || [])) if (tids.includes(x[0])) names[x[3]] = displayPair(dmap, x[4], x[5]);
  return { tids, catByTid, names };
}

async function tExportSchedule(eventId) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` });
  const evRow = (evRes.data.values || []).find((x) => x[0] === eventId);
  if (!evRow) return respond(404, { error: "Event not found" });
  const { tids, catByTid, names } = await eventCatsAndNames(sheets, eventId);
  if (!tids.length) return respond(400, { error: "Belum ada kategori di event ini." });
  const nm = (eid) => (eid ? (names[eid] || eid) : "");

  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const matches = (mRes.data.values || [])
    .map((x, i) => ({ ...mapMatchRow(x), _row: i + 2 }))
    .filter((m) => tids.includes(m.tournamentId));
  if (!matches.length) return respond(400, { error: "Belum ada jadwal. Generate jadwal dulu." });
  // Group each category's matches together in play order (grup dulu, lalu playoff).
  matches.sort((a, b) =>
    (catByTid[a.tournamentId] || "").localeCompare(catByTid[b.tournamentId] || "") ||
    (a.stage === b.stage ? 0 : a.stage === "GROUP" ? -1 : 1) ||
    (a.slot - b.slot) || (a.court - b.court));

  const rows = matches.map((m) => {
    const grupBabak = m.stage === "PLAYOFF" ? `${m.bracket || ""} R${m.round || ""}`.trim() : (m.groupLabel || "");
    return [encMatchId(m.matchId, m._row), catByTid[m.tournamentId] || "", m.stage || "", grupBabak,
      nm(m.entrantA), nm(m.entrantB), m.court || "", m.date || "", normClock(m.time) || ""];
  });

  const gid = await ensureScheduleImportTab(sheets);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${SCHED_IMPORT_TAB}!A:Z` });
  // Force columns A..I to plain-text so whatever the admin types stays literal
  // (no locale auto-formatting of the date/time cells).
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: { requests: [{ repeatCell: {
      range: { sheetId: gid, startColumnIndex: 0, endColumnIndex: 9 },
      cell: { userEnteredFormat: { numberFormat: { type: "TEXT" } } },
      fields: "userEnteredFormat.numberFormat",
    } }] },
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${SCHED_IMPORT_TAB}!A1`, valueInputOption: "RAW",
    requestBody: { values: [SCHED_IMPORT_HEADER, ...rows] },
  });
  return respond(200, { success: true, tab: SCHED_IMPORT_TAB, event: evRow[1] || eventId, count: rows.length });
}

async function tImportSchedule(eventId) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  let imp;
  try {
    imp = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${SCHED_IMPORT_TAB}!A2:I` });
  } catch (e) {
    return respond(400, { error: `Tab '${SCHED_IMPORT_TAB}' belum ada — klik Export dulu.` });
  }
  const irows = imp.data.values || [];
  if (!irows.length) return respond(400, { error: `Tab '${SCHED_IMPORT_TAB}' kosong — klik Export dulu.` });

  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const tids = (trRes.data.values || []).filter((x) => x[1] === eventId).map((x) => x[0]);

  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const rows = mRes.data.values || [];
  const now = new Date().toISOString();
  let updated = 0, skipped = 0;
  const errors = [];
  for (const r of irows) {
    const mid = String((r && r[0]) || "").trim();
    if (!mid) continue; // blank line
    const idx = resolveMatchIdx(rows, mid);
    if (idx === -1) { skipped++; errors.push({ matchId: mid, reason: "match tidak ditemukan" }); continue; }
    if (tids.length && !tids.includes(rows[idx][0])) { skipped++; errors.push({ matchId: mid, reason: "bukan milik event ini" }); continue; }
    const row = rows[idx];
    while (row.length < 17) row.push("");
    const courtRaw = String(r[6] == null ? "" : r[6]).trim();
    const timeRaw = String(r[8] == null ? "" : r[8]).trim();
    const dateRaw = String(r[7] == null ? "" : r[7]).trim();
    let changed = false;
    if (courtRaw !== "") { const c = parseInt(courtRaw); const cv = isNaN(c) ? courtRaw : String(c); if (cv !== String(row[6])) { row[6] = cv; changed = true; } }
    if (timeRaw !== "") { const tv = normClock(timeRaw); if (!tv) errors.push({ matchId: mid, reason: `jam '${timeRaw}' tidak valid` }); else if (tv !== String(row[8])) { row[8] = tv; changed = true; } }
    if (dateRaw !== "") { const dv = normDate(dateRaw); if (dv === null) errors.push({ matchId: mid, reason: `tanggal '${dateRaw}' tidak valid (pakai YYYY-MM-DD)` }); else if (dv !== String(row[16])) { row[16] = dv; changed = true; } }
    if (changed) { row[15] = now; updated++; }
  }
  if (updated) {
    // Same order/count as read -> overwrite A:Q in place, dates stay bound to their match.
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2`, valueInputOption: "RAW",
      requestBody: { values: rows.map(padMatchRow) },
    });
  }
  return respond(200, { success: true, updated, skipped, errorCount: errors.length, errors: errors.slice(0, 50) });
}

// Manual BULK edit of match court/date/time straight from the app — the in-app
// replacement for the retired Google-Sheet round-trip. Body:
// { edits: [{ matchId, court, date, time }] }. Only rows belonging to this event
// are touched; a blank field leaves that cell unchanged. Same normalisation as
// the per-match editor (normClock / normDate), and only changed rows are written.
async function tSaveScheduleTimes(eventId, body) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const edits = body && Array.isArray(body.edits) ? body.edits : null;
  if (!edits) return respond(400, { error: "edits[] required" });

  const trRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const tids = (trRes.data.values || []).filter((x) => x[1] === eventId).map((x) => x[0]);

  const mRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const rows = mRes.data.values || [];
  const now = new Date().toISOString();
  let updated = 0, skipped = 0;
  const errors = [];
  const changedIdx = new Set();
  for (const ed of edits) {
    const mid = String((ed && ed.matchId) || "").trim();
    if (!mid) continue;
    const idx = resolveMatchIdx(rows, mid);
    if (idx === -1) { skipped++; errors.push({ matchId: mid, reason: "match tidak ditemukan" }); continue; }
    if (tids.length && !tids.includes(rows[idx][0])) { skipped++; errors.push({ matchId: mid, reason: "bukan milik event ini" }); continue; }
    const row = rows[idx];
    while (row.length < 17) row.push("");
    const courtRaw = ed.court == null ? "" : String(ed.court).trim();
    const timeRaw = ed.time == null ? "" : String(ed.time).trim();
    const dateRaw = ed.date == null ? "" : String(ed.date).trim();
    let changed = false;
    if (courtRaw !== "") { const c = parseInt(courtRaw); const cv = isNaN(c) ? courtRaw : String(c); if (cv !== String(row[6])) { row[6] = cv; changed = true; } }
    if (timeRaw !== "") { const tv = normClock(timeRaw); if (!tv) errors.push({ matchId: mid, reason: `jam '${timeRaw}' tidak valid` }); else if (tv !== String(row[8])) { row[8] = tv; changed = true; } }
    if (dateRaw !== "") { const dv = normDate(dateRaw); if (dv === null) errors.push({ matchId: mid, reason: `tanggal '${dateRaw}' tidak valid (YYYY-MM-DD)` }); else if (dv !== String(row[16])) { row[16] = dv; changed = true; } }
    if (changed) { row[15] = now; changedIdx.add(idx); updated++; }
  }
  for (const idx of changedIdx) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A${idx + 2}:Q${idx + 2}`,
      valueInputOption: "RAW", requestBody: { values: [padMatchRow(rows[idx])] },
    });
  }
  return respond(200, { success: true, updated, skipped, errorCount: errors.length, errors: errors.slice(0, 50) });
}

// =============================================================================
// BULK SCHEDULE IMPORT — buat kategori + peserta + grup + jadwal SEKALI KLIK
// dari sebuah "match list" grup (mis. hasil export Excel/Sheet). Setiap baris =
// satu pertandingan. Kolom (dipisah TAB, "|", atau 2+ spasi), dengan/atau tanpa
// baris header:
//   Time | Court | Group | Team A | Players A | Team B | Players B | [Date]
// Contoh:  10:00  1  Women's Group A  NJ  Nadya & Jenya  Team Denmark  Viktoria & Naja
// Pemain di satu tim dipisah "&", "/", "," atau "+". "Group" seperti
// "Women's Group A" → kategori "Women's Doubles", label grup "A".
// body: { text, level, format, date, preview }.
function bulkSplitCols(line) {
  let cols;
  if (line.includes("\t")) cols = line.split("\t");
  else if (line.includes("|")) cols = line.split("|");
  else cols = line.split(/\s{2,}/);
  return cols.map((c) => String(c == null ? "" : c).trim());
}
function bulkSplitPlayers(s) {
  const parts = String(s == null ? "" : s).split(/\s*[&/,+]\s*|\s*\n\s*|\s{2,}/).map((x) => x.trim()).filter(Boolean);
  return [parts[0] || "", parts[1] || ""];
}
// "Women's Group A" → { cat:"Women's Doubles", label:"A" }. Generic fallback:
// whole string is the category, label "A".
function bulkCatAndLabel(group) {
  const g = String(group == null ? "" : group).trim();
  let catName = g, label = "A";
  const m = g.match(/^(.*?)\bgroup\b\s*([A-Za-z0-9]+)\s*$/i);
  if (m) { catName = m[1].replace(/[-–—:·|]+\s*$/, "").trim(); label = m[2].toUpperCase(); }
  let cat;
  if (/women/i.test(catName)) cat = "Women's Doubles";
  else if (/\bmen\b|men'?s|mens/i.test(catName)) cat = "Men's Doubles";
  else cat = catName || "Open";
  return { cat, label };
}
function parseBulkScheduleText(text) {
  const lines = String(text == null ? "" : text).split(/\r?\n/).map((l) => l.replace(/\s+$/, "")).filter((l) => l.trim());
  const matches = [];
  const warnings = [];
  for (let li = 0; li < lines.length; li++) {
    const raw = lines[li];
    if (/^\s*#/.test(raw)) continue;                       // komentar / judul "### ..."
    const c = bulkSplitCols(raw);
    // Lewati baris header (kolom pertama bukan jam).
    const first = (c[0] || "").toLowerCase();
    if (/^(time|start|jam|waktu|mulai)$/.test(first)) continue;
    if (c.length < 7) { warnings.push(`Baris ${li + 1} dilewati (kolom < 7): "${raw.slice(0, 60)}"`); continue; }
    const time = normClock(c[0]);
    const court = parseInt(c[1]);
    const group = c[2];
    const teamA = c[3], playersA = bulkSplitPlayers(c[4]);
    const teamB = c[5], playersB = bulkSplitPlayers(c[6]);
    const dateRaw = c[7] || "";
    if (!time) { warnings.push(`Baris ${li + 1} dilewati (jam '${c[0]}' tidak valid)`); continue; }
    if (isNaN(court)) { warnings.push(`Baris ${li + 1} dilewati (court '${c[1]}' tidak valid)`); continue; }
    if (!group) { warnings.push(`Baris ${li + 1} dilewati (grup kosong)`); continue; }
    if (!teamA || !teamB) { warnings.push(`Baris ${li + 1} dilewati (nama tim kosong)`); continue; }
    const { cat, label } = bulkCatAndLabel(group);
    matches.push({ time, court, group, cat, label, teamA, playersA, teamB, playersB, date: dateRaw });
  }
  return { matches, warnings };
}
// Bangun struktur kategori→grup→tim + daftar match dari hasil parse.
function buildBulkPlan(parsed, opts) {
  opts = opts || {};
  const cats = new Map(); // catName -> { teams: Map(normTeam->{teamName,p1,p2,label}), labels:Set }
  const ensureCat = (cat) => { if (!cats.has(cat)) cats.set(cat, { teams: new Map(), labels: new Set() }); return cats.get(cat); };
  const teamKey = (name, p) => normName(name) || [normName(p[0]), normName(p[1])].sort().join("|");
  for (const m of parsed.matches) {
    const cd = ensureCat(m.cat); cd.labels.add(m.label);
    const ka = teamKey(m.teamA, m.playersA);
    if (ka && !cd.teams.has(ka)) cd.teams.set(ka, { teamName: m.teamA, p1: m.playersA[0], p2: m.playersA[1], label: m.label });
    const kb = teamKey(m.teamB, m.playersB);
    if (kb && !cd.teams.has(kb)) cd.teams.set(kb, { teamName: m.teamB, p1: m.playersB[0], p2: m.playersB[1], label: m.label });
  }
  return { cats, teamKey };
}
async function tBulkImport(eventId, body) {
  const b = body || {};
  const level = String(b.level || "open").toLowerCase().trim();
  const format = String(b.format || "SINGLE").toUpperCase().trim();
  const evDate = b.date ? (normDate(b.date) || "") : "";
  const sheets = getSheets();
  await ensureTabs(sheets);

  // Event harus ada.
  const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:B` });
  const evRow = (evRes.data.values || []).find((x) => x[0] === eventId);
  if (!evRow) return respond(404, { error: "Event tidak ditemukan" });
  const eventName = evRow[1] || eventId;

  const parsed = parseBulkScheduleText(b.text);
  if (!parsed.matches.length) return respond(400, { error: "Tidak ada match yang terbaca dari teks. Cek format kolom.", warnings: parsed.warnings.slice(0, 50) });
  const { cats, teamKey } = buildBulkPlan(parsed, {});
  const seedElo = levelToElo(level);

  // Ringkasan untuk preview dan hasil.
  const summary = [...cats.entries()].map(([cat, cd]) => {
    const byLabel = {};
    for (const t of cd.teams.values()) { (byLabel[t.label] = byLabel[t.label] || []).push(t.teamName); }
    return { category: cat, code: catCode(cat),
      groups: Object.keys(byLabel).sort().map((l) => ({ label: l, teams: byLabel[l].length })),
      teams: cd.teams.size };
  });
  const totalTeams = summary.reduce((a, s) => a + s.teams, 0);

  if (b.preview) {
    return respond(200, { preview: true, event: eventName, categories: summary,
      totalTeams, totalMatches: parsed.matches.length, warnings: parsed.warnings.slice(0, 50) });
  }

  const now = new Date().toISOString();
  // 1) Buat satu tournament (kategori) per catName.
  const catToTid = new Map();
  const tourRows = [];
  for (const [cat, cd] of cats.entries()) {
    const id = genId("TM");
    catToTid.set(cat, id);
    // groupSizeTarget = ukuran grup terbesar di kategori ini (grup ditulis manual,
    // jadi ini hanya nilai referensi yang masuk akal, bukan pemicu undian ulang).
    const perLabel = {};
    for (const t of cd.teams.values()) perLabel[t.label] = (perLabel[t.label] || 0) + 1;
    const maxGroup = Math.max(3, ...Object.values(perLabel));
    tourRows.push([id, eventId, catCode(cat), level, format, maxGroup, 2, "ACTIVE", String(b.adminUsername || ""), now]);
  }
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A:J`, valueInputOption: "USER_ENTERED",
    requestBody: { values: tourRows },
  });

  // 2) Entrants + 3) Groups. Bangun peta teamKey -> entrantId per kategori.
  const entrantRows = [];
  const groupRows = [];
  const entrantIdByCatTeam = new Map(); // `${cat}::${key}` -> entrantId
  for (const [cat, cd] of cats.entries()) {
    const tid = catToTid.get(cat);
    for (const [key, t] of cd.teams.entries()) {
      const eid = genId("EN");
      entrantIdByCatTeam.set(`${cat}::${key}`, eid);
      entrantRows.push([tid, eid, t.p1 || "", "", t.p2 || "", "", seedElo, "TRUE", "TRUE", now, t.teamName || ""]);
      groupRows.push([tid, catCode(cat), t.label, eid, t.p1 || "", t.p2 || "", seedElo, t.teamName || ""]);
    }
  }
  if (entrantRows.length) {
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A:K`, valueInputOption: "USER_ENTERED",
      requestBody: { values: entrantRows },
    });
  }
  // Tulis grup per kategori (rewriteGroups aman: kategori ini baru, tak ada baris lama).
  for (const [cat, tid] of catToTid.entries()) {
    await rewriteGroups(sheets, tid, groupRows.filter((r) => r[0] === tid));
  }

  // 4) Matches. Slot_Index = urutan waktu global (untuk pengurutan board),
  //    Round = urutan per grup dalam urutan waktu.
  const distinctTimes = [...new Set(parsed.matches.map((m) => m.time))].sort();
  const slotOf = new Map(distinctTimes.map((tm, i) => [tm, i]));
  const roundCounter = new Map(); // `${tid}::${label}` -> n
  const matchRows = [];
  let unresolved = 0;
  // Urutkan agar Round naik sesuai waktu lalu court.
  const ordered = parsed.matches.slice().sort((a, z) => (slotOf.get(a.time) - slotOf.get(z.time)) || (a.court - z.court));
  for (const m of ordered) {
    const tid = catToTid.get(m.cat);
    const ka = teamKey(m.teamA, m.playersA), kb = teamKey(m.teamB, m.playersB);
    const ea = entrantIdByCatTeam.get(`${m.cat}::${ka}`) || "";
    const eb = entrantIdByCatTeam.get(`${m.cat}::${kb}`) || "";
    if (!ea || !eb) { unresolved++; continue; }
    const rk = `${tid}::${m.label}`;
    const rn = (roundCounter.get(rk) || 0) + 1; roundCounter.set(rk, rn);
    const dateVal = (m.date ? (normDate(m.date) || "") : "") || evDate;
    matchRows.push([tid, genId("MT"), "GROUP", m.label, "", String(rn), String(m.court),
      slotOf.get(m.time), m.time, ea, eb, "", "", "", "SCHEDULED", now, dateVal]);
  }
  const allTids = [...catToTid.values()];
  await rewriteEventGroupMatches(sheets, allTids, matchRows);

  return respond(200, {
    success: true, event: eventName,
    categoriesCreated: summary.length, categories: summary,
    entrants: entrantRows.length, matches: matchRows.length, unresolved,
    warnings: parsed.warnings.slice(0, 50),
  });
}

async function tUpdateMatchMeta(body) {  const { matchId, court, time, date } = body || {};
  if (!matchId) return respond(400, { error: "matchId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` });
  const rows = r.data.values || [];
  const idx = resolveMatchIdx(rows, matchId, body.tournamentId);
  if (idx === -1) return respond(404, { error: "Match not found" });
  const row = rows[idx];
  while (row.length < 17) row.push("");
  if (court !== undefined && court !== null) row[6] = String(court);
  // normClock keeps the stored time as canonical "HH:MM" text.
  if (time !== undefined && time !== null) row[8] = normClock(time) || String(time);
  // A non-empty Scheduled_Date pins the match: mobile/TV use this exact time
  // instead of the auto-generated slot time. Stored verbatim as "YYYY-MM-DD".
  if (date !== undefined && date !== null) row[16] = String(date).trim();
  row[15] = new Date().toISOString();
  // RAW (not USER_ENTERED): keep date/time as literal text so Sheets never
  // re-parses "2026-07-13"/"09:00" into locale-formatted serials that fail to
  // round-trip back into the <input type=date|time> fields.
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A${idx + 2}:Q${idx + 2}`,
    valueInputOption: "RAW", requestBody: { values: [row] },
  });
  return respond(200, { success: true, court: row[6], time: row[8], date: row[16] });
}
async function tUpdatePlayoffScore(body) {
  const { matchId, scoreA, scoreB } = body;
  if (!matchId) return respond(400, { error: "matchId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const r = await withSheetsRetry(() => sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:Q` }));
  const rows = r.data.values || [];
  const _pidx = resolveMatchIdx(rows, matchId, body.tournamentId);
  const row = _pidx === -1 ? null : rows[_pidx];
  if (!row) return respond(404, { error: "Match not found" });
  if (row[2] !== "PLAYOFF") return respond(400, { error: "Bukan match playoff" });
  while (row.length < 16) row.push("");
  const tid = row[0], tier = row[4], roundRaw = row[5], mIdx = parseInt(row[7]) || 0, a = row[9], b = row[10];
  const sa = parseInt(scoreA), sb = parseInt(scoreB), numeric = !isNaN(sa) && !isNaN(sb);
  // A playoff match must have a winner to advance the bracket — reject draws
  // (clearing a score, i.e. non-numeric, stays allowed for corrections).
  if (numeric && sa === sb) return respond(400, { error: "Playoff tidak boleh seri — tentukan pemenang." });
  const prevWinner = row[13] || "";
  const nowIso = new Date().toISOString();
  row[11] = isNaN(sa) ? "" : sa; row[12] = isNaN(sb) ? "" : sb;
  const winner = numeric ? (sa > sb ? a : b) : "";
  const loser = winner ? (winner === a ? b : a) : "";
  row[13] = winner; row[14] = numeric ? "DONE" : "SCHEDULED"; row[15] = nowIso;

  const inTier = (x) => x[0] === tid && x[2] === "PLAYOFF" && x[4] === tier;
  const numRounds = Math.max(0, ...rows.filter((x) => inTier(x) && /^\d+$/.test(String(x[5]))).map((x) => parseInt(x[5])));
  const rnum = /^\d+$/.test(String(roundRaw)) ? parseInt(roundRaw) : null;
  // Persist ONLY the rows we touch, via batchUpdate (no whole-tab clear/rewrite —
  // that risked wiping every event's matches on a failed write and could clobber
  // concurrent saves). Keyed by row index so each row is written once.
  const changed = new Map();
  changed.set(_pidx, row);
  const blank = (m) => { m[11] = ""; m[12] = ""; m[13] = ""; m[14] = (m[9] && m[10]) ? "SCHEDULED" : (m[14] === "BYE" ? "BYE" : "SCHEDULED"); m[15] = nowIso; };
  // Cascade: only when this match's winner actually changes (incl. cleared) do we
  // disturb later rounds. Walk the new advancer up through EVERY downstream round —
  // each match we alter loses its now-stale result, which in turn clears whatever it
  // had fed further up. A score-only fix that keeps the same winner leaves the rest intact.
  if (rnum !== null && winner !== prevWinner) {
    let rr = rnum, ii = mIdx, adv = winner;
    while (rr < numRounds) {
      const pj = rows.findIndex((x) => inTier(x) && /^\d+$/.test(String(x[5])) && parseInt(x[5]) === rr + 1 && (parseInt(x[7]) || 0) === Math.floor(ii / 2));
      if (pj === -1) break;
      const p = rows[pj]; while (p.length < 16) p.push("");
      p[ii % 2 === 0 ? 9 : 10] = adv || ""; blank(p); changed.set(pj, p);
      adv = ""; ii = Math.floor(ii / 2); rr = rr + 1;
    }
    // Bronze is fed by the two semifinal losers.
    if (rnum === numRounds - 1) {
      const bi = rows.findIndex((x) => inTier(x) && String(x[5]) === "BRONZE");
      if (bi !== -1) { const bronze = rows[bi]; while (bronze.length < 16) bronze.push(""); bronze[mIdx === 0 ? 9 : 10] = loser || ""; blank(bronze); changed.set(bi, bronze); }
    }
  }
  const data = [...changed.entries()].map(([i, r]) => ({ range: `${TABS.t_matches}!A${i + 2}:Q${i + 2}`, values: [padMatchRow(r)] }));
  await withSheetsRetry(() => sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "RAW", data } }));
  // Best-of-3: store/clear the per-set game detail for this match (scoreA/scoreB hold
  // the set tally). A cascade that cleared downstream matches also clears their detail.
  if (body.setsDetail !== undefined) { try { await setSetting({ key: "sets_" + matchId, value: String(body.setsDetail || "") }); } catch (e) {} }
  return respond(200, { success: true, status: row[14], winner, cascaded: changed.size - 1 });
}
// Pure view-builder: given mapped PLAYOFF matches + a name(entrantId) fn -> brackets array.
function playoffBracketsView(all, nm, setsOf, pointsOf) {
  if (!all.length) return [];
  const sets = (mid) => (typeof setsOf === "function" ? (setsOf(mid) || "") : "");
  const pts = (mid) => (typeof pointsOf === "function" ? (pointsOf(mid) || null) : null);
  const tiers = [...new Set(all.map((m) => m.bracket))];
  return tiers.map((tier) => {
    const tm = all.filter((m) => m.bracket === tier);
    const numRounds = Math.max(0, ...tm.filter((m) => /^\d+$/.test(String(m.round))).map((m) => parseInt(m.round)));
    const nQual = tm.filter((m) => parseInt(m.round) === 1).reduce((n, m) => n + (m.entrantA ? 1 : 0) + (m.entrantB ? 1 : 0), 0);
    const view = (m) => ({ matchId: encMatchId(m.matchId, m._row), round: m.round, idx: m.slot, court: m.court, time: m.time, date: m.date || "", teamA: nm(m.entrantA), teamB: nm(m.entrantB), entrantA: m.entrantA, entrantB: m.entrantB, scoreA: m.scoreA, scoreB: m.scoreB, winner: m.winner, status: m.status, updatedAt: m.updatedAt || "", sets: sets(m.matchId), points: pts(m.matchId) });
    const rounds = [];
    for (let rr = 1; rr <= numRounds; rr++) rounds.push({ round: rr, matches: tm.filter((m) => parseInt(m.round) === rr).sort((a, b) => a.slot - b.slot).map(view) });
    const bronzeM = tm.find((m) => String(m.round) === "BRONZE");
    const final = tm.find((m) => parseInt(m.round) === numRounds && m.slot === 0);
    const loserOf = (m) => (m && m.winner ? (String(m.winner) === String(m.entrantA) ? m.entrantB : m.entrantA) : "");
    let champion = "", runnerUp = "", third = "";
    if (final && final.status === "DONE" && final.winner) { champion = nm(final.winner); runnerUp = nm(loserOf(final)); }
    if (bronzeM && bronzeM.status === "DONE" && bronzeM.winner) third = nm(bronzeM.winner);
    else if (!bronzeM) {
      const sfReal = tm.filter((m) => parseInt(m.round) === numRounds - 1 && m.entrantA && m.entrantB && m.status === "DONE");
      if (sfReal.length === 1) third = nm(loserOf(sfReal[0]));
    }
    return { tier, numRounds, nQual, rounds, bronze: bronzeM ? view(bronzeM) : null, podium: { champion, runnerUp, third } };
  });
}
async function tGetPlayoff(id) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const brP = await sheets.spreadsheets.values.batchGet({ spreadsheetId: SHEET_ID, ranges: [`${TABS.t_groups}!A2:G`, `${TABS.t_matches}!A2:Q`, `${TABS.t_tournaments}!A2:L`, `${TABS.players}!A2:D`, `${TABS.t_entrants}!A2:K`] });
  const vrP = brP.data.valueRanges || [];
  const grVals = (vrP[0] && vrP[0].values) || [], mVals = (vrP[1] && vrP[1].values) || [], tVals = (vrP[2] && vrP[2].values) || [];
  const dmap = buildDisplayMap((vrP[3] && vrP[3].values) || []);
  const enVals = (vrP[4] && vrP[4].values) || [];
  const names = {};
  const groupSize = {};
  // Names from the live entrant records first (so direct-knockout brackets, which have
  // no group rows, still resolve), then overridden by the group draw snapshot.
  for (const x of enVals) if (x[0] === id && x[1]) names[x[1]] = displayPair(dmap, x[2], x[4]);
  for (const x of grVals) if (x[0] === id) { names[x[3]] = displayPair(dmap, x[4], x[5]); groupSize[x[2]] = (groupSize[x[2]] || 0) + 1; }
  const nm = (eid) => (eid ? (names[eid] || eid) : "");
  // Group membership (entrant ids per label) for standings-based clinch math.
  const membersByLabel = new Map();
  for (const x of grVals) if (x[0] === id) { const l = x[2]; if (!membersByLabel.has(l)) membersByLabel.set(l, []); membersByLabel.get(l).push(x[3]); }
  const mapped = mVals.map((x, i) => ({ ...mapMatchRow(x), _row: i + 2 }));
  const all = mapped.filter((m) => m.tournamentId === id && m.stage === "PLAYOFF");
  const groupMatches = mapped.filter((m) => m.tournamentId === id && m.stage === "GROUP");
  const _sMap = await readRankModes(sheets);
  const _rankMode = rankModeFor(_sMap, id), _tieMode = tieModeFor(_sMap, id);
  const groupList = [...membersByLabel.entries()].sort((a, b) => a[0].localeCompare(b[0]))
    .map(([label, ids]) => ({ label, standings: computeGroupStandings(groupMatches.filter((m) => m.groupLabel === label), ids, _rankMode, _tieMode) }));
  // Projected bracket for previewing the knockout path before it is generated.
  const tRes = { data: { values: tVals } };
  const tRow = (tRes.data.values || []).find((x) => x[0] === id);
  const autoPlayoff = parseAutoPlan(tRow && tRow[11]);
  const groupsInfo = Object.keys(groupSize).sort().map((label) => ({ label, size: groupSize[label] }));
  const topOverall = (tRow && parseInt(tRow[10])) || 0;
  const projection = playoffProjectionFor(
    groupsInfo, (tRow && tRow[4]) || "SINGLE", (tRow && parseInt(tRow[6])) || 2, topOverall,
  );
  // Provisional qualification panel (top-N overall mode, while the group stage runs).
  const has = (v) => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
  const groupComplete = groupMatches.length > 0 && groupMatches.every((m) => has(m.scoreA) && has(m.scoreB));
  let qualifyPanel = null;
  if (!groupComplete) {
    if (topOverall >= 2) {
      const totalTeams = groupList.reduce((s, g) => s + g.standings.length, 0);
      qualifyPanel = buildQualifyPanel(groupList, groupMatches, Math.min(topOverall, totalTeams), nm, null, (tRow && parseInt(tRow[6])) || 2);
    } else {
      qualifyPanel = buildQualifyPanelPerGroup(groupList, groupMatches, (tRow && parseInt(tRow[6])) || 2, nm);
    }
  }
  const _setsOf = (mid) => _sMap["sets_" + mid] || "";
  return respond(200, { brackets: playoffBracketsView(all, nm, _setsOf), projection, topOverall, qualifyPanel, groupComplete, autoPlayoff, scoreMode: scoreModeFor(_sMap, id) });
}

// ==============================================================
// PUBLIC AGGREGATE (Phase 5: one call for mobile/TV, fixed 5 reads)
// ==============================================================
async function tPublicEvent(eventId, opts) {
  const sheets = getSheets();
  // Read-only path: skip ensureTabs (saves a metadata read; tabs already exist once an event is created).
  // One batchGet instead of 5 separate reads = 1 API request against the Sheets quota.
  const br = await sheets.spreadsheets.values.batchGet({
    spreadsheetId: SHEET_ID,
    ranges: [
      `${TABS.t_events}!A2:X`,
      `${TABS.t_tournaments}!A2:K`,
      `${TABS.t_groups}!A2:G`,
      `${TABS.t_matches}!A2:Q`,
      `${TABS.players}!A2:J`,
      `${TABS.t_entrants}!A2:K`,
    ],
  });
  const vr = br.data.valueRanges || [];
  const val = (i) => (vr[i] && vr[i].values) || [];
  const evRows = val(0), trRows = val(1), allGroups = val(2), mRows = val(3), plRows = val(4), enRows = val(5);
  // Spectator board is identical for everyone: cache mobile at the CDN (slight delay OK),
  // keep TV always fresh (?live=1 -> no-store).
  // Live polling is now edge-cacheable for a few seconds: concurrent viewers of
  // the same event share ONE cached response instead of each hitting Sheets. 8s is
  // well under the TV/mobile poll interval, so the board still feels live.
  const cc = (opts && opts.fresh)
    ? "no-store"
    : (opts && opts.live)
    ? "public, s-maxage=8, stale-while-revalidate=25"
    : "public, s-maxage=20, stale-while-revalidate=40";

  const evRow = evRows.find((x) => x[0] === eventId);
  if (!evRow) return respond(404, { error: "Event not found" }, { "Cache-Control": "no-store" });
  const event = { eventId: evRow[0], name: evRow[1], venue: evRow[2], date: evRow[3], startTime: evRow[4], numCourts: parseInt(evRow[5]) || 1, matchMinutes: parseInt(evRow[6]) || 15,
    slug: String(evRow[22] || "").trim() || eventSlugify(evRow[1]),   // frozen public URL slug (events col W)
    theme: parseTvTheme(evRow[8]),   // per-event TV LED color theme
    breaks: [0, 1, 2, 3].map((i) => ({ start: evRow[14 + i * 2] || "", end: evRow[15 + i * 2] || "" })).filter((b) => b.start || b.end),
    breakStart: evRow[14] || "", breakEnd: evRow[15] || "" };
  // Optional per-event court display names { "1":"Linea Court", ... } from the dedicated
  // Court_Names tab (col A = Event_ID, col B = JSON). Display-only; court numbers stay
  // the source of truth. Separate tolerant read: if the tab doesn't exist yet (no court
  // name ever saved), the get throws and we keep the empty default — never break the feed.
  // Court display names live on the event row (col K). evRow came from the batchGet A2:X.
  event.courtNames = cnParse(evRow[CN_IDX]);

  const players = {};
  for (const r of plRows) {
    const name = r[0] || ""; if (!name) continue;
    // gender (col E) exposed so the board can show a man/woman fallback icon when a
    // player has no photo. Additive field — does not change any existing contract.
    players[normName(name)] = { name, display: r[3] || name, photo: r[6] || "", gender: (r[4] || "M").toUpperCase() };
  }
  const rankModes = await readRankModes(sheets);
  const allMatches = mRows.map(mapMatchRow);
  const tournaments = trRows.filter((x) => x[1] === eventId);

  const categories = tournaments.map((t) => {
    const tid = t[0];
    const grRows = allGroups.filter((x) => x[0] === tid);
    // Names/seed/team from the LIVE entrant record (by entrantId) so edits in the
    // Players step show on the board without a re-draw; the group snapshot is the
    // fallback for entrants no longer present. Raw entrant text, no Display_Name alias.
    const liveById = {};
    for (const x of enRows) { if (x[0] === tid && x[1]) liveById[x[1]] = { player1: String(x[2] || "").trim(), player2: String(x[4] || "").trim(), seedElo: parseInt(x[6]) || 0, teamName: String(x[10] || "").trim() }; }
    const entrants = {}, members = new Map();
    // Seed from the live entrant records so names resolve even with NO group rows
    // (direct-knockout / "gugur langsung"). Group rows below still override with the
    // draw snapshot for group-based formats.
    for (const eid in liveById) entrants[eid] = liveById[eid];
    for (const x of grRows) {
      entrants[x[3]] = liveById[x[3]] || { player1: x[4] || "", player2: x[5] || "", seedElo: parseInt(x[6]) || 0, teamName: "" };
      const l = x[2]; if (!members.has(l)) members.set(l, []); members.get(l).push(x[3]);
    }
    const nm = (eid) => { const e = entrants[eid]; return e ? `${e.player1} + ${e.player2}` : (eid || ""); };
    const tMatches = allMatches.filter((m) => m.tournamentId === tid);
    const groupMatches = tMatches.filter((m) => m.stage === "GROUP");
    const rankMode = rankModeFor(rankModes, tid), tieMode = tieModeFor(rankModes, tid), scoreMode = scoreModeFor(rankModes, tid);
    const setsOf = (mid) => rankModes["sets_" + mid] || "";
    // Tennis mode: per-category rule config + live point-state blob per match (both
    // additive Settings keys). pointsOf is null for non-tennis / un-started matches.
    const tennisCfg = scoreMode === "tennis" ? parseTennisCfg(rankModes["tennis_" + tid]) : null;
    const pointsOf = (mid) => { const raw = rankModes["pts_" + mid]; if (!raw) return null; try { return JSON.parse(raw); } catch (e) { return null; } };
    const groups = [...members.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([label, ids]) => ({
      label,
      standings: computeGroupStandings(groupMatches.filter((m) => m.groupLabel === label), ids, rankMode, tieMode)
        .map((s) => ({ rank: s.rank, entrantId: s.entrantId, team: nm(s.entrantId), played: s.played, wins: s.wins, draws: s.draws, points: s.points, losses: s.losses, gd: s.gd, gf: s.gf, ga: s.ga, tieSize: s.tieSize || 0, tieBreak: s.tieBreak || "", h2h: s.h2h || "" })),
    }));
    const schedule = groupMatches.slice().sort((a, b) => a.slot - b.slot || a.court - b.court).map((m) => ({
      matchId: m.matchId, court: m.court, slot: m.slot, time: m.time, date: m.date || "", groupLabel: m.groupLabel,
      entrantA: m.entrantA, entrantB: m.entrantB, teamA: nm(m.entrantA), teamB: nm(m.entrantB),
      scoreA: m.scoreA, scoreB: m.scoreB, winner: m.winner, status: m.status, updatedAt: m.updatedAt || "", sets: setsOf(m.matchId),
      points: pointsOf(m.matchId),
    }));
    const playoff = playoffBracketsView(tMatches.filter((m) => m.stage === "PLAYOFF"), nm, setsOf, pointsOf);
    // Keep the public board as a nameless simulation until the group stage is
    // complete: real team names only appear once EVERY group match is scored, so
    // seeds are final. Until then, spectators see a placeholder projection.
    const hasScore = (v) => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
    // Group stage is "complete" once every group match is scored. A direct-knockout
    // ("gugur langsung") category has NO group matches — there it counts as complete the
    // moment a bracket exists, so the real bracket + team names show publicly instead of
    // staying stuck on an empty projection.
    const groupComplete = groupMatches.length > 0
      ? groupMatches.every((m) => hasScore(m.scoreA) && hasScore(m.scoreB))
      : playoff.length > 0;
    // Projection source: if a real bracket was already generated, mirror its size
    // and tiers (so e.g. an 8-team bracket previews as 8 seeds) instead of the
    // default per-group preview; otherwise preview from the saved plan.
    const planProjection = playoffProjectionFor(
      groups.map((g) => ({ label: g.label, size: g.standings.length })),
      t[4] || "SINGLE", parseInt(t[6]) || 2, parseInt(t[10]) || 0,
    );
    // While the group stage is still running, the board ALWAYS shows the structural
    // projection (Juara/Runner-up cross-seed derived from the group plan), never a
    // mirror of an already-generated real bracket. A bracket generated before every
    // group match is scored is seeded from PROVISIONAL standings; mirroring it placed
    // teams that have since slipped to rank 5/6 into the Upper bracket and relabelled
    // each slot by live rank, so the "Simulasi" view drifted into nonsense as more
    // group results came in. The structural projection stays correct regardless.
    // Real player names + the real bracket return once the group stage finishes
    // (groupComplete → playoffPublic), by which point seeds are final.
    const topOverall = parseInt(t[10]) || 0;
    const playoffProjection = planProjection;
    const playoffPublic = groupComplete ? playoff : [];
    // Provisional qualification panel while groups run: "N besar" overall when a
    // top-N plan is set, otherwise per-group (top advancersPerGroup of each group).
    let qualifyPanel = null;
    if (!groupComplete) {
      if (topOverall >= 2) {
        const totalTeams = groups.reduce((s, g) => s + g.standings.length, 0);
        qualifyPanel = buildQualifyPanel(groups, groupMatches, Math.min(topOverall, totalTeams), nm, rankMode, parseInt(t[6]) || 2);
      } else {
        qualifyPanel = buildQualifyPanelPerGroup(groups, groupMatches, parseInt(t[6]) || 2, nm);
      }
    }
    return {
      tournamentId: tid, category: t[2], level: t[3], format: t[4], status: t[7],
      advancersPerGroup: parseInt(t[6]) || 2, topOverall: parseInt(t[10]) || 0, rankMode, tieMode, scoreMode, tennisCfg, entrants, groups, schedule,
      playoff: playoffPublic, playoffProjection, groupComplete, qualifyPanel,
    };
  });
  // Sponsor logos. "Sponsors" tab:
  //   column A = TV reel logos (multiple, one per row)
  //   column B (first non-empty) = single static mobile banner (different image)
  //   column C = event scope (OPTIONAL). Empty => the row applies to EVERY event
  //     (global, backward compatible). Non-empty => the row shows ONLY on the event
  //     it names — matched against the event id, the event name, or its slug
  //     (case-insensitive). This lets a banner be pinned to one tournament instead
  //     of the whole platform.
  // Separate read wrapped in try/catch so a missing tab never breaks the board.
  let sponsors = [], mobileBanner = "";
  try {
    const sp = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: "Sponsors!A2:C" });
    const rows = sp.data.values || [];
    const slug = (s) => String(s || "").toLowerCase().trim().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "");
    const evKeys = new Set([String(eventId).toLowerCase().trim(), String(event.name || "").toLowerCase().trim(), slug(event.name)].filter(Boolean));
    // A row's scope matches this event when the scope cell equals the event id, name, or slug.
    const scopeMatches = (raw) => { const s = String(raw || "").trim(); return s && (evKeys.has(s.toLowerCase()) || evKeys.has(slug(s))); };
    const isGlobal = (r) => !String(r[2] || "").trim();
    // TV reel: global logos + this event's own logos; another event's scoped logo is skipped.
    sponsors = rows.filter((r) => isGlobal(r) || scopeMatches(r[2]))
      .map((r) => String(r[0] || "").trim()).filter((u) => /^https?:\/\//i.test(u));
    // Mobile banner (single slot): an event-specific banner wins; otherwise fall back to a global one.
    const bannerOf = (pred) => rows.filter(pred).map((r) => String(r[1] || "").trim()).find((u) => /^https?:\/\//i.test(u)) || "";
    mobileBanner = bannerOf((r) => scopeMatches(r[2])) || bannerOf(isGlobal);
  } catch (e) { /* no Sponsors tab */ }

  return respond(200, { event, categories, players, sponsors, mobileBanner }, { "Cache-Control": cc });
}

// ==============================================================
// TOURNAMENT HANDLERS (Phase 6: end-of-tournament ELO replay)
// ==============================================================
// ==== TREKKR ELO ENGINE — single source of truth ===========================
// Blok ini IDENTIK di trekkrgit/api/sheet.js dan turnamenpadel/api/sheet.js.
// Semua jalur yang menulis ELO_Log (PlayRank, turnamen, Ranked Event, import,
// submit satu match) menghitung lewat rmCalcElo di sini — jangan buat rumus
// lain, dan kalau mengubah blok ini ubah KEDUA repo sekaligus.
// - Rata-rata ELO tim, skala 400, bonus margin 1+min(|selisih skor|*0.04, 0.3).
// - Kalibrasi: pemain dengan < CALIB_MATCHES match karier memakai K=CALIB_K;
//   pemain mapan memakai rmKFactor(matchCount), diredam CALIB_DAMP x porsi lawan
//   yang masih kalibrasi. Kalau caller tidak mengirim p.calibrating, status
//   kalibrasi diturunkan dari p.matchCount (Σ menang+kalah dari ELO_Log).
const CALIB_MATCHES = 16;   // "calibrating" until this many career matches (= 2 sesi Liga)
const CALIB_K = 60;         // aggressive K during calibration (vs 40 normal early)
const CALIB_DAMP = 0.6;     // how much a settled player's K is dampened when the
                            // opposing team is unrated/calibrating (uncertain rating)
function rmKFactor(n) { return n < 10 ? 40 : n < 30 ? 32 : n < 60 ? 24 : 20; }
function rmIsCalibrating(p) {
  if (!p) return false;
  return p.calibrating != null ? !!p.calibrating : ((p.matchCount || 0) < CALIB_MATCHES);
}
function rmEffectiveK(p) { return rmIsCalibrating(p) ? CALIB_K : rmKFactor((p && p.matchCount) || 0); }
function rmCalcElo(p1t1, p2t1, p1t2, p2t2, s1, s2) {
  const t1a = (p1t1.elo + p2t1.elo) / 2, t2a = (p1t2.elo + p2t2.elo) / 2;
  const t1r = s1 > s2 ? 1 : s1 < s2 ? 0 : .5, t2r = 1 - t1r;
  const margin = 1 + Math.min(Math.abs(s1 - s2) * .04, .3);
  const exp1 = 1 / (1 + Math.pow(10, (t2a - t1a) / 400)), exp2 = 1 - exp1;
  // Reliability damping: a result against calibrating opponents (whose rating is
  // still uncertain) carries less information, so a SETTLED player's rating moves
  // less against them — calibrating players keep their full (fast) K so they still
  // converge quickly. oppFrac = share of the OPPOSING team that is calibrating.
  const cal = (p) => (rmIsCalibrating(p) ? 1 : 0);
  const oppFracT1 = (cal(p1t2) + cal(p2t2)) / 2; // team 1 faces team 2
  const oppFracT2 = (cal(p1t1) + cal(p2t1)) / 2; // team 2 faces team 1
  const upd = (p, r, e, oppFrac) => {
    let k = rmEffectiveK(p) * margin;
    if (!rmIsCalibrating(p)) k *= (1 - CALIB_DAMP * oppFrac);
    return { name: p.name, newElo: p.elo + Math.round(k * (r - e)), delta: Math.round(k * (r - e)), w: r === 1 ? 1 : 0, l: r === 0 ? 1 : 0 };
  };
  return [upd(p1t1, t1r, exp1, oppFracT1), upd(p2t1, t1r, exp1, oppFracT1), upd(p1t2, t2r, exp2, oppFracT2), upd(p2t2, t2r, exp2, oppFracT2)];
}
// ==== END TREKKR ELO ENGINE ================================================
// Write a tournament's completed matches into its venue match-log tab so player
// passports show match history + best-performing-partner (both derived from venue
// matches). Registers the venue + creates the tab if missing. Idempotent: rows are
// tagged by sourceTag, and a re-run replaces only this tournament's prior rows.
async function writeTournamentVenueRows(sheets, venueName, rows, sourceTag, opts = {}) {
  if (!venueName || !rows || !rows.length) return;
  const now = new Date().toISOString();
  // 1) register the venue if it isn't listed (so the passport iterates it).
  //    Skipped for a fallback pseudo-venue (event name, register:false): the
  //    passport also reads orphan venue tabs, so history still shows without
  //    adding the event to the public Venues directory.
  if (opts.register !== false) try {
    const vr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.venues}!A2:A` });
    const have = (vr.data.values || []).some((r) => (r[0] || "").trim().toLowerCase() === venueName.trim().toLowerCase());
    if (!have) {
      await sheets.spreadsheets.values.append({
        spreadsheetId: SHEET_ID, range: `${TABS.venues}!A:I`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [[venueName, "Tournament", "", "", "", "", "", now, ""]] },
      });
    }
  } catch (e) { console.error("venue register:", e); }
  // 2) ensure the venue tab exists with the standard header
  const tab = venueTabName(venueName);
  try {
    const ss = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
    const exists = ss.data.sheets.some((s) => s.properties.title === tab);
    if (!exists) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: tab } } }] },
      });
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${tab}!A1:M1`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [["Week", "Date", "P1_Team1", "P2_Team1", "P1_Team2", "P2_Team2", "Score_T1", "Score_T2", "P1_Team1_Gender", "P2_Team1_Gender", "P1_Team2_Gender", "P2_Team2_Gender", "Source_URL"]] },
      });
    }
  } catch (e) { console.error("venue tab create:", e); }
  // 3) replace only this tournament's prior rows (idempotent), keep everything else.
  //    Read/clear the full 13-col range; the source tag is col M (index 12) in the
  //    new layout, but tolerate legacy rows that tagged it in col J (index 9).
  try {
    let existing = [];
    try { const er = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!A2:M` }); existing = er.data.values || []; } catch (e) {}
    const kept = existing.filter((r) => (r[12] || "") !== sourceTag && (r[9] || "") !== sourceTag);
    const final = kept.concat(rows);
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${tab}!A2:M` });
    if (final.length) {
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${tab}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: final },
      });
    }
  } catch (e) { console.error("venue rows write:", e); }
}

// Archive + purge a finished tournament event. Copies the event's rows to
// Tournament_Archive, then removes them from the operational tabs ONLY.
// ELO_Log, Players and Sessions are left intact (ratings + the SES_TRN marker),
// so rankings and re-finalize protection are preserved. Destructive → requires
// { confirm:true }; refuses unless ELO was finalized (Sessions has SES_TRN_<id>),
// unless { force:true } is passed.
async function tArchiveEvent(eventId, body) {
  if (!eventId) return respond(400, { error: "eventId required" });
  if (!body || body.confirm !== true) {
    return respond(400, { error: "Destructive action. Send { confirm:true } to proceed." });
  }
  const sheets = getSheets();
  await ensureTabs(sheets);

  const [evR, trR, seR] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:V` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A2:A` }),
  ]);
  const evRows = evR.data.values || [];
  const evRow = evRows.find((x) => x[0] === eventId);
  if (!evRow) return respond(404, { error: "Event not found" });
  const eventName = evRow[1] || "";

  const eloDone = (seR.data.values || []).some((r) => r[0] === "SES_TRN_" + eventId);
  if (!eloDone && !body.force) {
    return respond(409, {
      error: "ELO for this event has not been finalized yet. Finalize ELO first, or send { confirm:true, force:true } to archive anyway.",
      eloFinalized: false,
    });
  }

  const trRows = trR.data.values || [];
  const tids = trRows.filter((x) => x[1] === eventId).map((x) => x[0]);
  const tidSet = new Set(tids);

  // Each target: [tab, range, keepPredicate]
  const targets = [
    { tab: TABS.t_events,      range: "A2:V", keep: (x) => x[0] !== eventId },
    { tab: TABS.t_tournaments, range: "A2:J", keep: (x) => x[1] !== eventId },
    { tab: TABS.t_entrants,    range: "A2:K", keep: (x) => !tidSet.has(x[0]) },
    { tab: TABS.t_groups,      range: "A2:H", keep: (x) => !tidSet.has(x[0]) },
    { tab: TABS.t_matches,     range: "A2:Q", keep: (x) => !tidSet.has(x[0]) },
  ];

  // Phase 1 — read + split, and collect archive rows.
  const now = new Date().toISOString();
  const plans = [];
  const archiveRows = [];
  for (const t of targets) {
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${t.tab}!${t.range}` });
    const rows = r.data.values || [];
    const keep = [], removed = [];
    for (const x of rows) (t.keep(x) ? keep : removed).push(x);
    plans.push({ t, keep, removedCount: removed.length });
    for (const x of removed) archiveRows.push([now, eventId, t.tab, JSON.stringify(x)]);
  }

  const totalRemoved = plans.reduce((a, p) => a + p.removedCount, 0);
  if (totalRemoved === 0) {
    return respond(200, { success: true, eventId, eventName, alreadyArchived: true, removed: {}, message: "No operational rows found for this event — nothing to archive." });
  }

  // Phase 2 — write archive FIRST (so nothing is deleted before it is safely copied).
  await ensureTabWithHeader(sheets, TABS.t_archive, T_ARCHIVE_HEADER);
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A:D`, valueInputOption: "RAW",
    requestBody: { values: archiveRows },
  });

  // Phase 3 — rewrite each operational tab keeping the header (row 1) and non-event rows.
  const removedByTab = {};
  for (const p of plans) {
    if (p.removedCount === 0) { removedByTab[p.t.tab] = 0; continue; }
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${p.t.tab}!${p.t.range}` });
    if (p.keep.length) {
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${p.t.tab}!A2`, valueInputOption: "RAW", requestBody: { values: p.keep },
      });
    }
    removedByTab[p.t.tab] = p.removedCount;
  }

  return respond(200, {
    success: true, eventId, eventName, eloFinalized: eloDone,
    archivedTo: TABS.t_archive, archivedRows: archiveRows.length, removed: removedByTab,
    note: "ELO_Log, Players and Sessions were left intact. Registration tabs (RegForms/Registrations) and Form_Responses were not touched.",
  });
}

// PERMANENT delete of an event "yang tidak jadi" — removes the event row, ALL its
// categories (+entrants/groups/matches/draws/achievements), AND its registration
// form + every registration. A safety copy of every removed row is written to
// Tournament_Archive first (so a superadmin can recover from the backup if needed),
// but the event, its categories and its form disappear from the app entirely.
// Superadmin-only (gated in the route). Requires { confirm:true } AND
// { confirmName } matching the event name exactly, to prevent deleting the wrong one.
// ELO_Log / Players / Sessions are left intact (ratings never corrupted).
async function tDeleteEvent(eventId, body) {
  if (!eventId) return respond(400, { error: "eventId required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:V` });
  const evRows = evR.data.values || [];
  const evRow = evRows.find((x) => x[0] === eventId);
  if (!evRow) return respond(404, { error: "Event tidak ditemukan." });
  const eventName = evRow[1] || "";
  if (!body || body.confirm !== true) {
    return respond(400, { error: "Aksi destruktif. Kirim { confirm:true }.", eventName });
  }
  // Typed-name guard: the client must echo the exact event name.
  if (String(body.confirmName || "").trim() !== String(eventName).trim()) {
    return respond(400, { error: `Nama konfirmasi tidak cocok. Ketik persis: "${eventName}".`, eventName });
  }

  const trR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:L` });
  const tids = (trR.data.values || []).filter((x) => x[1] === eventId).map((x) => x[0]);
  const tidSet = new Set(tids);
  const formId = regFormIdForEvent(eventId);
  const slug = String(evRow[22] || "").trim() || eventSlugify(eventName);
  const lastSeg = (u) => { const s = String(u || "").trim().replace(/[/?#].*$/, ""); const m = s.split("/").filter(Boolean); return (m[m.length - 1] || s).toLowerCase(); };

  // [tab, range, keepPredicate]
  const targets = [
    { tab: TABS.t_events,      range: "A2:V", keep: (x) => x[0] !== eventId },
    { tab: TABS.t_tournaments, range: "A2:L", keep: (x) => x[1] !== eventId },
    { tab: TABS.t_entrants,    range: "A2:K", keep: (x) => !tidSet.has(x[0]) },
    { tab: TABS.t_groups,      range: "A2:H", keep: (x) => !tidSet.has(x[0]) },
    { tab: TABS.t_matches,     range: "A2:Q", keep: (x) => !tidSet.has(x[0]) },
    { tab: TABS.draw_results,  range: "A2:Q", keep: (x) => !tidSet.has(x[2]) },
    { tab: TABS.draw_log,      range: "A2:H", keep: (x) => !tidSet.has(x[2]) },
    { tab: TABS.achievements,  range: "A2:K", keep: (x) => !tidSet.has(x[6]) },
    { tab: TABS.reg_forms,     range: "A2:G", keep: (x) => x[0] !== formId },
    { tab: TABS.registrations, range: "A2:K", keep: (x) => x[1] !== formId },
    { tab: TABS.upcoming,      range: "A2:G", keep: (x) => !(slug && lastSeg(x[5]) === slug.toLowerCase()) },
    { tab: COMPETITIONS_TAB,   range: "A2:G", keep: (x) => x[2] !== eventId },
  ];

  const now = new Date().toISOString();
  const plans = [];
  const archiveRows = [];
  for (const t of targets) {
    let rows = [];
    try { const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${t.tab}!${t.range}` }); rows = r.data.values || []; }
    catch (e) { plans.push({ t, keep: [], removedCount: 0, missing: true }); continue; }
    const keep = [], removed = [];
    for (const x of rows) (t.keep(x) ? keep : removed).push(x);
    plans.push({ t, keep, removedCount: removed.length });
    for (const x of removed) archiveRows.push([now, eventId, t.tab, JSON.stringify(x)]);
  }
  const totalRemoved = plans.reduce((a, p) => a + p.removedCount, 0);

  // Safety backup FIRST, then purge.
  if (archiveRows.length) {
    await ensureTabWithHeader(sheets, TABS.t_archive, T_ARCHIVE_HEADER);
    await sheets.spreadsheets.values.append({
      spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A:D`, valueInputOption: "RAW",
      requestBody: { values: archiveRows },
    });
  }
  const removedByTab = {};
  for (const p of plans) {
    if (p.missing || p.removedCount === 0) { if (!p.missing) removedByTab[p.t.tab] = 0; continue; }
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${p.t.tab}!${p.t.range}` });
    if (p.keep.length) {
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID, range: `${p.t.tab}!A2`, valueInputOption: "RAW", requestBody: { values: p.keep },
      });
    }
    removedByTab[p.t.tab] = p.removedCount;
  }

  return respond(200, {
    success: true, eventId, eventName, categoriesDeleted: tids.length,
    archivedTo: TABS.t_archive, backupRows: archiveRows.length, totalRemoved, removed: removedByTab,
    note: "Event, kategori, form pendaftaran & registrasi dihapus. ELO_Log/Players/Sessions tidak disentuh. Salinan cadangan tersimpan di Tournament_Archive.",
  });
}

// Register (or update) this event as a public tournament on venue.trekkr.online.
// Writes one row into the shared `Competitions` tab that the venue site reads.
// Source_Venue = the engine Event_ID (starts with "EV_"), so the venue page
// builds the podium from the engine — and, after archiving, from Tournament_Archive.
// Tab name + column order MUST match trekkr's COMPETITIONS_HEADER exactly.
const COMPETITIONS_TAB = "Competitions";
const COMPETITIONS_HEADER = ["Slug", "Type", "Source_Venue", "Name", "Location", "Logo_URL", "Status", "Event_Date"];
function compSlug(name) { return String(name || "").toLowerCase().replace(/[^a-z0-9]+/g, ""); }

// Recover an event's Tournament_Events row from the Tournament_Archive backup
// (stored as JSON per row) when the event has already been archived/cleared.
async function findArchivedEventRow(sheets, eventId) {
  const res = await sheets.spreadsheets.values
    .get({ spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A2:D` })
    .catch(() => ({ data: { values: [] } }));
  for (const r of (res.data.values || [])) {
    if (r[1] !== eventId || r[2] !== TABS.t_events) continue; // col B=Event_ID, col C=Source_Tab
    try { const row = JSON.parse(r[3]); if (Array.isArray(row)) return row; } catch (e) { /* skip */ }
  }
  return null;
}

// List distinct archived events (from their Tournament_Events rows) so the
// engine UI can publish a tournament to the venue even after it's archived.
async function tListArchivedEvents() {
  const sheets = getSheets();
  const res = await sheets.spreadsheets.values
    .get({ spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A2:D` })
    .catch(() => ({ data: { values: [] } }));
  const seen = {};
  const events = [];
  for (const r of (res.data.values || [])) {
    if (r[2] !== TABS.t_events) continue;
    const eventId = r[1];
    if (!eventId || seen[eventId]) continue;
    let row; try { row = JSON.parse(r[3]); } catch (e) { continue; }
    if (!Array.isArray(row)) continue;
    seen[eventId] = true;
    events.push({ eventId, name: row[1] || eventId, venue: row[2] || "", date: row[3] || "", archivedAt: r[0] || "" });
  }
  events.sort((a, b) => String(b.archivedAt).localeCompare(String(a.archivedAt)));
  return respond(200, { events });
}

async function tPublishVenue(eventId, body) {
  if (!eventId) return respond(400, { error: "eventId required" });
  const b = body || {};
  const sheets = getSheets();
  await ensureTabs(sheets);
  const evR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:V` });
  // Fall back to Tournament_Archive when the live event row is gone (archived).
  let evRow = (evR.data.values || []).find((x) => x[0] === eventId);
  if (!evRow) evRow = await findArchivedEventRow(sheets, eventId);
  if (!evRow) return respond(404, { error: "Event tidak ditemukan (live maupun arsip)." });

  const name = (b.name != null && String(b.name).trim()) || (evRow[1] || "").trim() || eventId;
  const location = (b.location != null ? String(b.location) : (evRow[2] || "")).trim();
  const status = String(b.status || "").trim();
  const logoUrl = String(b.logoUrl || "").trim();
  // Event play date (Tournament_Events col D). Stored so trekkr can order
  // competitions by when they actually happened, not by record-insertion order.
  const eventDate = (b.date != null ? String(b.date) : (evRow[3] || "")).trim();
  const slug = (b.slug ? compSlug(b.slug) : compSlug(name)) || compSlug(eventId);
  if (!slug) return respond(400, { error: "Tidak bisa membuat slug dari nama event." });

  await ensureTabWithHeader(sheets, COMPETITIONS_TAB, COMPETITIONS_HEADER);
  const cr = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${COMPETITIONS_TAB}!A2:H` }).catch(() => ({ data: { values: [] } }));
  const rows = cr.data.values || [];
  const idx = rows.findIndex((x) => String(x[0] || "").trim().toLowerCase() === slug.toLowerCase());
  const row = [slug, "tournament", eventId, name, location, logoUrl, status, eventDate];
  if (idx >= 0) {
    // Idempotent: refresh the existing competition row (keep the same slug/URL).
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${COMPETITIONS_TAB}!A${idx + 2}:H${idx + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [row] } });
  } else {
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${COMPETITIONS_TAB}!A:H`, valueInputOption: "USER_ENTERED", requestBody: { values: [row] } });
  }
  return respond(200, { success: true, slug, name, updated: idx >= 0, url: "https://venue.trekkr.online/tournament/" + slug });
}

// ==============================================================
// MEXICANO (fixed-partner) — live session store: organizer + per-court
// referee scorer + TV standings, synced through a single Mexicano tab.
// One row per session: [Mexicano_ID, Slug, Data_JSON, Updated_At].
// data = { name, raceTo, courts, startTime, teams:[{name,p1,p2,eloSum}],
//          rounds:[{ courts:[{a,b,sa,sb}], byes:[] }], cur }
// ==============================================================
async function mexEnsureTab(sheets) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  if (existing.includes(TABS.mexicano)) return;
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: TABS.mexicano } } }] } });
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.mexicano}!A1`, valueInputOption: "RAW", requestBody: { values: [MEX_HEADER] } });
}
// Find a session row by id OR slug (case-insensitive). Returns { rowIndex, id, slug, data }.
async function mexFind(sheets, key) {
  await mexEnsureTab(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.mexicano}!A2:D` }).catch(() => ({ data: { values: [] } }));
  const rows = res.data.values || [];
  const k = String(key || "").trim().toLowerCase();
  const idx = rows.findIndex((x) => String(x[0] || "").toLowerCase() === k || String(x[1] || "").toLowerCase() === k);
  if (idx === -1) return null;
  let data = {}; try { data = JSON.parse(rows[idx][2] || "{}"); } catch (e) { data = {}; }
  return { rowIndex: idx + 2, id: rows[idx][0], slug: rows[idx][1], data };
}
async function mexWrite(sheets, rowIndex, id, slug, data) {
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `${TABS.mexicano}!A${rowIndex}:D${rowIndex}`,
    valueInputOption: "RAW", requestBody: { values: [[id, slug, JSON.stringify(data), now]] },
  });
  return now;
}
// --- ported generation (kept identical to the mexicano.html client logic) ---
function mexStandings(data) {
  const teams = data.teams || [];
  // Accumulate for all teams (index-safe), then drop withdrawn ("batal main") teams
  // from the ranking — their past matches still counted for their opponents.
  const st = teams.map((t, i) => ({ i, name: t.name, elo: t.eloSum, games: 0, diff: 0, played: 0, byes: 0, withdrawn: !!t.withdrawn }));
  (data.rounds || []).forEach((rd) => {
    (rd.courts || []).forEach((c) => {
      if (c.sa == null || c.sb == null) return;
      st[c.a].games += c.sa; st[c.a].diff += (c.sa - c.sb); st[c.a].played++;
      st[c.b].games += c.sb; st[c.b].diff += (c.sb - c.sa); st[c.b].played++;
    });
    (rd.byes || []).forEach((b) => { st[b].byes++; });
  });
  return st.filter((s) => !s.withdrawn)
    .sort((x, y) => (y.games - x.games) || (y.diff - x.diff) || String(x.name).localeCompare(String(y.name)));
}
function mexGenRound(data) {
  const teams = data.teams || [];
  const active = teams.map((t, i) => i).filter((i) => !teams[i].withdrawn); // exclude withdrawn
  const n = active.length, courts = Math.floor(n / 2), byeCount = n - courts * 2;
  let order;
  if (!(data.rounds || []).length) {
    order = active.map((i) => ({ i, e: teams[i].eloSum, r: Math.random() })).sort((a, b) => b.e - a.e || a.r - b.r).map((x) => x.i);
  } else {
    order = mexStandings(data).map((s) => s.i);
  }
  const pos = {}; order.forEach((id, idx) => { pos[id] = idx; });
  const byeCnt = {}; active.forEach((i) => { byeCnt[i] = 0; });
  (data.rounds || []).forEach((rd) => (rd.byes || []).forEach((b) => { if (byeCnt[b] != null) byeCnt[b]++; }));
  const cand = order.slice().sort((a, b) => (byeCnt[a] - byeCnt[b]) || (pos[b] - pos[a]));
  const byes = cand.slice(0, byeCount);
  const byeSet = {}; byes.forEach((b) => { byeSet[b] = 1; });
  const playing = order.filter((i) => !byeSet[i]);
  const crts = [];
  for (let c = 0; c < courts; c++) crts.push({ a: playing[2 * c], b: playing[2 * c + 1], sa: null, sb: null });
  data.rounds = data.rounds || [];
  data.rounds.push({ courts: crts, byes });
  data.cur = data.rounds.length - 1;
}
function mexCourtDone(c, raceTo) { return c.sa != null && c.sb != null && (c.sa === raceTo || c.sb === raceTo) && c.sa !== c.sb; }
function mexSanitizeTeams(rawTeams) {
  return (Array.isArray(rawTeams) ? rawTeams : []).map((t) => {
    const p1 = (t && t.p1) || {}, p2 = (t && t.p2) || {};
    const e1 = p1.elo == null ? null : (parseInt(p1.elo, 10) || null);
    const e2 = p2.elo == null ? null : (parseInt(p2.elo, 10) || null);
    const n1 = String(p1.name || "").trim(), n2 = String(p2.name || "").trim();
    return { name: String(t.name || (n1 + " & " + n2)).trim(), p1: { name: n1, elo: e1 }, p2: { name: n2, elo: e2 },
      eloSum: (e1 == null ? 1350 : e1) + (e2 == null ? 1350 : e2) };
  }).filter((t) => t.p1.name && t.p2.name);
}
async function mexCreate(body) {
  const b = body || {};
  const teams = mexSanitizeTeams(b.teams);
  if (teams.length < 2) return respond(400, { error: "Minimal 2 tim." });
  const raceTo = (parseInt(b.raceTo, 10) === 3) ? 3 : 4;
  const data = {
    name: String(b.name || "Mexicano").trim() || "Mexicano",
    raceTo,
    courts: Math.max(1, parseInt(b.courts, 10) || Math.floor(teams.length / 2) || 1),
    startTime: normClock(b.startTime) || "",
    teams, rounds: [], cur: 0,
  };
  mexGenRound(data); // round 1 (ELO seeded)
  const sheets = getSheets();
  await mexEnsureTab(sheets);
  const id = genId("MX");
  const base = compSlug(data.name).slice(0, 24) || "mexicano";
  const slug = base + "-" + id.slice(-4).toLowerCase();
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `${TABS.mexicano}!A:D`, valueInputOption: "RAW",
    requestBody: { values: [[id, slug, JSON.stringify(data), new Date().toISOString()]] },
  });
  return respond(200, { success: true, id, slug, data });
}
async function mexGet(key) {
  const sheets = getSheets();
  const s = await mexFind(sheets, key);
  if (!s) return respond(404, { error: "Sesi Mexicano tidak ditemukan" });
  return respond(200, { id: s.id, slug: s.slug, data: s.data }, { "Cache-Control": "no-store" });
}
async function mexSetScore(key, body) {
  const b = body || {};
  const sheets = getSheets();
  const s = await mexFind(sheets, key);
  if (!s) return respond(404, { error: "Sesi tidak ditemukan" });
  const data = s.data;
  const ri = parseInt(b.round, 10), ci = parseInt(b.court, 10);
  const rd = (data.rounds || [])[ri];
  if (!rd || !rd.courts[ci]) return respond(400, { error: "Court/ronde tidak valid" });
  const clamp = (v) => { v = parseInt(v, 10); if (isNaN(v)) return null; if (v < 0) v = 0; if (v > data.raceTo) v = data.raceTo; return v; };
  rd.courts[ci].sa = clamp(b.sa);
  rd.courts[ci].sb = clamp(b.sb);
  await mexWrite(sheets, s.rowIndex, s.id, s.slug, data);
  return respond(200, { success: true, data });
}
// Rename a team's players and/or its team name. Names are display-only — team
// indices, pairings, scores and standings are untouched.
async function mexSetTeam(key, body) {
  const b = body || {};
  const sheets = getSheets();
  const s = await mexFind(sheets, key);
  if (!s) return respond(404, { error: "Sesi tidak ditemukan" });
  const data = s.data;
  const ti = parseInt(b.team, 10);
  const t = (data.teams || [])[ti];
  if (!t) return respond(400, { error: "Tim tidak valid" });
  if (b.p1Name != null) { const v = String(b.p1Name).trim(); if (v) t.p1.name = v; }
  if (b.p2Name != null) { const v = String(b.p2Name).trim(); if (v) t.p2.name = v; }
  if (b.name != null) { const v = String(b.name).trim(); t.name = v || (t.p1.name + " & " + t.p2.name); }
  if (b.withdrawn != null) t.withdrawn = !!b.withdrawn; // "batal main" — excluded from future rounds & standings
  await mexWrite(sheets, s.rowIndex, s.id, s.slug, data);
  return respond(200, { success: true, data });
}
// Edit live session settings — number of courts, start time, name, race-to.
// Courts only affect court numbering + how many referee links; pairings/scores
// are untouched.
async function mexSetConfig(key, body) {
  const b = body || {};
  const sheets = getSheets();
  const s = await mexFind(sheets, key);
  if (!s) return respond(404, { error: "Sesi tidak ditemukan" });
  const data = s.data;
  if (b.courts != null) data.courts = Math.max(1, parseInt(b.courts, 10) || data.courts || 1);
  if (b.startTime != null) data.startTime = normClock(b.startTime) || "";
  if (b.name != null) { const v = String(b.name).trim(); if (v) data.name = v; }
  if (b.raceTo != null) { const r = parseInt(b.raceTo, 10); if (r === 3 || r === 4) data.raceTo = r; }
  await mexWrite(sheets, s.rowIndex, s.id, s.slug, data);
  return respond(200, { success: true, data });
}
async function mexNextRound(key) {
  const sheets = getSheets();
  const s = await mexFind(sheets, key);
  if (!s) return respond(404, { error: "Sesi tidak ditemukan" });
  const data = s.data;
  const cur = (data.rounds || [])[data.cur];
  if (!cur) return respond(400, { error: "Ronde tidak ada" });
  const complete = (cur.courts || []).every((c) => mexCourtDone(c, data.raceTo));
  if (!complete) return respond(409, { error: "Lengkapi semua skor court dulu (harus ada yang mencapai " + data.raceTo + ")." });
  // Only generate the next round once (idempotent if the current round is already the last).
  if (data.cur === data.rounds.length - 1) mexGenRound(data);
  await mexWrite(sheets, s.rowIndex, s.id, s.slug, data);
  return respond(200, { success: true, data });
}

// ==============================================================
// PLAYER ACHIEVEMENTS (podium + round reached → passport)
// Additive only: never touches ELO calculation or existing contracts.
// ==============================================================
function achCatLabel(code){ const k=String(code||"").trim().toUpperCase(); return {MD:"Men's Doubles",WD:"Women's Doubles",MIXED:"Mixed Doubles",XD:"Mixed Doubles"}[k]||String(code||""); }
function achLevelLabel(l){ const k=String(l||"").toLowerCase().trim().replace(/\s+/g,"_");
  const M={open:"Open",beginner:"Beginner",upper_beginner:"Upper Beginner",lower_bronze:"Lower Bronze",bronze:"Bronze",upper_bronze:"Upper Bronze",silver:"Silver",gold:"Gold",platinum:"Platinum"};
  if(M[k]) return M[k]; if(/^\d+$/.test(String(l||"").trim())) return ""; return String(l||""); }
function achStageOf(p){ return {"Juara 1":"Champion","Juara 2":"Runner-up","Juara 3":"3rd Place","Peringkat 4":"4th Place","Semifinalis":"Semifinal","Perempatfinalis":"Quarterfinal"}[p]||p; }
// Compute achievement rows for one event from its Tournaments / Tournament_Groups
// rows and its mapped matches (GROUP+PLAYOFF, DONE). Returns rows for TABS.achievements.
function computeEventAchievements(eventId, eventName, eventDate, trRows, grRows, matches){
  const now = new Date().toISOString();
  const tids = (trRows||[]).filter(t => t[1] === eventId).map(t => t[0]);
  if (!tids.length) return [];
  const catByTid = {}, lvlByTid = {};
  for (const t of (trRows||[])) if (t[1] === eventId) { catByTid[t[0]] = String(t[2]||""); lvlByTid[t[0]] = String(t[3]||""); }
  const entMap = {};
  for (const x of (grRows||[])) if (tids.includes(x[0])) entMap[x[3]] = [x[4]||"", x[5]||""];
  const rows = [], seen = new Set();
  for (const tid of tids) {
    const ply = (matches||[]).filter(m => m.tournamentId === tid && String(m.stage) === "PLAYOFF" && String(m.status) === "DONE" && m.entrantA && m.entrantB && m.winner);
    if (!ply.length) continue;
    const brackets = {};
    ply.forEach(m => { const b = String(m.bracket||"MAIN"); (brackets[b]=brackets[b]||[]).push(m); });
    for (const bk of Object.keys(brackets)) {
      const bm = brackets[bk];
      const numRounds = bm.reduce((mx,m)=>{ const r=parseInt(m.round); return isNaN(r)?mx:Math.max(mx,r); }, 0);
      if (!numRounds) continue;
      const loserOf = m => String(m.winner)===String(m.entrantA) ? m.entrantB : (String(m.winner)===String(m.entrantB) ? m.entrantA : "");
      const atFE = fe => bm.filter(m => { const r=parseInt(m.round); return !isNaN(r) && (numRounds - r) === fe; });
      const bronze = bm.find(m => String(m.round).toUpperCase() === "BRONZE");
      const assign = {}; // entrantId -> placement (best wins)
      const set = (eid, placement) => { if (eid && !assign[eid]) assign[eid] = placement; };
      atFE(0).forEach(f => { set(f.winner, "Juara 1"); set(loserOf(f), "Juara 2"); });
      if (bronze && String(bronze.status)==="DONE" && bronze.winner) { set(bronze.winner, "Juara 3"); set(loserOf(bronze), "Peringkat 4"); }
      atFE(1).forEach(s => { set(loserOf(s), "Semifinalis"); });
      atFE(2).forEach(q => { set(loserOf(q), "Perempatfinalis"); });
      for (const eid of Object.keys(assign)) {
        for (const nm of (entMap[eid] || [])) {
          if (!nm) continue;
          const key = normName(nm) + "|" + tid + "|" + assign[eid];
          if (seen.has(key)) continue; seen.add(key);
          rows.push([ nm, normName(nm), eventId, eventName||"", achCatLabel(catByTid[tid]), achLevelLabel(lvlByTid[tid]), tid, assign[eid], achStageOf(assign[eid]), eventDate||"", now ]);
        }
      }
    }
  }
  return rows;
}
// Idempotent per event: drop this event's rows then append the freshly computed ones.
async function recordAchievements(sheets, eventId, rows){
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  const keep = (cur.data.values || []).filter(r => r[2] !== eventId);
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  const all = keep.concat(rows || []);
  if (all.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: all } });
  return rows ? rows.length : 0;
}
// Manual passport achievement (superadmin only). Stored in the same Achievements
// tab but with eventId = "MANUAL" and a unique id in the tournamentId column, so
// the per-event recompute (recordAchievements, keyed by real eventId) never wipes
// it. Additive only — never touches ELO or any existing contract.
async function achAddManual(body, params){
  if (!isSuperadmin(body, params)) return respond(403, { error: "Hanya superadmin yang bisa menambah prestasi manual." });
  const name = String((body && body.player) || "").trim();
  const placement = String((body && body.placement) || "").trim();
  if (!name || !placement) return respond(400, { error: "Nama pemain & peringkat wajib." });
  const eventName = String((body && body.eventName) || "").trim();
  const category = String((body && body.category) || "").trim(); // bebas (mis. "MD") atau kosong
  const level = String((body && body.level) || "").trim();
  const date = String((body && body.date) || "").trim();
  const sheets = getSheets();
  const manId = genId("MAN");
  const now = new Date().toISOString();
  // A:K = player, normName, eventId, eventName, category, level, tournamentId(=manId),
  //       placement, stage, date, createdAt
  const row = [name, normName(name), "MANUAL", eventName, category, level, manId, placement, achStageOf(placement), date, now];
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A:K`, valueInputOption: "USER_ENTERED", requestBody: { values: [row] } });
  return respond(200, { success: true, manualId: manId, manual: true });
}
async function achDeleteManual(body, params){
  if (!isSuperadmin(body, params)) return respond(403, { error: "Hanya superadmin yang bisa menghapus prestasi manual." });
  const manId = String((body && body.manualId) || "").trim();
  if (!manId) return respond(400, { error: "manualId wajib." });
  const sheets = getSheets();
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  const rows = cur.data.values || [];
  const keep = rows.filter((r) => !(r[2] === "MANUAL" && r[6] === manId));
  if (keep.length === rows.length) return respond(404, { error: "Prestasi manual tidak ditemukan." });
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  if (keep.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: keep } });
  return respond(200, { success: true, deleted: true });
}
// Public read for the player passport (trekkr) / testing.
async function achievementsForPlayer(name){
  const sheets = getSheets();
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  const key = normName(name);
  const items = (cur.data.values || []).filter(r => normName(r[0]) === key || r[1] === key).map(r => ({
    player: r[0], eventId: r[2], eventName: r[3], category: r[4], level: r[5], tournamentId: r[6], placement: r[7], stage: r[8], date: r[9],
    manual: r[2] === "MANUAL", manualId: r[2] === "MANUAL" ? r[6] : "" }));
  return respond(200, { player: name, count: items.length, achievements: items });
}
// Recompute + record achievements for ONE event (live or already archived).
async function tRecordAchievements(eventId){
  const sheets = getSheets(); await ensureTabs(sheets);
  const [evR, trR, grR, mR] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }),
  ]);
  let evRow = (evR.data.values || []).find(x => x[0] === eventId);
  if (!evRow) evRow = await findArchivedEventRow(sheets, eventId);
  let trRows = trR.data.values || [], grRows = grR.data.values || [], matches = (mR.data.values || []).map(mapMatchRow);
  // If the event is archived (no live tournaments for it), rebuild from the archive.
  if (!trRows.some(t => t[1] === eventId)) {
    const arR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A2:D` }).catch(() => ({ data: { values: [] } }));
    const tr = [], gr = [], mm = [];
    for (const r of (arR.data.values || [])) { if (r[1] !== eventId) continue; let row=null; try{ row=JSON.parse(r[3]); }catch(e){} if(!Array.isArray(row)) continue;
      if (r[2] === TABS.t_tournaments) tr.push(row); else if (r[2] === TABS.t_groups) gr.push(row); else if (r[2] === TABS.t_matches) mm.push(row); }
    trRows = tr; grRows = gr; matches = mm.map(mapMatchRow);
  }
  const rows = computeEventAchievements(eventId, evRow ? (evRow[1]||"") : "", evRow ? (evRow[3]||"") : "", trRows, grRows, matches);
  const n = await recordAchievements(sheets, eventId, rows);
  return respond(200, { success: true, eventId, recorded: n });
}
// Backfill achievements for every event that still has records (live + archived).
// Rebuilds the whole Achievements table in one write.
async function tBackfillAchievements(body){
  const sheets = getSheets(); await ensureTabs(sheets);
  const [evR, trR, grR, mR, arR] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_archive}!A2:D` }).catch(() => ({ data: { values: [] } })),
  ]);
  const liveTr = trR.data.values || [], liveGr = grR.data.values || [], liveM = (mR.data.values || []).map(mapMatchRow);
  const evById = {}; for (const x of (evR.data.values || [])) if (x[0]) evById[x[0]] = x;
  const allRows = [], done = {}; const events = new Set();
  const liveEventIds = [...new Set(liveTr.map(t => t[1]).filter(Boolean))];
  for (const eid of liveEventIds) {
    const evRow = evById[eid];
    const rows = computeEventAchievements(eid, evRow ? evRow[1]||"" : "", evRow ? evRow[3]||"" : "", liveTr, liveGr, liveM);
    done[eid] = 1; if (rows.length) { events.add(eid); allRows.push(...rows); }
  }
  // Archived events (skip any already covered live).
  const byEvent = {};
  for (const r of (arR.data.values || [])) { const eid = r[1], tab = r[2]; let row=null; try{ row=JSON.parse(r[3]); }catch(e){} if(!eid || !Array.isArray(row)) continue;
    const b = (byEvent[eid] = byEvent[eid] || { ev:null, tr:[], gr:[], m:[] });
    if (tab === TABS.t_events) b.ev = row; else if (tab === TABS.t_tournaments) b.tr.push(row); else if (tab === TABS.t_groups) b.gr.push(row); else if (tab === TABS.t_matches) b.m.push(row); }
  for (const eid of Object.keys(byEvent)) {
    if (done[eid]) continue;
    const b = byEvent[eid];
    const rows = computeEventAchievements(eid, b.ev ? b.ev[1]||"" : "", b.ev ? b.ev[3]||"" : "", b.tr, b.gr, b.m.map(mapMatchRow));
    done[eid] = 1; if (rows.length) { events.add(eid); allRows.push(...rows); }
  }
  await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2:K` });
  if (allRows.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.achievements}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: allRows } });
  return respond(200, { success: true, eventsProcessed: Object.keys(done).length, eventsWithAchievements: events.size, rowsRecorded: allRows.length });
}

// ---- Name review before a tournament's ELO is written (prevents identity mixups) ----
// Entrant names are matched to Trekkr ratings by name only, so a one-word name
// ("Ben") silently merges into an unrelated existing player, a title ("Counsellor",
// "H.E. …") becomes a player, and a known player typed differently becomes a new
// 1350-less duplicate. The review lists every entrant with its status + warnings;
// finalize refuses to write while warnings exist unless the admin confirms.
const T_TITLE_RE = /^(h\.?\s*e\.?|his excellency|her excellency|mr\.?|mrs\.?|ms\.?|mme\.?|madame|dr\.?|sir|counsell?or|ambassador|pak|bu|bapak|ibu)\s+/i;
const T_TITLE_ONLY = new Set(["counsellor", "counselor", "ambassador", "madame", "sir", "mr", "mrs", "ms", "dr", "pak", "bu", "bapak", "ibu", "his excellency", "her excellency"]);
function tStripTitle(n) { let x = normName(n); for (let i = 0; i < 3 && T_TITLE_RE.test(x); i++) x = x.replace(T_TITLE_RE, ""); return x.replace(/[.,]/g, "").replace(/\s+/g, " ").trim(); }
function tLev(a, b) {
  if (a === b) return 0; if (!a.length) return b.length; if (!b.length) return a.length;
  let prev = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    for (let j = 1; j <= b.length; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[b.length];
}
function tSimilarNames(name, known, selfKey) {
  const base = tStripTitle(name), bt = base.split(" ").filter(Boolean);
  if (!base) return [];
  const out = [];
  for (const c of known) {
    if (c.k === selfKey) continue;
    const cb = tStripTitle(c.name), ct = cb.split(" ").filter(Boolean);
    let hit = false;
    if (cb === base) hit = true;
    else if (bt.length === 1) hit = ct.length > 1 && ct[0] === base;
    else if (Math.abs(cb.length - base.length) <= 3 && tLev(cb, base) <= Math.max(2, Math.floor(base.length * 0.15))) hit = true;
    else if (ct.length > 1 && ct[0] === bt[0] && tLev(ct[ct.length - 1], bt[bt.length - 1]) <= 2) hit = true;
    else if (bt.length >= 2 && ct.length >= 2) {
      // Every token of the shorter name matches a token of the longer one, allowing
      // a 1-letter typo on longer tokens ("krisna wijaya kesuma" ~ "khrisna wijaya").
      const [sh, lo] = bt.length <= ct.length ? [bt, ct] : [ct, bt];
      hit = sh.every((t) => lo.some((u) => u === t || (t.length >= 4 && u.length >= 4 && tLev(t, u) <= 1)));
    }
    if (hit) out.push(c);
  }
  return out.sort((a, b) => (b.n - a.n)).slice(0, 4).map((c) => ({ name: c.name, elo: c.elo, matches: c.n }));
}
async function tEloContext(sheets, eventId, sessionId) {
  const [evR, trR, grR, enR, mR, elR, seR, plR] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_groups}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A2:I` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:A` }).catch(() => ({ data: { values: [] } })),
  ]);
  const evRow = (evR.data.values || []).find((x) => x[0] === eventId);
  const trs = (trR.data.values || []).filter((x) => x[1] === eventId);
  const tids = trs.map((x) => x[0]);
  const levelByTid = {}; trs.forEach((t) => { levelByTid[t[0]] = t[3] || ""; });
  // entrant -> [name1, name2]: the LIVE entrant record wins (edits after the draw),
  // the group snapshot is the fallback.
  const live = {};
  for (const x of (enR.data.values || [])) if (tids.includes(x[0]) && x[1]) live[x[1]] = { tid: x[0], names: [String(x[2] || "").trim(), String(x[4] || "").trim()], seed: parseInt(x[6]) || 0 };
  const entMap = {}, newSeed = {};
  for (const x of (grR.data.values || [])) {
    if (!tids.includes(x[0])) continue;
    const e = live[x[3]] || { tid: x[0], names: [String(x[4] || "").trim(), String(x[5] || "").trim()], seed: parseInt(x[6]) || 0 };
    entMap[x[3]] = e.names;
    // Starting ELO for a player with no rating yet: the entrant's seed (set from the
    // category level at registration), else the category level itself.
    const seed = e.seed || levelToElo(levelByTid[e.tid]);
    e.names.forEach((n) => { if (n && !newSeed[normName(n)]) newSeed[normName(n)] = seed; });
  }
  // Seed player state from ELO_Log, EXCLUDING this tournament's own session (so re-runs start from true seeds).
  const elRows = (elR.data.values || []).filter((r) => r[0] !== sessionId);
  const st = {};
  for (const r of elRows) {
    if (!r[1]) continue;
    const k = normName(r[1]);
    if (!st[k]) st[k] = { name: r[1], elo: 1350, matchCount: 0, hist: 0 };
    const elo = parseInt(r[2]) || 1350, w = parseInt(r[4]) || 0, l = parseInt(r[5]) || 0;
    if (r[0] !== "INITIAL") { st[k].elo = elo; st[k].matchCount += w + l; st[k].hist++; }
    else if (st[k].hist === 0) st[k].elo = elo;
  }
  const known = new Map();
  Object.entries(st).forEach(([k, v]) => known.set(k, { k, name: v.name, elo: v.elo, n: v.matchCount }));
  (plR.data.values || []).forEach((r) => { const k = normName(r[0]); if (k && !known.has(k)) known.set(k, { k, name: r[0], elo: null, n: 0 }); });
  const knownList = [...known.values()];
  const seen = new Map();
  Object.values(entMap).forEach((ns) => ns.forEach((n) => { if (n && !seen.has(normName(n))) seen.set(normName(n), n); }));
  const review = [...seen.entries()].map(([k, name]) => {
    const ex = st[k];
    const status = ex ? "existing" : "new";
    const warnings = [];
    const base = tStripTitle(name);
    if (T_TITLE_ONLY.has(normName(name).replace(/[.]/g, "")) || !base) warnings.push("title_only");
    else if (T_TITLE_RE.test(normName(name))) warnings.push("title");
    if (base && !base.includes(" ")) warnings.push(ex ? "one_word_existing" : "one_word");
    const similar = status === "new" ? tSimilarNames(name, knownList, k) : [];
    if (similar.length) warnings.push("similar");
    return { name, status, elo: ex ? ex.elo : (newSeed[k] || 1350), matches: ex ? ex.matchCount : 0, warnings, similar };
  }).sort((a, b) => (b.warnings.length - a.warnings.length) || a.name.localeCompare(b.name));
  return { evRow, tids, entMap, newSeed, st, review, mRows: mR.data.values || [], grRows: grR.data.values || [], elRowsAll: elR.data.values || [], sessionRows: seR.data.values || [], trRows: trR.data.values || [] };
}
async function tFinalizeReview(eventId) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const ctx = await tEloContext(sheets, eventId, "SES_TRN_" + eventId);
  if (!ctx.evRow) return respond(404, { error: "Event not found" });
  if (!ctx.tids.length) return respond(400, { error: "Belum ada kategori." });
  const flagged = ctx.review.filter((r) => r.warnings.length).length;
  return respond(200, { eventId, players: ctx.review, flagged, total: ctx.review.length });
}
// Replace one player name across this event's entrants + group snapshot (exact
// normName match), so a flagged name can be pointed at the right Trekkr profile
// (or made unique) before the ELO is written.
async function tFinalizeRename(eventId, body) {
  const from = String((body && body.from) || "").trim(), to = String((body && body.to) || "").trim().replace(/\s+/g, " ");
  if (!from || !to) return respond(400, { error: "from and to required" });
  const sheets = getSheets();
  await ensureTabs(sheets);
  const trR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` });
  const tids = (trR.data.values || []).filter((x) => x[1] === eventId).map((x) => x[0]);
  if (!tids.length) return respond(404, { error: "Event tidak punya kategori aktif." });
  const k = normName(from);
  let changed = 0;
  for (const [tab, range, cols] of [[TABS.t_entrants, "A2:K", [2, 4]], [TABS.t_groups, "A2:H", [4, 5]]]) {
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!${range}` });
    const rows = r.data.values || [];
    const updates = [];
    rows.forEach((row, i) => {
      if (!tids.includes(row[0])) return;
      let hit = false;
      cols.forEach((c) => { if (normName(row[c]) === k) { row[c] = to; hit = true; } });
      if (hit) { changed++; updates.push({ range: `${tab}!A${i + 2}:${range.split(":")[1]}${i + 2}`, values: [row] }); }
    });
    if (updates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: updates } });
  }
  return respond(200, { success: true, changed });
}

async function tFinalizeElo(eventId, force, reviewed) {
  const sheets = getSheets();
  await ensureTabs(sheets);
  const sessionId = "SES_TRN_" + eventId;
  const ctx = await tEloContext(sheets, eventId, sessionId);
  const evRow = ctx.evRow;
  if (!evRow) return respond(404, { error: "Event not found" });
  const sessionRows = ctx.sessionRows;
  const already = sessionRows.some((r) => r[0] === sessionId);
  if (already && !force) return respond(409, { error: "ELO event ini sudah dihitung. Kirim force=true untuk hitung ulang dari seed.", alreadyDone: true });

  const tids = ctx.tids;
  if (!tids.length) return respond(400, { error: "Belum ada kategori." });
  const flagged = ctx.review.filter((r) => r.warnings.length);
  if (flagged.length && !reviewed) {
    return respond(409, { error: `${flagged.length} nama pemain perlu dicek dulu sebelum ELO dihitung.`, needsReview: true, players: ctx.review, flagged: flagged.length });
  }
  const entMap = ctx.entMap;
  const st = ctx.st;
  const elR = { data: { values: ctx.elRowsAll } };
  const mR = { data: { values: ctx.mRows } };
  const trR = { data: { values: ctx.trRows } };
  const grR = { data: { values: ctx.grRows } };
  const getP = (name) => { const k = normName(name); if (!st[k]) st[k] = { name, elo: ctx.newSeed[k] || 1350, matchCount: 0, hist: 0 }; return st[k]; };

  // Collect DONE matches; group stage chronologically, then playoff by round.
  const all = (mR.data.values || []).map(mapMatchRow).filter((m) =>
    tids.includes(m.tournamentId) && (m.stage === "GROUP" || m.stage === "PLAYOFF") &&
    m.status === "DONE" && m.entrantA && m.entrantB && m.scoreA !== "" && m.scoreB !== "");
  const grp = all.filter((m) => m.stage === "GROUP").sort((a, b) => a.slot - b.slot || a.court - b.court);
  const ply = all.filter((m) => m.stage === "PLAYOFF").sort((a, b) => ((parseInt(a.round) || 99) - (parseInt(b.round) || 99)) || a.slot - b.slot);
  const ordered = grp.concat(ply);
  if (!ordered.length) return respond(400, { error: "Belum ada match selesai untuk dihitung." });

  const now = new Date().toISOString();
  const eloRows = [];
  const changed = {};
  const mark = (p) => { const k = normName(p.name); if (!(k in changed)) changed[k] = { name: p.name, oldElo: p.elo, newElo: p.elo, delta: 0 }; };
  for (const m of ordered) {
    const A = entMap[m.entrantA], B = entMap[m.entrantB];
    if (!A || !B || !A[0] || !B[0]) continue;
    const P = [getP(A[0]), getP(A[1]), getP(B[0]), getP(B[1])];
    P.forEach(mark);
    const res = rmCalcElo(
      { name: P[0].name, elo: P[0].elo, matchCount: P[0].matchCount },
      { name: P[1].name, elo: P[1].elo, matchCount: P[1].matchCount },
      { name: P[2].name, elo: P[2].elo, matchCount: P[2].matchCount },
      { name: P[3].name, elo: P[3].elo, matchCount: P[3].matchCount },
      Number(m.scoreA), Number(m.scoreB));
    res.forEach((r, i) => {
      const p = P[i];
      p.elo = r.newElo; p.matchCount += r.w + r.l;
      eloRows.push([sessionId, p.name, r.newElo, r.delta, r.w, r.l, now]);
      const c = changed[normName(p.name)]; c.newElo = r.newElo; c.delta = c.newElo - c.oldElo;
    });
  }
  const playersUpdated = Object.keys(changed).length;
  const sessionRow = [sessionId, (evRow[1] || "Turnamen") + " (Turnamen)", "", "Tournament", "N/A", evRow[2] || "", playersUpdated, ordered.length, now];

  if (already) {
    // Re-run: drop prior rows for this session, then rewrite.
    const keepElo = (elR.data.values || []).filter((r) => r[0] !== sessionId);
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: keepElo.concat(eloRows) } });
    const keepSes = sessionRows.filter((r) => r[0] !== sessionId);
    await sheets.spreadsheets.values.clear({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A2:I` });
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A2`, valueInputOption: "USER_ENTERED", requestBody: { values: keepSes.concat([sessionRow]) } });
  } else {
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.sessions}!A:I`, valueInputOption: "USER_ENTERED", requestBody: { values: [sessionRow] } });
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: eloRows } });
  }
  // Record tournament matches into the event's venue log (for passport history + best partner).
  // An event created without a venue falls back to its own name, so its matches
  // still reach the players' Playing History (they used to be skipped entirely).
  try {
    const venueName = evRow[2] || evRow[1] || "";
    const venueIsFallback = !evRow[2];
    if (venueName) {
      const vDate = evRow[3] || now.split("T")[0];
      const vWeek = `W${getWeekNumber(new Date(vDate))}`;
      const catByTid = {};
      for (const t of (trR.data.values || [])) if (t[1] === eventId) catByTid[t[0]] = String(t[2] || "");
      // Encode the CATEGORY deterministically in the per-player gender columns so
      // trekkr can separate boards, independent of Players-tab gender data:
      //   Men's Doubles   -> [M,M,M,M]
      //   Women's Doubles -> [F,F,F,F]
      //   Fixed Mixed     -> [M,F,M,F]  (1 M + 1 F per team -> always reads as Mixed)
      const gendersForCat = (cat) => {
        if (cat === "WD") return ["F", "F", "F", "F"];
        if (cat === "MIXED") return ["M", "F", "M", "F"];
        return ["M", "M", "M", "M"]; // MD / default
      };
      const srcTag = `Trekkr Tournament ${eventId}`;
      const venueRows = [];
      for (const m of ordered) {
        const A = entMap[m.entrantA], B = entMap[m.entrantB];
        if (!A || !B || !A[0] || !B[0]) continue;
        const g = gendersForCat(catCode(catByTid[m.tournamentId]));
        venueRows.push([vWeek, vDate, A[0], A[1] || "", B[0], B[1] || "", Number(m.scoreA), Number(m.scoreB), g[0], g[1], g[2], g[3], srcTag]);
      }
      await writeTournamentVenueRows(sheets, venueName, venueRows, srcTag, { register: !venueIsFallback });
    }
  } catch (e) { console.error("Tournament venue log error:", e); }

  // Best-effort: record player achievements (podium + round reached) for the passport.
  // Never affects the ELO result — wrapped so a failure here is non-fatal.
  try {
    const achRows = computeEventAchievements(eventId, evRow[1] || "", evRow[3] || "", (trR.data.values || []), (grR.data.values || []), all);
    await recordAchievements(sheets, eventId, achRows);
  } catch (e) { console.error("Achievements record error:", e); }

  const results = Object.values(changed).sort((a, b) => b.delta - a.delta);
  return respond(200, { success: true, sessionId, matchesReplayed: ordered.length, playersUpdated, recomputed: !!already, results });
}

// ==============================================================
// REGISTRATION SYSTEM (configurable forms, Drive uploads)
// ==============================================================
function regGenId(p) { return p + "_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
async function ensureRegTabs(sheets) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const titles = (meta.data.sheets || []).map((s) => s.properties.title);
  const need = [
    [TABS.reg_forms, ["formId", "name", "status", "linkedTournament", "configJSON", "createdAt", "updatedAt"]],
    [TABS.registrations, ["regId", "formId", "timestamp", "name", "gender", "phone", "photoUrl", "paymentProofUrl", "dataJSON", "linkedTournament", "status"]],
  ];
  for (const [title, hdr] of need) {
    if (!titles.includes(title)) {
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title } } }] } });
      await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${title}!A1`, valueInputOption: "RAW", requestBody: { values: [hdr] } });
    }
  }
}
async function regListForms() {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const rows = res.data.values || [];
  const forms = rows.filter((r) => r[0]).map((r) => {
    let cfg = {}; try { cfg = JSON.parse(r[4] || "{}"); } catch (e) {}
    return { formId: r[0], name: r[1], status: r[2] || "active", linkedTournament: r[3] || "", title: cfg.title || r[1], fieldCount: (cfg.fields || []).length, createdAt: r[5], updatedAt: r[6] };
  });
  return respond(200, { forms });
}
async function regGetForm(id) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const r = (res.data.values || []).find((x) => x[0] === id);
  if (!r) return respond(404, { error: "Form not found" });
  let config = {}; try { config = JSON.parse(r[4] || "{}"); } catch (e) {}
  return respond(200, { formId: r[0], name: r[1], status: r[2] || "active", linkedTournament: r[3] || "", config });
}
// Upload an image data URL to our own Supabase Storage (reliable, no third-party
// rate limits). Retries a few times for transient errors, then falls back to
// Google Drive only if Supabase is unavailable (imgbb is no longer used for new
// uploads). Drive URLs are normalised to the thumbnail endpoint so they render
// in <img>. Throws only if every attempt fails.
async function uploadImageSmart(dataUrl, name, folderId) {
  let lastErr;
  for (let i = 0; i < 3; i++) {
    try { return await supabaseUpload(dataUrl, name); }
    catch (e) { lastErr = e; if (i < 2) await new Promise((r) => setTimeout(r, 300 * (i + 1))); }
  }
  try {
    const drive = driveUploadImage; // aliased so callers can be routed here uniformly
    const u = await drive(dataUrl, /\.(jpg|jpeg|png|webp|gif)$/i.test(name) ? name : (name + ".jpg"), folderId || process.env.REG_DRIVE_FOLDER_ID || "");
    const m = String(u).match(/id=([-\w]+)/);
    return m ? `https://drive.google.com/thumbnail?id=${m[1]}&sz=w2000` : u;
  } catch (e2) { throw lastErr || e2; }
}
// Flyer/poster upload for the public event page. Never throws (a save must not
// fail on the flyer); returns "" when no host is available.
async function regUploadFlyer(dataUrl, name) {
  try { return await uploadImageSmart(dataUrl, name, process.env.REG_DRIVE_FOLDER_ID || ""); }
  catch (e) { console.error("flyer upload:", e.message); return ""; }
}
async function regSaveForm(body) {
  const { formId, name, status, linkedTournament, config } = body;
  if (!name) return respond(400, { error: "name required" });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const now = new Date().toISOString();
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const rows = res.data.values || [];
  const existingRow = formId ? rows.find((x) => x[0] === formId) : null;
  let existingFlyer = "", existingJersey = "", existingEligImg = "";
  try { const ec = JSON.parse((existingRow && existingRow[4]) || "{}"); existingFlyer = ec.flyer || ""; existingJersey = ec.jerseyImage || ""; existingEligImg = ec.eligibilityImage || ""; } catch (e) {}

  // A freshly-picked flyer/jersey-chart arrives as a base64 data URL; upload it
  // and keep the hosted URL. If upload fails, KEEP the previously-stored image
  // so a transient host error never wipes a good one.
  const slug = String(name || "event").replace(/[^a-zA-Z0-9]+/g, "_").slice(0, 40);
  let cfg = config || {};
  if (cfg.flyer && /^data:image\//.test(String(cfg.flyer))) {
    const url = await regUploadFlyer(cfg.flyer, `flyer_${slug}_${Date.now()}`);
    cfg = Object.assign({}, cfg, { flyer: url || existingFlyer });
  }
  if (cfg.jerseyImage && /^data:image\//.test(String(cfg.jerseyImage))) {
    const url = await regUploadFlyer(cfg.jerseyImage, `jersey_${slug}_${Date.now()}`);
    cfg = Object.assign({}, cfg, { jerseyImage: url || existingJersey });
  }
  // Players-eligibility rules may be provided as up to 5 uploaded images instead of
  // (or alongside) the text. A freshly-picked image arrives as a base64 data URL;
  // upload it and keep the hosted URL. Existing hosted URLs pass through unchanged,
  // so a transient upload failure drops only the new image, never a stored one.
  {
    let eligList = Array.isArray(cfg.eligibilityImages)
      ? cfg.eligibilityImages
      : (cfg.eligibilityImage ? [cfg.eligibilityImage] : []);
    eligList = eligList.filter(Boolean).slice(0, 5);
    const resolvedElig = [];
    for (const img of eligList) {
      if (/^data:image\//.test(String(img))) {
        const url = await regUploadFlyer(img, `elig_${slug}_${Date.now()}_${resolvedElig.length}`);
        if (url) resolvedElig.push(url);
      } else {
        resolvedElig.push(String(img));
      }
    }
    cfg = Object.assign({}, cfg, { eligibilityImages: resolvedElig, eligibilityImage: resolvedElig[0] || "" });
  }
  const cfgStr = JSON.stringify(cfg);
  if (existingRow) {
    const sr = rows.indexOf(existingRow) + 2, c = existingRow;
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A${sr}:G${sr}`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[formId, name, status || c[2] || "active", linkedTournament || "", cfgStr, c[5] || now, now]] } });
    return respond(200, { success: true, formId });
  }
  const id = formId || regGenId("form");
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A:G`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[id, name, status || "active", linkedTournament || "", cfgStr, now, now]] } });
  return respond(200, { success: true, formId: id });
}
async function regDeleteForm(id) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((x) => x[0] === id);
  if (ri < 0) return respond(404, { error: "Form not found" });
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!C${ri + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [["archived"]] } });
  return respond(200, { success: true });
}
async function regUpsertPlayer(sheets, name, gender, photoUrl) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((r) => (r[0] || "").toLowerCase() === name.toLowerCase());
  const now = new Date().toISOString();
  if (ri < 0) {
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[name, "", "FALSE", name, gender, "", photoUrl || "", "", now]] } });
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [["INITIAL", name, 1350, 0, 0, 0, now]] } });
  } else if (photoUrl && !((rows[ri][6] || "").trim())) {
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.players}!G${ri + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[photoUrl]] } });
  }
}
async function regSubmit(formId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const fres = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const frow = (fres.data.values || []).find((x) => x[0] === formId);
  if (!frow) return respond(404, { error: "Form not found" });
  if ((frow[2] || "active") !== "active") return respond(403, { error: "Pendaftaran sudah ditutup" });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const linked = frow[3] || "";
  const values = body.values || {};
  const name = String(values.name || body.name || "").trim();
  if (!name) return respond(400, { error: "Nama wajib diisi" });
  const gender = String(values.gender || body.gender || "M").toUpperCase().startsWith("F") ? "F" : "M";
  const phone = values.phone || body.phone || "";
  const folderId = config.driveFolderId || process.env.REG_DRIVE_FOLDER_ID || "";
  const safe = name.replace(/[^a-zA-Z0-9 ]/g, "").replace(/\s+/g, "_").slice(0, 40) || "player";
  const ts = Date.now();
  let photoUrl = "", payUrl = "";
  try { if (body.photo) photoUrl = await uploadImageSmart(body.photo, `photo_${safe}_${ts}.jpg`, folderId); } catch (e) { console.error("photo upload:", e.message); }
  try { if (body.paymentProof) payUrl = await uploadImageSmart(body.paymentProof, `pay_${safe}_${ts}.jpg`, folderId); } catch (e) { console.error("pay upload:", e.message); }
  const regId = regGenId("reg");
  const now = new Date().toISOString();
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A:K`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[regId, formId, now, name, gender, phone, photoUrl, payUrl, JSON.stringify(values), linked, "received"]] } });
  try { await regUpsertPlayer(sheets, name, gender, photoUrl); } catch (e) { console.error("upsert player:", e.message); }
  return respond(200, { success: true, regId, photoUrl, paymentProofUrl: payUrl });
}
async function regListRegistrations(formId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = res.data.values || [];
  const list = rows.filter((r) => r[1] === formId).map((r) => {
    let data = {}; try { data = JSON.parse(r[8] || "{}"); } catch (e) {}
    return { regId: r[0], timestamp: r[2], name: r[3], gender: r[4], phone: r[5], photoUrl: r[6], paymentProofUrl: r[7], data, status: r[10] || "received" };
  });
  return respond(200, { registrations: list, count: list.length });
}

// ==============================================================
// PUBLIC REGISTRATION (Opsi 2) — 1 form per event, keyed "evt:<eventId>".
// Quota model (a) + waitlist: a submitted pair holds a slot; when the category
// is full, new pairs go to the waitlist (no payment yet).
// ==============================================================
const REG_EVT_PREFIX = "evt:";
function regFormIdForEvent(eventId) { return REG_EVT_PREFIX + eventId; }
async function regFindFormRow(sheets, formId) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  return (res.data.values || []).find((x) => x[0] === formId) || null;
}
// filled = pairs holding a slot (any non-terminal, non-waitlist status);
// waitlist = pairs queued because the category was full at submit time.
const JOINED_STATUS = new Set(["approved", "received", "imported", "final", "accepted"]);
function regCategoryCounts(regRows, formId) {
  const filled = {}, waitlist = {}, approved = {};
  for (const r of regRows) {
    if (r[1] !== formId) continue;
    let d = {}; try { d = JSON.parse(r[8] || "{}"); } catch (e) {}
    const cat = d.category || r[9] || "";
    const st = r[10] || "received";
    if (st === "rejected" || st === "cancelled") continue;
    if (st === "waitlist") { waitlist[cat] = (waitlist[cat] || 0) + 1; continue; }
    filled[cat] = (filled[cat] || 0) + 1; // termasuk pending (slot dianggap terpakai)
    if (JOINED_STATUS.has(st)) approved[cat] = (approved[cat] || 0) + 1; // hanya yang sudah di-approve
  }
  return { filled, waitlist, approved };
}
async function regPublic(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const frow = await regFindFormRow(sheets, regFormIdForEvent(eventId));
  if (!frow) return respond(404, { error: "Formulir pendaftaran belum dibuat untuk event ini." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const status = frow[2] || "draft";
  // Event details (name/venue/date/time) — untuk header halaman publik.
  let ev = null;
  try {
    const evRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` });
    const er = (evRes.data.values || []).find((x) => x[0] === eventId);
    if (er) ev = { eventId: er[0], name: er[1], venue: er[2], date: er[3], startTime: er[4] };
  } catch (e) {}
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const counts = regCategoryCounts(rRes.data.values || [], frow[0]);
  // Kategori: gabungkan config.categories dengan hitungan terisi/waitlist.
  const cats = Object.entries(config.categories || {}).map(([tid, c]) => ({
    tournamentId: tid, label: c.label || "", level: c.level || "",
    fee: c.fee || "", prize: c.prize || "", req: c.req || "",
    quota: parseInt(c.quota) || 0, filled: counts.filled[tid] || 0, waitlist: counts.waitlist[tid] || 0,
    approved: counts.approved[tid] || 0,
  }));
  return respond(200, { eventId, status, event: ev, name: frow[1] || (ev && ev.name) || "",
    config: { address: config.address || "", maps: config.maps || "", region: config.region || "",
      rules: config.rules || "", waiver: config.waiver || "", timeline: config.timeline || {},
      appealByCat: config.appealByCat || {},
      payment: config.payment || {}, fields: config.fields || {},
      flyer: config.flyer || "", description: config.description || "",
      eligibility: config.eligibility || "", eligibilityImage: config.eligibilityImage || "",
      eligibilityImages: Array.isArray(config.eligibilityImages) ? config.eligibilityImages : (config.eligibilityImage ? [config.eligibilityImage] : []),
      contact: config.contact || "",
      jerseyImage: config.jerseyImage || "",
      jerseySizes: Array.isArray(config.jerseySizes) ? config.jerseySizes : [],
      hidePlayers: !!config.hidePlayers,
      hideEligibility: !!config.hideEligibility,
      hideQuota: !!config.hideQuota,
      theme: config.theme === "nightmode" ? "nightmode" : "daylight" },
    categories: cats });
}
async function regRegisterPair(eventId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Formulir tidak ditemukan." });
  if ((frow[2] || "") !== "open") return respond(403, { error: "Pendaftaran belum dibuka / sudah ditutup." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const cats = config.categories || {};
  const catId = String((body && body.category) || "").trim();
  const cat = cats[catId];
  if (!cat) return respond(400, { error: "Kategori tidak valid." });
  const players = (body && Array.isArray(body.players)) ? body.players : [];
  const p1 = players[0] || {}, p2 = players[1] || {};
  if (!String(p1.name || "").trim() || !String(p2.name || "").trim())
    return respond(400, { error: "Nama lengkap kedua pemain wajib diisi." });
  // Tahap 5: email kedua pemain WAJIB (email = identitas pemain di Trekkr).
  const okEmail = (e) => /.+@.+\..+/.test(String(e || "").trim());
  if (!okEmail(p1.email) || !okEmail(p2.email))
    return respond(400, { error: "Email kedua pemain wajib diisi." });

  // TANPA pengecekan/eligibility ke Trekkr saat submit — memudahkan pendaftaran.
  // Pengecekan & pembuatan/penggabungan profil Trekkr dilakukan NANTI saat pemain
  // mengklik link passport di email approve (lihat regPassportResolve).

  // Kuota (model a): pair mengisi slot; penuh → waitlist (tanpa bayar).
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const counts = regCategoryCounts(rRes.data.values || [], formId);
  const quota = parseInt(cat.quota) || 0;
  const filled = counts.filled[catId] || 0;
  const isWaitlist = quota > 0 && filled >= quota;

  const folderId = config.driveFolderId || process.env.REG_DRIVE_FOLDER_ID || "";
  const ts = Date.now();
  const safe = (s) => String(s || "").replace(/[^a-zA-Z0-9 ]/g, "").replace(/\s+/g, "_").slice(0, 30) || "p";
  let photo1 = "", photo2 = "", payUrl = "";
  const resolvePhoto = async (v, nm) => {
    if (!v) return "";
    if (/^data:/.test(String(v))) { try { return await uploadImageSmart(v, `reg_${safe(nm)}_${ts}.jpg`, folderId); } catch (e) { console.error("photo:", e.message); return ""; } }
    return String(v);
  };
  photo1 = await resolvePhoto(body.photo1, p1.name);
  photo2 = await resolvePhoto(body.photo2, p2.name);
  let ktp1 = "", ktp2 = "";
  ktp1 = await resolvePhoto(body.ktp1, p1.name + "_ktp");
  ktp2 = await resolvePhoto(body.ktp2, p2.name + "_ktp");
  if (!isWaitlist) { try { if (body.paymentProof) payUrl = await uploadImageSmart(body.paymentProof, `pay_${safe(p1.name)}_${ts}.jpg`, folderId); } catch (e) { console.error("pay:", e.message); } }

  const mkP = (p, photo, ktp) => ({ name: String(p.name || "").trim(), phone: p.phone || "", email: p.email || "", ig: p.ig || "", reclub: p.reclub || "",
    nick: p.nick || "", dob: p.dob || "", gender: p.gender || "", region: p.region || "", jersey: p.jersey || "", photoUrl: photo, ktpUrl: ktp || "",
    match: null, isNew: true });
  const answers = (body && body.answers) || {};
  const data = { category: catId, level: cat.level || "", teamName: String((body && body.teamName) || "").trim(),
    player1: mkP(p1, photo1, ktp1), player2: mkP(p2, photo2, ktp2),
    answers: { experience: String(answers.experience || "").trim(), achievements: String(answers.achievements || "").trim() },
    waiver: !!body.waiver, infoTrue: !!body.infoTrue };
  const regId = regGenId("reg");
  const now = new Date().toISOString();
  const teamName = data.teamName || `${data.player1.name} + ${data.player2.name}`;
  const status = isWaitlist ? "waitlist" : "pending";
  // registrations: reg_id, form_id, timestamp, name, gender, phone, photo_url, payment_proof_url, data, linked_tournament(=category), status
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A:K`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[regId, formId, now, teamName, data.player1.gender || "M", data.player1.phone || "", photo1, payUrl, JSON.stringify(data), catId, status]] } });
  // Menghemat kuota email Brevo: TIDAK ada email saat submit. Email peserta
  // hanya dikirim saat admin meng-approve pendaftaran (lihat regApproveRegistration).
  // Konfirmasi "pending" cukup ditampilkan di halaman akhir pendaftaran.
  return respond(200, { success: true, regId, status, waitlist: isWaitlist });
}

// ==============================================================
// DB CHECK (4-metode) + ELIGIBILITY (campur)
// ==============================================================
const TIER_ORDER = ["beginner","upper_beginner","lower_bronze","bronze","upper_bronze","silver","gold","platinum"];
// Batas ELO sebuah level kategori: floor = ambang tier; ceiling = tier berikutnya - 1.
function levelBounds(level) {
  const s = String(level || "").toLowerCase().trim().replace(/\s+/g, "_");
  const idx = TIER_ORDER.indexOf(s);
  if (idx >= 0) { const floor = LEVEL_ELO[s]; const next = TIER_ORDER[idx + 1]; return { floor, ceiling: next ? LEVEL_ELO[next] - 1 : null }; }
  const n = parseInt(s, 10);
  if (!isNaN(n) && n > 0) return { floor: n, ceiling: null }; // level "Other" = angka ELO
  return { floor: null, ceiling: null };                       // open/tak dikenal → tanpa batas
}
// Seed ELO untuk pemain BARU saat submit: ikut ELO pendaftaran (floor level
// kategori, mis. lower_bronze→1200) bila levelnya dikenal; bila tak ada dasar
// level (open/tak dikenal) → 0 (dianggap belum bermain).
function regSeedElo(level) {
  const b = levelBounds(level);
  return b.floor != null ? b.floor : 0;
}
// Aturan campur: ⛔ blok bila jelas di atas plafon; ⚠ flag bila di bawah syarat / pemain baru; else ✔.
function eligibilityOf(elo, isNew, level) {
  if (isNew || elo == null) return { state: "flag", msg: "pemain baru — untuk kurasi" };
  const b = levelBounds(level);
  if (b.ceiling != null && elo > b.ceiling) return { state: "block", msg: `di atas plafon (${elo} > ${b.ceiling})` };
  if (b.floor != null && elo < b.floor) return { state: "flag", msg: `di bawah syarat (${elo} < ${b.floor}) — untuk kurasi` };
  return { state: "ok", msg: `eligible (${elo})` };
}
// Cocokkan identitas ke DB pemain: HP/email/IG exact dulu, lalu nama fuzzy (ddSim).
function regLookupPlayer(rows, eMap, ident) {
  const nm = normName(ident.name), ph = String(ident.phone || "").replace(/\D/g, ""),
        em = String(ident.email || "").trim().toLowerCase(), ig = String(ident.ig || "").replace(/^@/, "").trim().toLowerCase();
  let hit = null, method = "";
  for (const r of rows) {
    const rph = String(r[12] || "").replace(/\D/g, ""), rem = String(r[11] || "").trim().toLowerCase(), rig = String(r[1] || "").replace(/^@/, "").trim().toLowerCase();
    if (ph && rph && rph === ph) { hit = r; method = "nomor HP"; break; }
    if (em && rem && rem === em) { hit = r; method = "email"; break; }
    if (ig && rig && rig === ig) { hit = r; method = "Instagram"; break; }
  }
  if (!hit && nm) {
    let best = null, bs = 0;
    for (const r of rows) { const s = ddSim(nm, r[0] || ""); if (s > bs) { bs = s; best = r; } }
    if (best && bs >= 0.75) { hit = best; method = bs >= 0.92 ? "nama" : "nama (mirip)"; }
  }
  if (!hit) return null;
  const em2 = eMap[String(hit[0] || "").toLowerCase()] || {};
  const elo = em2.elo == null ? 1350 : em2.elo;
  return { name: hit[0] || "", ig: hit[1] || "", verified: String(hit[2]).toUpperCase() === "TRUE", elo, tier: getTierName(elo), method,
    profile: { name: hit[0] || "", alias: hit[3] || "", gender: hit[4] || "", region: hit[5] || "", photoUrl: hit[6] || "", email: hit[11] || "", phone: hit[12] || "" } };
}
// Cari beberapa KANDIDAT nama mirip (bukan cuma satu), supaya pendaftar bisa
// memilih. Ambang direndahkan + cocokkan token/substring, jadi "rahadian agung"
// menemukan "Rahadian N Agung", dan mengetik "agung" saja pun memunculkan
// semua nama yang mengandung token itu. Data kontak sensitif TIDAK dibuka di
// sini — hanya petunjuk tersamar; profil penuh butuh verifikasi OTP.
function regNameCandidates(rows, eMap, name, level, enrolledSet) {
  const nm = normName(name);
  if (!nm) return [];
  const qtokens = new Set(ddTokens(name));
  const scored = [];
  for (const r of rows) {
    const rn = r[0] || ""; if (!rn) continue;
    const base = ddSim(nm, rn);
    const rtokens = ddTokens(rn);
    const sharedExact = rtokens.some((t) => qtokens.has(t));
    const rnorm = ddNorm(rn);
    const sub = !!nm && (rnorm.includes(nm) || nm.includes(rnorm));
    if (base < 0.5 && !sharedExact && !sub) continue;
    const score = Math.max(base, sub ? 0.66 : 0, sharedExact ? 0.56 : 0);
    scored.push({ r, score });
  }
  scored.sort((a, b) => b.score - a.score);
  const seen = new Set(), out = [];
  for (const s of scored) {
    const key = normName(s.r[0] || "");
    if (!key || seen.has(key)) continue; seen.add(key);
    const em2 = eMap[String(s.r[0] || "").toLowerCase()] || {};
    const elo = em2.elo == null ? 1350 : em2.elo;
    const email = s.r[11] || "", phone = s.r[12] || "";
    out.push({ name: s.r[0] || "", elo, tier: getTierName(elo),
      enrolledInCategory: enrolledSet.has(key),
      verified: String(s.r[2]).toUpperCase() === "TRUE",
      eligibility: eligibilityOf(elo, false, level),
      verify: { available: String(email).includes("@"), emailMask: maskEmail(email), phoneMask: maskPhone(phone) } });
    if (out.length >= 6) break;
  }
  return out;
}
// Tahap 4: pencarian "email dulu". Email = identitas unik, jadi kecocokan
// email langsung menunjuk satu akun (tanpa fuzzy nama). Data kontak tetap
// TIDAK dibuka di sini — pendaftar harus lolos OTP (kode dikirim ke email itu)
// sebelum profil di-prefill. Hanya mengembalikan info non-sensitif + petunjuk.
async function regLookupEmail(body) {
  const email = String((body && body.email) || "").trim();
  const level = (body && body.level) || "";
  if (!email.includes("@")) return respond(400, { error: "Email tidak valid." });
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const rows = pRes.data.values || [];
  const ne = normEmailLc(email);
  const r = rows.find((x) => normEmailLc(x[11]) === ne);
  if (!r) return respond(200, { found: false });
  const name = r[0] || "";
  const em = eMap[name.toLowerCase()] || {}; const elo = em.elo == null ? 1350 : em.elo;
  let enrolled = false;
  if (body && body.eventId && body.category) {
    const formId = regFormIdForEvent(body.eventId);
    const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
    for (const rr of (rRes.data.values || [])) {
      if (rr[1] !== formId) continue;
      const st = rr[10] || ""; if (st === "rejected" || st === "cancelled") continue;
      let d = {}; try { d = JSON.parse(rr[8] || "{}"); } catch (e) {}
      if ((d.category || rr[9]) !== body.category) continue;
      const names = [d.player1 && d.player1.name, d.player2 && d.player2.name].map((x) => normName(x || ""));
      if (names.includes(normName(name))) { enrolled = true; break; }
    }
  }
  return respond(200, { found: true, name, elo, tier: getTierName(elo),
    verified: String(r[2]).toUpperCase() === "TRUE", enrolledInCategory: enrolled,
    eligibility: eligibilityOf(elo, false, level), emailMask: maskEmail(email) });
}
async function regCheckPlayer(body) {
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const rows = pRes.data.values || [];
  const level = (body && body.level) || "";
  // Himpunan pemain yang sudah terdaftar di kategori ini (penanda dobel).
  const enrolledSet = new Set();
  if (body && body.eventId && body.category) {
    const formId = regFormIdForEvent(body.eventId);
    const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
    for (const r of (rRes.data.values || [])) {
      if (r[1] !== formId) continue;
      const st = r[10] || ""; if (st === "rejected" || st === "cancelled") continue;
      let d = {}; try { d = JSON.parse(r[8] || "{}"); } catch (e) {}
      if ((d.category || r[9]) !== body.category) continue;
      [d.player1 && d.player1.name, d.player2 && d.player2.name].forEach((x) => { const n = normName(x || ""); if (n) enrolledSet.add(n); });
    }
  }
  const candidates = regNameCandidates(rows, eMap, (body && body.name) || "", level, enrolledSet);
  return respond(200, { found: candidates.length > 0, candidates });
}
// Penyamaran PII untuk pratinjau sebelum verifikasi.
function maskEmail(e) {
  const s = String(e || "").trim();
  const at = s.indexOf("@");
  if (at < 1) return "";
  const user = s.slice(0, at), dom = s.slice(at + 1);
  const head = user.slice(0, Math.min(2, user.length));
  return head + "•".repeat(Math.max(2, user.length - head.length)) + "@" + dom;
}
function maskPhone(p) {
  const d = String(p || "").replace(/\D/g, "");
  if (d.length < 4) return "";
  return d.slice(0, 3) + "•".repeat(Math.max(2, d.length - 5)) + d.slice(-2);
}
// Profil PUBLIK saja (tampil di passport/rankings) — TANPA email/HP. Dipakai
// saat nama cocok tapi tak ada email terdaftar: pendaftar boleh memakai profil
// (identitas/ELO tetap tertaut) lalu mengisi kontaknya sendiri, tanpa OTP
// (tak ada data kontak sensitif yang perlu dilindungi).
async function regProfileBasic(body) {
  const name = String((body && body.name) || "").trim();
  if (!name) return respond(400, { error: "Nama wajib." });
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const hit = regLookupPlayer(pRes.data.values || [], eMap, { name });
  if (!hit) return respond(200, { found: false });
  const pf = hit.profile || {};
  return respond(200, { found: true, profile: { name: hit.name, alias: pf.alias || "", gender: pf.gender || "",
    region: pf.region || "", photoUrl: pf.photoUrl || "", elo: hit.elo, tier: hit.tier } });
}
// ==============================================================
// IMPOR KONTAK MASSAL — cocokkan {nama,email,no hp} eksternal ke tab Players
// lewat ddSim, lalu isi kolom email(L)/HP(M) yang MASIH KOSONG. Nilai yang
// sudah ada tidak ditimpa (dilaporkan sebagai konflik); baris tak cocok jadi
// pemain baru (ELO awal 1350). Dua fase: preview (klasifikasi) → apply
// (eksekusi sesuai keputusan admin). Gerbang admin (REG_ADMIN_KEY).
// ==============================================================
function normEmailLc(s) { return String(s || "").trim().toLowerCase(); }
function normPhoneDigits(s) { return String(s || "").replace(/\D/g, ""); }
// Isi email(L)/HP(M) profil yang cocok dari data pendaftaran — sel KOSONG saja,
// tidak menimpa, dan tidak menautkan email yang sudah dimiliki pemain lain
// (email = identitas unik). entries: [{canonName, email, phone}].
async function regAttachContacts(sheets, prows, entries) {
  const players = (prows || []).map((r, idx) => ({ row: idx + 2, name: r[0] || "", email: r[11] || "", phone: r[12] || "" }));
  const byName = new Map(); players.forEach((p) => { const k = normName(p.name); if (!byName.has(k)) byName.set(k, p); });
  const emailOwner = new Map(); players.forEach((p) => { const e = normEmailLc(p.email); if (e && !emailOwner.has(e)) emailOwner.set(e, normName(p.name)); });
  const updates = [];
  for (const en of (entries || [])) {
    const tp = byName.get(normName(en.canonName)); if (!tp) continue;
    const email = String(en.email || "").trim(), phone = String(en.phone || "").trim();
    if (email && !String(tp.email).trim()) {
      const nE = normEmailLc(email);
      if (!emailOwner.has(nE)) { updates.push({ range: `${TABS.players}!L${tp.row}`, values: [[email]] }); emailOwner.set(nE, normName(tp.name)); tp.email = email; }
    }
    if (phone && !String(tp.phone).trim()) { updates.push({ range: `${TABS.players}!M${tp.row}`, values: [[phone]] }); tp.phone = phone; }
  }
  if (updates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: updates } });
}
// Statistik cakupan kontak: berapa pemain sudah punya email/HP, berapa
// terverifikasi, dan email mana yang dipakai lebih dari satu pemain (harus
// digabung karena email = identitas unik). Nama pemain tanpa email dikembalikan
// (nama publik) agar admin bisa mengejar kelengkapannya. Gerbang admin.
const NEED_SUPER = respond(403, { error: "Perlu login superadmin." });
async function regImportCoverage(body) {
  if (!isSuperadmin(body)) return NEED_SUPER;
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const rows = (pRes.data.values || []).filter((r) => r[0]);
  let withEmail = 0, withPhone = 0, verified = 0;
  const emailMap = new Map(); const noEmail = [];
  for (const r of rows) {
    const name = r[0] || "", email = String(r[11] || "").trim(), phone = String(r[12] || "").trim();
    if (email) { withEmail++; const k = normEmailLc(email);
      const em = eMap[String(name).toLowerCase()] || {}; const elo = em.elo == null ? 1350 : em.elo;
      if (!emailMap.has(k)) emailMap.set(k, []);
      emailMap.get(k).push({ name, elo, tier: getTierName(elo), matches: em.matches || 0, verified: String(r[2]).toUpperCase() === "TRUE" });
    }
    else noEmail.push(name);
    if (phone) withPhone++;
    if (String(r[2]).toUpperCase() === "TRUE") verified++;
  }
  const total = rows.length;
  const duplicates = [...emailMap.entries()].filter(([, ns]) => ns.length > 1)
    .map(([email, players]) => ({ email, players: players.slice().sort((a, b) => (b.matches - a.matches) || (b.elo - a.elo)), count: players.length }))
    .sort((a, b) => b.count - a.count);
  return respond(200, { total, withEmail, withoutEmail: total - withEmail, withPhone, verified,
    coveragePct: total ? Math.round(withEmail / total * 100) : 0, phonePct: total ? Math.round(withPhone / total * 100) : 0,
    verifiedPct: total ? Math.round(verified / total * 100) : 0,
    duplicates, duplicateEmailCount: duplicates.length, duplicatePlayerCount: duplicates.reduce((s, d) => s + d.count, 0),
    noEmailNames: noEmail });
}
// Gabungkan akun yang BERBAGI email menjadi satu identitas. Aman: hanya
// memproses bila canonical + semua alias benar-benar memiliki email yang sama
// (email = identitas unik). Riwayat ELO & registrasi dipindah ke canonical,
// baris alias di Players dihapus (memakai ddMerge).
async function regImportMergeEmail(body) {
  if (!isSuperadmin(body)) return NEED_SUPER;
  const canonical = String((body && body.canonical) || "").trim();
  const aliases = Array.isArray(body && body.aliases) ? body.aliases.map((a) => String(a || "").trim()).filter(Boolean) : [];
  if (!canonical || !aliases.length) return respond(400, { error: "canonical & aliases wajib." });
  const sheets = getSheets();
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const rows = pRes.data.values || [];
  const emailOf = (nm) => { const r = rows.find((x) => normName(x[0]) === normName(nm)); return r ? normEmailLc(r[11]) : null; };
  const cEmail = emailOf(canonical);
  if (!cEmail) return respond(400, { error: `Pemain kanonik "${canonical}" tidak punya email.` });
  for (const a of aliases) {
    const ae = emailOf(a);
    if (ae === null) return respond(400, { error: `Pemain "${a}" tidak ditemukan.` });
    if (ae !== cEmail) return respond(400, { error: `"${a}" tidak berbagi email yang sama — batal demi keamanan.` });
  }
  return await ddMerge({ canonical, aliases }); // rebind ELO_Log + Registrations, hapus baris alias
}
async function regImportPreview(body) {
  if (!isSuperadmin(body)) return NEED_SUPER;
  const rows = Array.isArray(body && body.rows) ? body.rows : [];
  const sheets = getSheets();
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const players = (pRes.data.values || []).map((r, idx) => ({ row: idx + 2, name: r[0] || "", email: r[11] || "", phone: r[12] || "" }));
  const emailOwner = new Map(); players.forEach((p) => { const e = normEmailLc(p.email); if (e && !emailOwner.has(e)) emailOwner.set(e, p.name); });
  const out = rows.map((row, i) => {
    const name = String(row.name || "").trim(), email = String(row.email || "").trim(), phone = String(row.phone || "").trim();
    if (!name) return { i, name, email, phone, status: "invalid", candidates: [] };
    const scored = players.map((p) => ({ p, s: ddSim(name, p.name) })).filter((x) => x.s >= 0.6).sort((a, b) => b.s - a.s).slice(0, 5);
    const best = scored[0];
    const status = best && best.s >= 0.92 ? "auto" : (best && best.s >= 0.75 ? "review" : "new");
    const candidates = scored.map((x) => ({ name: x.p.name, score: Math.round(x.s * 100) / 100,
      hasEmail: !!String(x.p.email).trim(), hasPhone: !!String(x.p.phone).trim(),
      emailConflict: !!(email && String(x.p.email).trim() && normEmailLc(x.p.email) !== normEmailLc(email)),
      phoneConflict: !!(phone && String(x.p.phone).trim() && normPhoneDigits(x.p.phone) !== normPhoneDigits(phone)) }));
    // Email = identitas unik: siapa yang SUDAH memakai email impor ini?
    const owner = email ? (emailOwner.get(normEmailLc(email)) || null) : null;
    const emailTakenBy = (owner && (!best || normName(owner) !== normName(best.p.name))) ? owner : null;
    return { i, name, email, phone, status, target: best ? best.p.name : null, candidates, emailTakenBy };
  });
  const summary = { total: rows.length,
    auto: out.filter((r) => r.status === "auto").length,
    review: out.filter((r) => r.status === "review").length,
    "new": out.filter((r) => r.status === "new").length,
    invalid: out.filter((r) => r.status === "invalid").length };
  return respond(200, { summary, rows: out });
}
async function regImportApply(body) {
  if (!isSuperadmin(body)) return NEED_SUPER;
  const decisions = Array.isArray(body && body.decisions) ? body.decisions : [];
  const sheets = getSheets();
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const players = (pRes.data.values || []).map((r, idx) => ({ row: idx + 2, name: r[0] || "", email: r[11] || "", phone: r[12] || "" }));
  const byName = new Map(); players.forEach((p) => { const k = normName(p.name); if (!byName.has(k)) byName.set(k, p); });
  // Peta kepemilikan email (email = identitas UNIK) → nama-normal pemilik.
  const emailOwner = new Map(); players.forEach((p) => { const e = normEmailLc(p.email); if (e && !emailOwner.has(e)) emailOwner.set(e, normName(p.name)); });
  const updates = [], newPlayers = [], newElo = [], now = new Date().toISOString();
  const res = { updated: 0, created: 0, skipped: 0, filledEmail: 0, filledPhone: 0, conflicts: [], noEmailSkipped: [] };
  for (const d of decisions) {
    const name = String((d && d.name) || "").trim(), email = String((d && d.email) || "").trim(), phone = String((d && d.phone) || "").trim();
    const action = (d && d.action) || "skip";
    if (action === "skip" || !name) { res.skipped++; continue; }
    if (action === "new") {
      // Tahap 5: pemain baru WAJIB email (email = identitas unik).
      if (!/.+@.+\..+/.test(email)) { res.skipped++; res.noEmailSkipped.push(name); continue; }
      // Uniqueness: email sudah dimiliki pemain lain → jangan buat duplikat identitas.
      const nE = normEmailLc(email);
      if (nE && emailOwner.has(nE)) { res.skipped++; res.conflicts.push({ name, field: "email", existing: "dipakai: " + (emailOwner.get(nE) || ""), incoming: email }); continue; }
      newPlayers.push([name, "", "FALSE", name, "M", "", "", "", now, "", "", email, phone]);
      newElo.push(["INITIAL", name, 1350, 0, 0, 0, now]);
      if (nE) emailOwner.set(nE, normName(name));
      res.created++;
      continue;
    }
    // action === "update": isi hanya sel yang kosong; jangan timpa.
    const tp = byName.get(normName((d && d.target) || name));
    if (!tp) { res.skipped++; continue; }
    if (email) {
      const nE = normEmailLc(email);
      if (!String(tp.email).trim()) {
        if (nE && emailOwner.has(nE) && emailOwner.get(nE) !== normName(tp.name)) {
          res.conflicts.push({ name: tp.name, field: "email", existing: "dipakai pemain lain: " + (emailOwner.get(nE) || ""), incoming: email });
        } else { updates.push({ range: `${TABS.players}!L${tp.row}`, values: [[email]] }); tp.email = email; if (nE) emailOwner.set(nE, normName(tp.name)); res.filledEmail++; }
      }
      else if (normEmailLc(tp.email) !== normEmailLc(email)) res.conflicts.push({ name: tp.name, field: "email", existing: tp.email, incoming: email });
    }
    if (phone) {
      if (!String(tp.phone).trim()) { updates.push({ range: `${TABS.players}!M${tp.row}`, values: [[phone]] }); tp.phone = phone; res.filledPhone++; }
      else if (normPhoneDigits(tp.phone) !== normPhoneDigits(phone)) res.conflicts.push({ name: tp.name, field: "phone", existing: tp.phone, incoming: phone });
    }
    res.updated++;
  }
  if (updates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: updates } });
  if (newPlayers.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:M`, valueInputOption: "USER_ENTERED", requestBody: { values: newPlayers } });
  if (newElo.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: newElo } });
  return respond(200, res);
}
// ==============================================================
// VERIFIKASI OTP — buka profil Trekkr (termasuk kontak sensitif) hanya setelah
// pemilik memasukkan kode yang dikirim ke email terdaftar. Memakai tab
// reg_claims (status "otp"). OTP berhasil MENANDAI profil terverifikasi
// (Players col C=TRUE + email di col L) — bukti kepemilikan email (Tahap 2).
// ==============================================================
async function regVerifyStart(body) {
  const name = String((body && body.name) || "").trim();
  const eventId = String((body && body.eventId) || "").trim();
  if (!name) return respond(400, { error: "Nama pemain wajib." });
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const hit = regLookupPlayer(pRes.data.values || [], eMap, { name });
  const email = hit && hit.profile ? String(hit.profile.email || "").trim() : "";
  if (!hit || !email.includes("@"))
    return respond(200, { available: false, message: "Tidak ada email terdaftar untuk profil ini. Silakan pilih Buat baru." });
  await ensureRegTabs(sheets);
  const code = String(Math.floor(100000 + Math.random() * 900000)); // 6 digit
  const now = Date.now();
  const OTP_TTL_MS = 24 * 3600 * 1000; // berlaku 24 jam
  const expires = new Date(now + OTP_TTL_MS).toISOString();
  // RAW agar Google Sheets TIDAK memformat ulang kode (mis. jadi "123,456")
  // atau memotong tanggal ISO menjadi date-only (yang bikin kode dianggap
  // kedaluwarsa saat dibaca kembali). Simpan apa adanya sebagai teks.
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!A:H`, valueInputOption: "RAW",
    requestBody: { values: [[code, hit.name, email, eventId, "otp", new Date(now).toISOString(), expires, ""]] } });
  const html = regEmailShell("Verification code", `
    <p>Hi <b>${escHtml(hit.name)}</b>, use this code to unlock your profile details for the tournament registration:</p>
    <p style="font-size:30px;font-weight:800;letter-spacing:6px;color:#0F172A;background:#F1F5F9;border:2px solid #0F172A;border-radius:10px;padding:14px 18px;text-align:center;margin:14px 0">${code}</p>
    <p style="color:#64748b;font-size:13px">The code is valid for 24 hours. If you are not registering for a tournament, you can ignore this email.</p>`);
  try {
    await sendBrevoEmail(email, "Your verification code — TurnamenPadel", html);
    return respond(200, { available: true, sent: true, emailMask: maskEmail(email) });
  } catch (e) {
    return respond(200, { available: true, sent: false, emailMask: maskEmail(email), message: e.message });
  }
}
async function regVerifyConfirm(body) {
  const name = String((body && body.name) || "").trim();
  const code = String((body && body.code) || "").replace(/\D/g, "");
  if (!name || !code) return respond(400, { error: "Nama & kode wajib." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const cRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!A2:H` });
  const rows = cRes.data.values || [];
  const nm = normName(name);
  // Cocokkan berdasarkan KODE (rahasia yang dikirim ke email pemilik). Kode
  // dibersihkan dari non-digit di kedua sisi agar tahan format Sheets. Nama
  // yang diketik bisa berupa nama mirip (fuzzy), jadi nama TIDAK dijadikan
  // syarat wajib — hanya sebagai tie-breaker. Baris yang cocok memberi nama
  // kanonik (r[1]) untuk mengambil profil.
  let match = -1;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if ((r[4] || "") !== "otp") continue;
    if (String(r[0] || "").replace(/\D/g, "") !== code) continue;
    if (r[6]) { const t = Date.parse(r[6]); if (!isNaN(t) && Date.now() > t) continue; }
    if (match < 0 || normName(r[1] || "") === nm) match = i; // utamakan nama yang sama
  }
  if (match < 0) return respond(400, { error: "Kode salah atau kedaluwarsa." });
  const canonName = rows[match][1] || name;
  // Tandai terpakai (RAW, konsisten dengan penyimpanan).
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!E${match + 2}:H${match + 2}`,
    valueInputOption: "RAW", requestBody: { values: [["otp_used", rows[match][5] || "", rows[match][6] || "", new Date().toISOString()]] } });
  // Ambil profil lengkap sekarang (setelah verifikasi berhasil), memakai nama kanonik.
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const hit = regLookupPlayer(pRes.data.values || [], eMap, { name: canonName });
  if (!hit) return respond(404, { error: "Profil tidak ditemukan." });
  // Tahap 2: OTP berhasil = bukti kepemilikan email → tandai profil TERVERIFIKASI
  // (Players col C=TRUE, col L=email). Best-effort; tak mematahkan verifikasi.
  try { if (hit.profile && hit.profile.email) await regMarkPlayerClaimed(sheets, hit.name, hit.profile.email); } catch (e) { console.error("mark verified:", e && e.message); }
  return respond(200, { verified: true, emailVerified: true, profile: hit.profile });
}

// ==============================================================
// CLAIM PROFIL saat pendaftaran — verifikasi via email (async, non-blocking).
// Konfirmasi HANYA menandai player.verified + player.claim_email (seperti
// claimProfile). Tidak menyentuh player_auth / profile_claims.
// ==============================================================
const REG_PUBLIC_BASE = (process.env.REG_PUBLIC_BASE || "https://turnamenpadel.com").replace(/\/+$/, "");
// Kirim email ke beberapa penerima, best-effort (tak pernah mematahkan alur).
async function regNotify(emails, subject, html) {
  const list = [...new Set((emails || []).filter((e) => e && String(e).includes("@")))];
  let sent = 0;
  await Promise.allSettled(list.map(async (to) => { try { await sendBrevoEmail(to, subject, html); sent++; } catch (e) {} }));
  return sent;
}
// Gerbang admin untuk endpoint kurasi/PII. Terbuka bila REG_ADMIN_KEY belum
// di-set (kompat); begitu di-set, endpoint sensitif butuh key yang cocok.
function regAdminOk(provided) {
  const need = String(process.env.REG_ADMIN_KEY || "").trim();
  if (!need) return true;
  return String(provided || "").trim() === need;
}
// Gerbang gabungan: terima token SUPERADMIN terverifikasi ATAU kunci bersama
// (REG_ADMIN_KEY). Mendukung migrasi bertahap dari kunci ke login superadmin —
// token diprioritaskan, kunci tetap jalan sebagai fallback.
function regGateOk(body, params) {
  if (isSuperadmin(body, params)) return true;
  const key = (params && params.key) || (body && body.adminKey) || (body && body.key) || "";
  return regAdminOk(key);
}
// Daftar event yang diizinkan untuk event_admin (disimpan di kolom venue,
// dipisah koma/titik-koma).
function eventListOf(v) { return String(v || "").split(/[,;]+/).map((s) => s.trim()).filter(Boolean); }
// Gerbang dashboard admin per-event (/admin): superadmin (semua event) ATAU
// event_admin YANG event-nya diizinkan ATAU kunci. Alat superadmin lain tetap
// superadmin-only.
function regEventScopeOk(body, params, eventId) {
  const p = authPrincipal(body, params);
  if (p) { const r = String(p.r || "").toLowerCase();
    if (r === "superadmin") return true;
    if (r === "event_admin") return eventListOf(p.v).includes(String(eventId)); }
  const key = (params && params.key) || (body && body.adminKey) || (body && body.key) || "";
  return regAdminOk(key);
}
const REG_UNAUTH = respond(401, { error: "Butuh login superadmin atau kunci admin." });
// Batas waktu (datetime-local tanpa zona) diperlakukan sebagai Asia/Jakarta (+07:00).
function regDeadlineMs(iso) {
  const s = String(iso || "").trim();
  if (!s) return null;
  const naive = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2})?$/.test(s);
  const t = Date.parse(naive ? s + "+07:00" : s);
  return isNaN(t) ? null : t;
}
function regEmailShell(title, bodyHtml) {
  return `<div style="font-family:sans-serif;max-width:480px;margin:auto">
    <div style="background:#0A0A0B;color:#fff;padding:14px 18px;font-weight:800;font-size:18px">turnamen<span style="color:#FF6A00">.</span>padel</div>
    <div style="padding:18px"><h2 style="color:#FF6A00;margin:0 0 10px">${escHtml(title)}</h2>${bodyHtml}</div></div>`;
}
// Create a profile-claim token row (reg_claims) and return the claim URL,
// WITHOUT sending an email. Used to embed a verify link in the approval email
// so brand-new players verify their Trekkr profile without a separate email.
async function regCreateClaimToken(sheets, playerName, email, eventId) {
  const token = require("crypto").randomBytes(16).toString("hex");
  const now = Date.now();
  const expires = new Date(now + 7 * 24 * 3600 * 1000).toISOString();
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!A:H`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[token, playerName, email, eventId, "pending", new Date(now).toISOString(), expires, ""]] } });
  return `${REG_PUBLIC_BASE}/klaim?token=${token}`;
}
async function regClaimStart(body) {
  const playerName = String((body && body.playerName) || "").trim();
  const email = String((body && body.email) || "").trim();
  const eventId = String((body && body.eventId) || "").trim();
  if (!playerName || !email) return respond(400, { error: "Nama pemain & email wajib." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const token = require("crypto").randomBytes(16).toString("hex");
  const now = Date.now();
  const expires = new Date(now + 24 * 3600 * 1000).toISOString();
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!A:H`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[token, playerName, email, eventId, "pending", new Date(now).toISOString(), expires, ""]] } });
  const link = `${REG_PUBLIC_BASE}/klaim?token=${token}`;
  const html = `<div style="font-family:sans-serif;max-width:480px;margin:auto">
    <h2 style="color:#FF6A00">Confirm your profile claim</h2>
    <p>Hi <b>${escHtml(playerName)}</b>, someone asked to claim the Trekkr profile in your name during a tournament registration.</p>
    <p>If this was you, click to confirm:</p>
    <p><a href="${link}" style="display:inline-block;background:#FF6A00;color:#0A0A0B;font-weight:700;text-decoration:none;padding:12px 20px;border-radius:8px">Confirm claim →</a></p>
    <p style="color:#888;font-size:12px">This link is valid for 24 hours. If this wasn't you, you can ignore this email.</p></div>`;
  try {
    await sendBrevoEmail(email, "Confirm your profile claim — TurnamenPadel", html);
    return respond(200, { sent: true });
  } catch (e) {
    // Token tetap tersimpan; sampaikan bahwa email belum terkirim.
    return respond(200, { sent: false, message: e.message });
  }
}
async function regMarkPlayerClaimed(sheets, name, email) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const rows = res.data.values || [];
  const idx = rows.findIndex((r) => String(r[0] || "").toLowerCase() === String(name || "").toLowerCase());
  if (idx < 0) return false;
  const sr = idx + 2;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.players}!C${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [["TRUE"]] } });
  if (email) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.players}!L${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[email]] } });
  return true;
}
async function regClaimConfirm(body) {
  const token = String((body && body.token) || "").trim();
  if (!token) return respond(400, { error: "Token tidak ada." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!A2:H` });
  const rows = res.data.values || [];
  const idx = rows.findIndex((r) => r[0] === token);
  if (idx < 0) return respond(404, { error: "Link tidak valid." });
  const row = rows[idx], sr = idx + 2;
  const status = row[4] || "pending";
  if (status === "confirmed") return respond(200, { success: true, already: true, playerName: row[1] || "" });
  if (row[6] && Date.now() > Date.parse(row[6])) {
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!E${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [["expired"]] } });
    return respond(410, { error: "Link kedaluwarsa. Ajukan klaim lagi." });
  }
  try { await regMarkPlayerClaimed(sheets, row[1], row[2]); } catch (e) { console.error("mark claimed:", e.message); }
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_claims}!E${sr}:H${sr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [["confirmed", row[5] || "", row[6] || "", new Date().toISOString()]] } });
  return respond(200, { success: true, playerName: row[1] || "" });
}

// ==============================================================
// KURASI (Fase 5): daftar pendaftar, roster+blast, appeal, keputusan, finalisasi.
// ==============================================================
function regParseReg(r) {
  let d = {}; try { d = JSON.parse(r[8] || "{}"); } catch (e) {}
  return { regId: r[0], formId: r[1], timestamp: r[2], team: r[3], phone: r[5], photoUrl: r[6],
    paymentProofUrl: r[7], category: d.category || r[9] || "", status: r[10] || "received", data: d };
}
async function regUpdateFormConfig(sheets, formRowIdx, config) {
  const sr = formRowIdx + 2;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!E${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[JSON.stringify(config)]] } });
}
async function regUpdateRegStatus(sheets, regRowIdx, status, dataObj) {
  const sr = regRowIdx + 2;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!K${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[status]] } });
  if (dataObj) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!I${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[JSON.stringify(dataObj)]] } });
}
async function regEventRegistrations(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const [res, pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  // Enrich each player with their Trekkr photo + current level (elo/tier).
  const photoByName = {};
  for (const pr of (pRes.data.values || [])) { const nm = normName(pr[0] || ""); if (nm && pr[6]) photoByName[nm] = pr[6]; }
  const eMap = ddEloMap(eRes.data.values || []);
  const enrich = (p) => {
    if (!p) return;
    const canon = (p.match && p.match.name) || p.name || "";
    const em = eMap[String(canon).trim().toLowerCase()];
    const elo = em ? em.elo : ((p.match && p.match.elo != null) ? p.match.elo : null);
    p.photoUrl = photoByName[normName(canon)] || driveThumb(p.photoUrl) || "";
    if (elo != null) { p.elo = elo; p.tier = getTierName(elo); }
    else if (p.match && p.match.tier) { p.tier = p.match.tier; }
  };
  const list = (res.data.values || []).filter((r) => r[1] === formId).map(regParseReg);
  for (const reg of list) { if (reg.data) { enrich(reg.data.player1); enrich(reg.data.player2); } }
  // Yellow flag: a player whose CURRENT Trekkr ELO is outside the chosen category's
  // level band (above the ceiling or below the floor). Additive field `fit`.
  let cats = {};
  try { const frow = await regFindFormRow(sheets, formId); cats = (JSON.parse((frow && frow[4]) || "{}").categories) || {}; } catch (e) {}
  for (const reg of list) {
    const lvl = (cats[reg.category] && cats[reg.category].level) || (reg.data && reg.data.level) || "";
    const b = levelBounds(lvl);
    const reasons = [];
    [reg.data && reg.data.player1, reg.data && reg.data.player2].forEach((p) => {
      if (!p || !p.name || p.elo == null) return;
      if (b.ceiling != null && p.elo > b.ceiling) reasons.push(`${p.name}: ${p.tier || ""} ${p.elo} — di atas level kategori (maks ${b.ceiling})`);
      else if (b.floor != null && p.elo < b.floor) reasons.push(`${p.name}: ${p.tier || ""} ${p.elo} — di bawah level kategori (min ${b.floor})`);
    });
    reg.fit = { flag: reasons.length > 0, reasons };
  }
  return respond(200, { registrations: list, count: list.length });
}
// Kirim roster ke semua peserta (email) + buat/roster token. Best-effort email.
// Format ISO datetime-local → teks Indonesia ringkas ("4 Okt 2026 · 23:59").
function formatDeadlineEN(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(String(iso || "").trim());
  if (!m) return String(iso || "");
  const mon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const dow = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"][new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay()];
  return `${dow}, ${parseInt(m[3], 10)} ${mon[+m[2] - 1]} ${m[1]} · ${m[4]}:${m[5]} WIB`;
}
function formatDeadlineID(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(String(iso || "").trim());
  if (!m) return String(iso || "");
  const mon = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
  return parseInt(m[3], 10) + " " + mon[parseInt(m[2], 10) - 1] + " " + m[1] + " · " + m[4] + ":" + m[5];
}
// Atur/perpanjang batas waktu appeal (event_admin/superadmin). Menyimpan ISO
// (auto-tutup) + teks tampilan. Memastikan rosterToken ada agar link tetap sah.
async function regSetAppealDeadline(eventId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res0 = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const forms = res0.data.values || [];
  const idx = forms.findIndex((x) => x[0] === regFormIdForEvent(eventId));
  if (idx < 0) return respond(404, { error: "Formulir pendaftaran belum dibuat untuk event ini." });
  let config = {}; try { config = JSON.parse(forms[idx][4] || "{}"); } catch (e) {}
  config.timeline = config.timeline || {};
  const iso = String((body && body.iso) || "").trim();
  const text = (body && body.text) ? String(body.text) : (iso ? formatDeadlineID(iso) : "");
  const cat = String((body && body.category) || "").trim();
  const rulesOnly = body && body.rules !== undefined && body.iso === undefined;
  if (cat) {
    // Per-category appeal window: each category runs its own appeal on its own schedule.
    config.appealByCat = config.appealByCat || {};
    const patch = rulesOnly ? {} : { deadlineISO: iso, deadline: text };
    // Eligibility rules shown in the appeal email & roster page (differ per event and category).
    if (body && body.rules !== undefined) patch.rules = String(body.rules || "").slice(0, 3000);
    config.appealByCat[cat] = Object.assign({}, config.appealByCat[cat], patch);
  } else if (rulesOnly) {
    return respond(400, { error: "Pilih kategori untuk rules." });
  } else {
    config.timeline.appealDeadlineISO = iso;
    config.timeline.appealDeadline = text;
  }
  if (!config.rosterToken) config.rosterToken = require("crypto").randomBytes(9).toString("hex");
  await regUpdateFormConfig(sheets, idx, config);
  const dms = regDeadlineMs(iso);
  return respond(200, { success: true, category: cat || null, appealDeadlineISO: iso, appealDeadline: text, appealOpen: dms ? (Date.now() < dms) : true });
}
// Appeal window for one category: its own deadline if set, else the event-wide one.
function regAppealWindow(config, cat) {
  const c = (cat && config.appealByCat && config.appealByCat[cat]) || null;
  if (c && c.deadlineISO !== undefined) return { iso: c.deadlineISO || "", text: c.deadline || "" };
  const tl = config.timeline || {};
  return { iso: tl.appealDeadlineISO || "", text: tl.appealDeadline || "" };
}
// Eligibility rules for a category's appeal: the admin's own text if set, else built
// from the category requirement + the event's eligibility text.
function regAppealRules(config, cat) {
  const a = (cat && config.appealByCat && config.appealByCat[cat]) || {};
  if (a.rules !== undefined && String(a.rules).trim()) return String(a.rules).trim();
  const c = (config.categories || {})[cat] || {};
  return [c.req ? "Category requirement: " + c.req : "", String(config.eligibility || "").trim()].filter(Boolean).join("\n");
}
// Rules are shown exactly as the committee typed them (their own bullets, numbering,
// headings and blank lines) — no automatic list formatting.
function regRulesHtml(rules) {
  const text = String(rules || "").replace(/\r/g, "").trim();
  if (!text) return "";
  return `<div style="background:#f6f7f9;border:1px solid #e3e5e8;border-radius:8px;padding:10px 12px;margin:12px 0">
        <div style="font-size:12px;font-weight:700;letter-spacing:.04em;text-transform:uppercase;color:#555;margin-bottom:6px">Eligibility rules for this category</div>
        <div style="font-size:13px;line-height:1.55;color:#222;white-space:pre-line">${escHtml(text)}</div>
        <div style="font-size:12px;color:#666;margin-top:8px">Only file an appeal if a team breaks the rules above, and include proof.</div></div>`;
}
// Human-readable category for participant-facing emails: expand the stored code
// + level into e.g. "Men's Doubles · Upper Beginner" (not the raw "MD").
function regCatDisplay(catObj) {
  if (!catObj) return "";
  return [achCatLabel(catObj.label || ""), achLevelLabel(catObj.level || "")].filter(Boolean).join(" · ") || String(catObj.label || "");
}
function regRosterEmail(eventName, catLabel, link, deadline, rules) {
  const subject = `Player roster — ${eventName}${catLabel ? " · " + catLabel : ""}`;
  const html = `<div style="font-family:sans-serif;max-width:480px;margin:auto">
      <h2 style="color:#FF6A00">Player roster — ${escHtml(eventName)}</h2>
      ${catLabel ? `<p style="margin:0 0 8px"><b>Category: ${escHtml(catLabel)}</b></p>` : ""}
      <p>Here is the provisional roster for your category. Please review the other teams; if you believe a team does not fit this level, you can file an <b>appeal</b> with proof.</p>
      ${regRulesHtml(rules)}
      <p><a href="${link}" style="display:inline-block;background:#FF6A00;color:#0A0A0B;font-weight:700;text-decoration:none;padding:12px 20px;border-radius:8px">View roster &amp; file an appeal →</a></p>
      ${deadline ? `<p style="background:#fff4e8;border:1px solid #ffd7ad;border-radius:8px;padding:10px 12px;font-size:13px">⏳ Appeal deadline: <b>${escHtml(deadline)}</b>. After that the roster is locked as final and drawn into groups.</p>` : ""}</div>`;
  return { subject, html };
}
// Send the roster + appeal invitation. body.category = one category only (each category
// runs its appeal separately); body.preview = return the email without sending;
// body.testEmail = send the sample to that address only.
async function regRosterBlast(eventId, body) {
  const b = body || {};
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res0 = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.reg_forms}!A2:G` });
  const forms = res0.data.values || [];
  const idx = forms.findIndex((x) => x[0] === regFormIdForEvent(eventId));
  if (idx < 0) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(forms[idx][4] || "{}"); } catch (e) {}
  const onlyCat = String(b.category || "").trim();
  const cats = config.categories || {};
  if (onlyCat && !cats[onlyCat]) return respond(400, { error: "Kategori tidak ditemukan." });
  const catLabelOf = (c) => regCatDisplay(cats[c]);
  const isDry = !!b.preview || !!b.testEmail;
  if (!config.rosterToken) { config.rosterToken = require("crypto").randomBytes(9).toString("hex"); await regUpdateFormConfig(sheets, idx, config); }
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const regs = (rRes.data.values || []).filter((r) => r[1] === regFormIdForEvent(eventId)).map(regParseReg)
    .filter((r) => r.status !== "rejected" && r.status !== "cancelled" && (!onlyCat || r.category === onlyCat));
  const recipients = []; // {email, category}
  for (const r of regs) {
    const e1 = r.data.player1 && r.data.player1.email, e2 = r.data.player2 && r.data.player2.email;
    if (e1) recipients.push({ email: e1, category: r.category });
    if (e2) recipients.push({ email: e2, category: r.category });
  }
  const cfgName = forms[idx][1] || "";
  const build = (cat) => {
    const link = `${REG_PUBLIC_BASE}/roster/${encodeURIComponent(eventId)}?t=${config.rosterToken}&c=${encodeURIComponent(cat)}`;
    const w = regAppealWindow(config, cat);
    return regRosterEmail(cfgName, catLabelOf(cat), link, w.iso ? formatDeadlineEN(w.iso) : w.text, regAppealRules(config, cat));
  };
  const sampleCat = onlyCat || (recipients[0] && recipients[0].category) || Object.keys(cats)[0] || "";
  if (b.preview) {
    const m = build(sampleCat);
    return respond(200, { success: true, preview: true, subject: m.subject, html: m.html, recipients: recipients.length, category: sampleCat });
  }
  if (b.testEmail) {
    const to = String(b.testEmail).trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) return respond(400, { error: "Email tes tidak valid." });
    const m = build(sampleCat);
    await sendBrevoEmail(to, "[TES] " + m.subject, m.html);
    return respond(200, { success: true, test: true, sentTo: to, category: sampleCat });
  }
  let sent = 0;
  await Promise.allSettled(recipients.slice(0, 400).map(async (rc) => {
    const m = build(rc.category);
    try { await sendBrevoEmail(rc.email, m.subject, m.html); sent++; } catch (e) {}
  }));
  // Remember when each category was invited (shown in the admin appeal panel).
  const now = new Date().toISOString();
  config.appealByCat = config.appealByCat || {};
  const touched = onlyCat ? [onlyCat] : [...new Set(recipients.map((r) => r.category))];
  touched.forEach((c) => { config.appealByCat[c] = Object.assign({}, config.appealByCat[c], { invitedAt: now, invited: recipients.filter((r) => r.category === c).length }); });
  await regUpdateFormConfig(sheets, idx, config);
  return respond(200, { success: true, rosterToken: config.rosterToken, category: onlyCat || null, recipients: recipients.length, sent });
}
async function regRoster(eventId, params) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const frow = await regFindFormRow(sheets, regFormIdForEvent(eventId));
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const token = (params && params.t) || "";
  if (!config.rosterToken || token !== config.rosterToken) return respond(403, { error: "Link roster tidak valid." });
  const cats = config.categories || {};
  const [rRes, pRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
  ]);
  // Trekkr profile photos (Supabase Storage — render reliably), by normalized
  // name. Preferred over the registrant's Google-Form upload, whose Drive viewer
  // link does not render in an <img>; the form link falls back as a thumbnail.
  const profilePhoto = {};
  for (const pr of (pRes.data.values || [])) { const nm = normName(pr[0] || ""); if (nm && pr[6]) profilePhoto[nm] = pr[6]; }
  const regs = (rRes.data.values || []).filter((r) => r[1] === regFormIdForEvent(eventId)).map(regParseReg)
    .filter((r) => r.status !== "rejected" && r.status !== "cancelled" && r.status !== "waitlist");
  const byCat = {};
  for (const r of regs) {
    const pub = (p) => { p = p || {}; const canon = (p.match && p.match.name) || p.name || "";
      return { name: p.name || "", alias: p.nick || "", region: p.region || "", ig: p.ig || "", reclub: p.reclub || "", photoUrl: profilePhoto[normName(canon)] || driveThumb(p.photoUrl) || "" }; };
    (byCat[r.category] = byCat[r.category] || []).push({ regId: r.regId, label: r.team, p1: pub(r.data.player1 || {}), p2: pub(r.data.player2 || {}) });
  }
  const categories = Object.entries(cats).map(([tid, c]) => {
    const w = regAppealWindow(config, tid), ms = regDeadlineMs(w.iso);
    return { tournamentId: tid, label: c.label || "", level: c.level || "", pairs: byCat[tid] || [],
      appealDeadline: w.text, appealOpen: ms ? (Date.now() < ms) : true, appealRules: regAppealRules(config, tid) };
  });
  // Top-level fields follow the category in the link (?c=), else the event-wide window.
  const wTop = regAppealWindow(config, (params && params.c) || "");
  const dms = regDeadlineMs(wTop.iso);
  const appealOpen = dms ? (Date.now() < dms) : true;
  return respond(200, { eventId, name: frow[1] || "", categories,
    appealDeadline: wTop.text, appealOpen });
}
// Public roster: joined players per category (name + photo only, no contact
// data). Powers the public "players who joined" page. No token required.
async function regRosterPublic(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const cats = config.categories || {};
  const [rRes, pRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` }),
  ]);
  // Trekkr profile photos, by normalized name — used as a fallback when a
  // registration has no photo of its own (players who registered by matching
  // an existing Trekkr account keep an empty registration photo).
  const profilePhoto = {};
  for (const pr of (pRes.data.values || [])) {
    const nm = normName(pr[0] || ""); if (nm && pr[6]) profilePhoto[nm] = pr[6];
  }
  // Only committee-approved (or legacy auto-confirmed) pairs count as "joined".
  // Pending/waitlist/rejected/cancelled/invited are not shown publicly.
  const JOINED = new Set(["approved", "received", "imported", "final", "accepted"]);
  const regs = (rRes.data.values || []).filter((r) => r[1] === formId).map(regParseReg)
    .filter((r) => JOINED.has(r.status));
  const byCat = {};
  for (const r of regs) {
    const pub = (p) => {
      p = p || {};
      const canon = (p.match && p.match.name) || p.name || "";
      const photo = profilePhoto[normName(canon)] || driveThumb(p.photoUrl) || "";
      return { name: p.name || "", photoUrl: photo };
    };
    (byCat[r.category] = byCat[r.category] || []).push({ label: r.team, p1: pub(r.data.player1 || {}), p2: pub(r.data.player2 || {}) });
  }
  const categories = Object.entries(cats).map(([tid, c]) => ({ tournamentId: tid, label: c.label || "", level: c.level || "", pairs: byCat[tid] || [] }));
  return respond(200, { eventId, name: frow[1] || "", categories,
    hidePlayers: !!config.hidePlayers,
    theme: config.theme === "nightmode" ? "nightmode" : "daylight" });
}
// Locate a registration row (index into A2:… body) by regId within an event.
async function regFindRegRow(sheets, formId, regId) {
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const ri = rows.findIndex((r) => r[0] === regId && r[1] === formId);
  return { ri, row: ri >= 0 ? rows[ri] : null };
}
// Admin manual approval: mark a pending registration "approved" and email both
// players a congratulations note with the event's important dates (from the
// Important Dates / timeline config) + a heads-up about the WhatsApp group.
async function regApproveRegistration(eventId, body, params) {
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const regId = String((body && body.regId) || "").trim();
  const { ri, row } = await regFindRegRow(sheets, formId, regId);
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  const rp = regParseReg(row);
  const data = rp.data || {};
  const p1 = data.player1 || {}, p2 = data.player2 || {};
  // One-time passport tokens: opening the link in the email runs the Trekkr
  // check/merge/create (regPassportResolve) then redirects to the passport.
  const crypto = require("crypto");
  if (!p1.passportToken) p1.passportToken = crypto.randomBytes(12).toString("hex");
  if (!p2.passportToken) p2.passportToken = crypto.randomBytes(12).toString("hex");
  // Approved → both players become Trekkr players right away (profile, photo,
  // contact, ELO seed), instead of waiting for them to open the email link.
  for (const pl of [p1, p2]) {
    if (!pl.name || pl.passportResolved) continue;
    try { pl.passportResolved = await regResolvePlayer(sheets, pl, data); } catch (e) { console.error("approve → player:", e && e.message); }
  }
  data.player1 = p1; data.player2 = p2;
  await regUpdateRegStatus(sheets, ri, "approved", data);
  // Congratulations email (English) — best-effort.
  try {
    const evName = frow[1] || "";
    const catName = regCatDisplay(config.categories && config.categories[rp.category]) || rp.category || "";
    const tl = config.timeline || {};
    const drow = (lbl, v) => v ? `<tr><td style="padding:4px 14px 4px 0;color:#64748b;white-space:nowrap">${lbl}</td><td style="padding:4px 0;font-weight:700">${escHtml(v)}</td></tr>` : "";
    const dates = [["Registration opens", tl.openStart], ["Registration closes", tl.openEnd], ["Curation starts", tl.curationStart], ["Appeal deadline", tl.appealDeadline], ["Technical Meeting", tl.tmDate], ["Order of play released", tl.oopDate]].map(([l, v]) => drow(l, v)).join("");
    const datesBlock = dates ? `<p style="margin:16px 0 6px"><b>Important dates:</b></p><table style="border-collapse:collapse;font-size:14px">${dates}</table>` : "";
    const passportBtn = (p, idx) => {
      if (!p || !p.name) return "";
      const url = `${REG_PUBLIC_BASE}/api/reg/passport?reg=${encodeURIComponent(regId)}&p=${idx}&t=${encodeURIComponent(p.passportToken)}`;
      return `<p style="margin:12px 0 4px">Trekkr passport — <b>${escHtml(p.name)}</b>:</p>
        <p><a href="${url}" style="display:inline-block;background:#FF6A00;color:#0A0A0B;font-weight:700;text-decoration:none;padding:11px 18px;border-radius:8px">Open ${escHtml(p.name)}'s passport →</a></p>`;
    };
    const passports = passportBtn(p1, 1) + passportBtn(p2, 2);
    const inner = `<p>Congratulations <b>${escHtml(p1.name || "")}</b> &amp; <b>${escHtml(p2.name || "")}</b>! 🎉</p>
      <p>You are officially registered in <b>${escHtml(evName)}</b> — category <b>${escHtml(catName)}</b>.</p>
      <p><b>Your team:</b> ${escHtml(p1.name || "")} &amp; ${escHtml(p2.name || "")}</p>
      ${datesBlock}
      <p style="margin:18px 0 4px">Open your <b>Trekkr passport</b> below. The first time you open it we link your results to your Trekkr profile — or create a new one if you're new:</p>
      ${passports}
      <p style="margin-top:16px">You'll be invited to the participants' <b>WhatsApp group</b> by the committee soon. See you on court!</p>`;
    const origByLc = {}; [p1.email, p2.email].forEach((e) => { const t = String(e || "").trim(); if (t) origByLc[t.toLowerCase()] = t; });
    for (const lc of Object.keys(origByLc)) { await regNotify([origByLc[lc]], `You're in! — ${evName}`, regEmailShell("You're in!", inner)); }
  } catch (e) { console.error("approve email:", e && e.message); }
  return respond(200, { success: true, status: "approved" });
}
// ---- Registration → Trekkr player ------------------------------------------
// Players columns (A:M): name, ig, verified, display_name, gender, region,
// photo_url, clubs, created_at, winner_at, tournaments, claim_email, phone.
const REG_PCOL = { ig: "B", display_name: "D", gender: "E", region: "F", photo_url: "G", claim_email: "L", phone: "M" };
const REG_PIDX = { ig: 1, display_name: 3, gender: 4, region: 5, photo_url: 6, claim_email: 11, phone: 12 };
function regGenderCode(v) { const g = String(v || "").toUpperCase(); return (g === "P" || g === "F") ? "F" : (g === "L" || g === "M") ? "M" : ""; }
// Fill ONLY empty columns of an existing Players row (never overwrites).
async function regFillPlayerFields(sheets, playerName, fields) {
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const prows = pRes.data.values || [];
  const k = prows.findIndex((r) => normName(r[0] || "") === normName(playerName));
  if (k < 0) return 0;
  const cur = prows[k]; let n = 0;
  for (const [f, v] of Object.entries(fields || {})) {
    const val = String(v == null ? "" : v).trim();
    if (!val || !REG_PCOL[f] || String(cur[REG_PIDX[f]] || "").trim()) continue;
    try { await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.players}!${REG_PCOL[f]}${k + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[val]] } }); n++; } catch (e) {}
  }
  return n;
}
// Create or merge a registered player into the shared Trekkr players table and
// return the canonical Trekkr name. Same person = the account they matched at
// registration, else an exact/normalized name, else a ≥0.9 fuzzy name match.
// Merge fills only empty profile fields (photo, phone, IG, gender, region);
// a new player gets every field plus an ELO seed from the category level.
// The claim email is NOT written here — only when the player opens their link.
async function regResolvePlayer(sheets, player, data) {
  const name = String(player.name || "").trim();
  if (!name) return "";
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
  const prows = pRes.data.values || [];
  const matched = player.match && player.match.name ? String(player.match.name).trim() : "";
  let hitIdx = matched ? prows.findIndex((r) => normName(r[0] || "") === normName(matched)) : -1;
  if (hitIdx < 0) hitIdx = prows.findIndex((r) => normName(r[0] || "") === normName(name));
  if (hitIdx < 0) { let best = -1, bs = 0; prows.forEach((r, k) => { const sc = ddSim(name, r[0] || ""); if (sc > bs) { bs = sc; best = k; } }); if (best >= 0 && bs >= 0.9) hitIdx = best; }
  const fields = {
    photo_url: player.photoUrl || "", phone: player.phone || "", ig: player.ig || "",
    gender: regGenderCode(player.gender), region: player.region || "",
  };
  if (hitIdx >= 0) {
    const canonical = prows[hitIdx][0] || name;
    await regFillPlayerFields(sheets, canonical, fields);
    return canonical;
  }
  const now2 = new Date().toISOString();
  const seedElo = regSeedElo(data.level || "");
  try {
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:M`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [[name, fields.ig, "FALSE", player.nick || name, fields.gender, fields.region, fields.photo_url, "", now2, "", "", "", fields.phone]] } });
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
      requestBody: { values: [["INITIAL", name, seedElo, 0, 0, 0, now2]] } });
  } catch (e) { console.error("reg new player:", e && e.message); }
  return name;
}
// Passport link handler (from the approval email). Runs the deferred Trekkr
// check: same name → merge (use existing profile, fill empty contact fields);
// new name → create a new player + seed ELO. Then redirects to the passport.
async function regPassportResolve(params) {
  const regId = String((params && params.reg) || "").trim();
  const idx = String((params && params.p) || "").trim();
  const token = String((params && params.t) || "").trim();
  const site = REG_PUBLIC_BASE || "https://turnamenpadel.com";
  const fail = (msg) => respond(400, { error: msg });
  if (!regId || (idx !== "1" && idx !== "2") || !token) return fail("Invalid passport link.");
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const ri = rows.findIndex((r) => r[0] === regId);
  if (ri < 0) return fail("Registration not found.");
  let data = {}; try { data = JSON.parse(rows[ri][8] || "{}"); } catch (e) {}
  const player = idx === "1" ? (data.player1 || {}) : (data.player2 || {});
  if (!player.passportToken || player.passportToken !== token) return fail("Invalid or expired passport link.");
  const name = String(player.name || "").trim();
  if (!name) return fail("Player name missing.");
  // Resolve (create/merge) if approval didn't already, then claim on first open:
  // the email link is the player's own action, so only here is claim_email set.
  let canonical = player.passportResolved || "";
  let changed = false;
  if (!canonical) { canonical = await regResolvePlayer(sheets, player, data); player.passportResolved = canonical; changed = true; }
  if (!player.passportClaimed) {
    await regFillPlayerFields(sheets, canonical, { claim_email: String(player.email || "").trim() });
    player.passportClaimed = true; changed = true;
  }
  if (changed) {
    if (idx === "1") data.player1 = player; else data.player2 = player;
    try { await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!I${ri + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[JSON.stringify(data)]] } }); } catch (e) {}
  }
  const dest = `https://trekkr.online/player/${encodeURIComponent(canonical || name)}`;
  return respond(302, { redirect: dest }, { Location: dest });
}
// Admin "reject" = move to the waiting list (NOT a permanent decline). The pair
// leaves the public roster (regRoster excludes "waitlist") and frees its slot
// (regCategoryCounts does not count "waitlist" as filled), but stays visible in
// the admin participant list under the waiting-list section. Any payment proof is
// kept, so a paid pair bumped here still shows "sudah bayar". Permanent removal is
// Delete only. No email is sent (same as before).
async function regRejectRegistration(eventId, body, params) {
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const { ri } = await regFindRegRow(sheets, formId, String((body && body.regId) || "").trim());
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  await regUpdateRegStatus(sheets, ri, "waitlist");
  return respond(200, { success: true, status: "waitlist" });
}
// Admin hard-delete: permanently remove a registration row.
async function regDeleteRegistration(eventId, body, params) {
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const regId = String((body && body.regId) || "").trim();
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const idx = rows.findIndex((r) => r[0] === regId && r[1] === formId);
  if (idx < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID, fields: "sheets(properties(sheetId,title))" });
  const sh = (meta.data.sheets || []).find((s) => s.properties.title === TABS.registrations);
  if (sh) await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ deleteDimension: { range: { sheetId: sh.properties.sheetId, dimension: "ROWS", startIndex: idx + 1, endIndex: idx + 2 } } }] } });
  return respond(200, { success: true, deleted: true });
}
// Admin: move a registration to another category (tournament) of the SAME event.
// The category a registration belongs to is read as (dataJSON.category || col J
// linkedTournament), so both are rewritten to the target tournamentId. The level
// is realigned to the target category's level (used for the ELO seed on approval
// and for display); the status is left untouched so an approved pair stays
// approved in its new category. The target must be a real category of this event.
async function regMoveRegistration(eventId, body, params) {
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const cats = config.categories || {};
  const regId = String((body && body.regId) || "").trim();
  const to = String((body && body.toTournament) || "").trim();
  if (!regId || !to) return respond(400, { error: "regId & toTournament wajib." });
  if (!Object.prototype.hasOwnProperty.call(cats, to)) return respond(400, { error: "Kategori tujuan tidak ada di event ini." });
  const { ri, row } = await regFindRegRow(sheets, formId, regId);
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  let data = {}; try { data = JSON.parse(row[8] || "{}"); } catch (e) {}
  const from = data.category || row[9] || "";
  if (from === to) return respond(200, { success: true, moved: false, category: to });
  data.category = to;
  if (cats[to].level) data.level = cats[to].level; // realign level to the new category
  const sr = ri + 2;
  await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: [
    { range: `${TABS.registrations}!I${sr}`, values: [[JSON.stringify(data)]] },
    { range: `${TABS.registrations}!J${sr}`, values: [[to]] },
  ] } });
  return respond(200, { success: true, moved: true, from, category: to,
    label: (cats[to] && cats[to].label) || to, level: (cats[to] && cats[to].level) || "" });
}
// Admin: replace/edit one player in a registered team (e.g. a player who fell ill
// or was removed by an appeal) BEFORE the group draw. Updates player1 or player2 in
// the registration's dataJSON. When the name actually changes we reset that slot's
// passport link flags so approval re-resolves to the correct Trekkr player. Does not
// touch ELO or any contract. Event-scoped (event_admin of this event OR superadmin).
async function regEditPlayer(eventId, body, params) {
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const regId = String((body && body.regId) || "").trim();
  const slot = parseInt(body && body.slot);
  if (slot !== 1 && slot !== 2) return respond(400, { error: "slot harus 1 atau 2." });
  const name = String((body && body.name) || "").trim();
  if (!name) return respond(400, { error: "Nama pemain pengganti wajib." });
  const { ri, row } = await regFindRegRow(sheets, formId, regId);
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  let data = {}; try { data = JSON.parse(row[8] || "{}"); } catch (e) {}
  const key = slot === 1 ? "player1" : "player2";
  const prev = data[key] || {};
  const nameChanged = normName(prev.name || "") !== normName(name);
  const np = Object.assign({}, prev);
  np.name = name;
  // Full edit: every editable profile field can be changed OR cleared. A field is
  // written exactly as sent (empty string clears it); a field omitted from the
  // request is left untouched.
  ["nick", "phone", "email", "ig", "region", "gender", "reclub", "ktpUrl", "jersey", "dob"].forEach((f) => {
    if (body && Object.prototype.hasOwnProperty.call(body, f)) np[f] = String(body[f] == null ? "" : body[f]).trim();
  });
  const emailChanged = String(prev.email || "").trim().toLowerCase() !== String(np.email || "").trim().toLowerCase();
  // Photo: a new data-URL in `photo` is uploaded; otherwise `photoUrl` is written
  // verbatim (empty clears). Omitting both leaves the photo as-is.
  if (body && typeof body.photo === "string" && body.photo.indexOf("data:") === 0) {
    const frow = await regFindFormRow(sheets, formId);
    let config = {}; try { config = JSON.parse((frow && frow[4]) || "{}"); } catch (e) {}
    const folderId = config.driveFolderId || process.env.REG_DRIVE_FOLDER_ID || "";
    try { np.photoUrl = await uploadImageSmart(body.photo, `player_${regId}_${slot}_${Date.now()}.jpg`, folderId); }
    catch (e) { return respond(502, { error: "Gagal mengunggah foto: " + (e && e.message) }); }
  } else if (body && Object.prototype.hasOwnProperty.call(body, "photoUrl")) {
    np.photoUrl = String(body.photoUrl == null ? "" : body.photoUrl).trim();
  }
  if (nameChanged || emailChanged) {
    // A new person (or new email) in this slot: drop the previous Trekkr match so a
    // later approval resolves/creates the right player, and reset the claim so the
    // substitute claims the profile with THEIR OWN email.
    if (nameChanged) { delete np.match; delete np.trekkrName; delete np.passportResolved; }
    np.passportClaimed = false;
    if (body && body.match && body.match.name) np.match = { name: String(body.match.name).trim() };
  }
  // Ensure a passport/claim token exists so the substitute can claim their profile
  // with their own email (via the approval email, or the claim link below).
  if (!np.passportToken) np.passportToken = require("crypto").randomBytes(12).toString("hex");
  data[key] = np;
  // Keep the team title (col D "name" + data.teamName) in sync with the players
  // when a name changes — unless the title was customised (differs from the auto
  // "player1 + player2" label), in which case leave it as the custom name.
  if (nameChanged) {
    const p1n = (data.player1 || {}).name || "", p2n = (data.player2 || {}).name || "";
    const otherName = slot === 1 ? p2n : p1n;
    const oldAuto = (slot === 1 ? `${prev.name || ""} + ${otherName}` : `${otherName} + ${prev.name || ""}`).trim();
    const newAuto = `${p1n} + ${p2n}`.trim();
    if (!String(data.teamName || "").trim() || normName(data.teamName) === normName(oldAuto)) data.teamName = newAuto;
    if (!String(row[3] || "").trim() || normName(row[3]) === normName(oldAuto)) {
      row[3] = newAuto;
      await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!D${ri + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[newAuto]] } });
    }
  }
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!I${ri + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[JSON.stringify(data)]] } });
  const claimLink = `${REG_PUBLIC_BASE}/api/reg/passport?reg=${encodeURIComponent(regId)}&p=${slot}&t=${encodeURIComponent(np.passportToken)}`;
  // Optionally email the claim link to the (new) player so they claim with their own email.
  let claimEmailed = false;
  if (body && body.sendClaim && np.email) {
    try {
      const frow = await regFindFormRow(sheets, formId);
      const evName = (frow && frow[1]) || "";
      const inner = `<p>Hi <b>${escHtml(np.name)}</b>,</p>
        <p>You've been added to <b>${escHtml(evName)}</b>. Open your <b>Trekkr passport</b> below — the first time you open it we link it to your Trekkr profile (or create one) and claim it to <b>your email</b>:</p>
        <p><a href="${claimLink}" style="display:inline-block;background:#FF6A00;color:#0A0A0B;font-weight:700;text-decoration:none;padding:11px 18px;border-radius:8px">Open my passport →</a></p>`;
      await regNotify([np.email], `Your Trekkr passport — ${evName}`, regEmailShell("Your passport", inner));
      claimEmailed = true;
    } catch (e) { console.error("edit-player claim email:", e && e.message); }
  }
  return respond(200, { success: true, slot, name, nameChanged, emailChanged, photoUrl: np.photoUrl || "", claimLink, claimEmailed });
}
// Shareable link with rich preview (Open Graph): WhatsApp/social crawlers read
// these meta tags to show the event FLYER + a short description. Humans are
// redirected (JS + meta-refresh) to the real event page.
// Resolve an event's public slug (or raw eventId) to its eventId the same way
// event.html does — exact eventId match first, then frozen-slug / name-slug match
// (last hit wins) — then reuse regShare() to emit the flyer-based Open Graph page.
// Only known social-preview crawlers reach this (vercel.json user-agent routing);
// anything unresolved falls through to a generic TurnamenPadel preview + redirect.
async function ogEventShare(rawSlug, params) {
  const raw = String(rawSlug || "").trim();
  let eventId = "";
  try {
    const sheets = getSheets(); await ensureTabs(sheets);
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:W` });
    const rows = r.data.values || [];
    if (rows.some((x) => x[0] === raw)) {
      eventId = raw;
    } else {
      const s = eventSlugify(raw);
      const hits = rows.filter((x) => ((String(x[22] || "").trim().toLowerCase()) || eventSlugify(x[1])) === s);
      if (hits.length) eventId = hits[hits.length - 1][0];
    }
  } catch (e) {}
  return await regShare(eventId || raw, { s: raw });
}
async function regShare(eventId, params) {
  const site = REG_PUBLIC_BASE || "https://turnamenpadel.com";
  const slug = String((params && params.s) || eventId || "").trim();
  const dest = `${site}/${encodeURIComponent(slug)}`;
  let name = "TurnamenPadel", flyer = "", desc = "", region = "";
  try {
    const sheets = getSheets(); await ensureRegTabs(sheets);
    const frow = await regFindFormRow(sheets, regFormIdForEvent(eventId));
    if (frow) {
      name = frow[1] || name;
      let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
      flyer = String(config.flyer || "");
      region = String(config.region || "");
      desc = String(config.description || "").replace(/\s+/g, " ").trim();
    }
  } catch (e) {}
  // Normalize a Google Drive flyer to a hotlinkable thumbnail.
  const m = flyer.match(/drive\.google\.com\/(?:uc\?(?:[^"']*?&)?id=|open\?id=|thumbnail\?(?:[^"']*?&)?id=|file\/d\/)([-\w]{20,})/);
  if (m) flyer = `https://drive.google.com/thumbnail?id=${m[1]}&sz=w1200`;
  const shortDesc = desc ? (desc.length > 160 ? desc.slice(0, 157) + "…" : desc)
    : `Pendaftaran ${name} dibuka${region ? " · " + region : ""} — daftar tim kamu sekarang!`;
  const e = (s) => String(s == null ? "" : s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const title = `${name} · TurnamenPadel`;
  const img = flyer ? `<meta property="og:image" content="${e(flyer)}"><meta property="og:image:width" content="1200"><meta name="twitter:image" content="${e(flyer)}"><meta name="twitter:card" content="summary_large_image">` : `<meta name="twitter:card" content="summary">`;
  const html = `<!DOCTYPE html><html lang="id"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta property="og:type" content="website">
<meta property="og:site_name" content="TurnamenPadel">
<meta property="og:title" content="${e(title)}">
<meta property="og:description" content="${e(shortDesc)}">
<meta property="og:url" content="${e(dest)}">
${img}
<meta name="twitter:title" content="${e(title)}">
<meta name="twitter:description" content="${e(shortDesc)}">
<title>${e(title)}</title>
<meta http-equiv="refresh" content="0;url=${e(dest)}">
<script>location.replace(${JSON.stringify(dest)});</script>
</head><body style="font-family:sans-serif;padding:24px;text-align:center">
<p>Membuka <a href="${e(dest)}">${e(name)}</a>…</p></body></html>`;
  return { statusCode: 200, headers: { "Content-Type": "text/html; charset=utf-8", "Access-Control-Allow-Origin": "*", "Cache-Control": "public, max-age=300" }, body: html };
}
async function regAppealSubmit(body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const eventId = String((body && body.eventId) || "").trim();
  const frow = await regFindFormRow(sheets, regFormIdForEvent(eventId));
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const dms = regDeadlineMs(regAppealWindow(config, String((body && body.category) || "")).iso);
  if (dms && Date.now() > dms) return respond(403, { error: "Batas waktu appeal untuk kategori ini sudah berakhir." });
  const name = String((body && body.appellantName) || "").trim();
  const email = String((body && body.appellantEmail) || "").trim();
  const reason = String((body && body.reason) || "").trim();
  if (!name || !email || !reason) return respond(400, { error: "Nama, email, dan alasan wajib diisi." });
  if (!body.proof) return respond(400, { error: "Bukti (foto) wajib diunggah." });
  // Resolve nomor HP pelapor dari registrasinya (cocok via email).
  let phone = "";
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  for (const r of (rRes.data.values || [])) {
    if (r[1] !== regFormIdForEvent(eventId)) continue;
    const d = regParseReg(r).data;
    for (const p of [d.player1, d.player2]) { if (p && String(p.email || "").toLowerCase() === email.toLowerCase()) { phone = p.phone || ""; break; } }
    if (phone) break;
  }
  const folderId = config.driveFolderId || process.env.REG_DRIVE_FOLDER_ID || "";
  let proofUrl = ""; try { proofUrl = await uploadImageSmart(body.proof, `appeal_${Date.now()}.jpg`, folderId); } catch (e) {}
  let proofUrl2 = ""; if (body.proof2) { try { proofUrl2 = await uploadImageSmart(body.proof2, `appeal_${Date.now()}_2.jpg`, folderId); } catch (e) {} }
  const appealId = regGenId("apl");
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!A:P`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[appealId, eventId, String(body.category || ""), String(body.againstRegId || ""), String(body.againstLabel || ""),
      name, email, phone, reason, proofUrl, new Date().toISOString(), "baru", "", "", "", proofUrl2]] } });
  return respond(200, { success: true, appealId });
}
const regEloKey = (s) => String(s || "").trim().toLowerCase();
async function regEventAppeals(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const [aRes, rRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!A2:P` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const regById = {}; for (const r of (rRes.data.values || [])) regById[r[0]] = regParseReg(r);
  const list = (aRes.data.values || []).filter((r) => r[1] === eventId).map((r) => {
    const reg = regById[r[3]]; const players = [];
    if (reg) for (const p of [reg.data.player1, reg.data.player2]) {
      if (p && p.name) { const e = eMap[regEloKey(p.name)]; const elo = e && e.elo != null ? e.elo : null; players.push({ name: p.name, phone: p.phone || "", elo, tier: elo != null ? getTierName(elo) : "" }); }
    }
    return { appealId: r[0], category: r[2], againstRegId: r[3], againstLabel: r[4], appellantName: r[5],
      appellantEmail: r[6], appellantPhone: r[7], reason: r[8], proofUrl: r[9], createdAt: r[10],
      status: r[11] || "baru", decision: r[12] || "", decidedAt: r[13] || "", note: r[14] || "", proofUrl2: r[15] || "", players };
  });
  return respond(200, { appeals: list, count: list.length });
}
// Riwayat appeal pemain terdaftar (admin-only): untuk tiap pemain yang terdaftar
// di event ini, cari appeal dari event LAIN di mana pemain itu yang di-appeal
// (berikut bukti & keputusannya), supaya panitia bisa melihat rekam jejaknya.
async function regEventAppealHistory(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const [aRes, rRes, evRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!A2:P` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:D` }).catch(() => ({ data: { values: [] } })),
  ]);
  const eventName = {}; (evRes.data.values || []).forEach((x) => { if (x[0]) eventName[x[0]] = x[1] || x[0]; });
  const regRows = rRes.data.values || [];
  const regById = {}; for (const r of regRows) regById[r[0]] = r;
  // Pemain yang terdaftar di event ini → key nama (ejaan terdaftar & nama kanonik DB).
  const formId = regFormIdForEvent(eventId);
  const curKeys = {}; // normName(nama) -> nama tampil pemain saat ini
  for (const r of regRows) {
    if (r[1] !== formId) continue;
    const d = regParseReg(r).data || {};
    for (const p of [d.player1, d.player2]) {
      if (!p || !p.name) continue;
      for (const nm of [p.name, p.match && p.match.name].filter(Boolean)) {
        const k = normName(nm); if (k && !curKeys[k]) curKeys[k] = p.name;
      }
    }
  }
  // Nama pemain yang di-appeal pada sebuah appeal: dari label "… — di-appeal: X & Y",
  // atau (appeal lama tanpa penanda) dari pemain pada registrasi yang di-appeal.
  const appealedNames = (a) => {
    const parts = String(a[4] || "").split(/di-?appeal\s*:/i);
    if (parts.length >= 2) {
      const names = parts[1].split(/\s*&\s*|\s*,\s*|\s*\+\s*/).map((s) => s.trim()).filter(Boolean);
      if (names.length) return names;
    }
    const rr = regById[a[3]];
    if (rr) { const d = regParseReg(rr).data || {}; return [d.player1, d.player2].filter((p) => p && p.name).map((p) => p.name); }
    return [];
  };
  const hist = {}; // nama pemain sekarang -> [appeal lama]
  (aRes.data.values || []).forEach((a) => {
    if (a[1] === eventId) return; // appeal event ini sudah tampil di daftar utama
    const names = appealedNames(a);
    const matched = new Set();
    for (const nm of names) { const k = normName(nm); if (curKeys[k]) matched.add(curKeys[k]); }
    if (!matched.size) return;
    const rec = { eventId: a[1], eventName: eventName[a[1]] || a[1], category: a[2],
      appealedNames: names, appellantName: a[5] || "", reason: a[8] || "",
      proofUrls: [a[9], a[15]].filter(Boolean), createdAt: a[10] || "",
      status: a[11] || "baru", decision: a[12] || "" };
    for (const cur of matched) { (hist[cur] = hist[cur] || []).push(rec); }
  });
  const players = Object.keys(hist).sort((x, y) => x.localeCompare(y)).map((nm) => ({
    name: nm, appeals: hist[nm].sort((p, q) => String(q.createdAt).localeCompare(String(p.createdAt))) }));
  return respond(200, { players, playerCount: players.length,
    appealCount: players.reduce((n, p) => n + p.appeals.length, 0) });
}
// Terapkan koreksi level (audit): naikkan ELO pemain pasangan yang appeal-nya
// terbukti (decision=levelup) ke level target, lewat baris ELO_Log audit.
// Hanya MENAIKKAN; tercermin di passport. Ber-audit & idempoten.
async function regApplyLevel(appealId, body, params) {
  const sheets = getSheets(); await ensureRegTabs(sheets); await ensureTabs(sheets);
  const targetLevel = String((body && body.targetLevel) || "").trim();
  if (!targetLevel) return respond(400, { error: "Level target wajib dipilih." });
  const targetElo = levelToElo(targetLevel);
  const aRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!A2:O` });
  const aRows = aRes.data.values || [];
  const ai = aRows.findIndex((r) => r[0] === appealId);
  if (ai < 0) return respond(404, { error: "Appeal tidak ditemukan." });
  const a = aRows[ai], asr = ai + 2;
  if (!regEventScopeOk(body, params, a[1])) return REG_UNAUTH; // scope ke event appeal ini
  // Allowed after "Koreksi level" (levelup) OR "Tolak" (reject) — both already removed
  // the pair from the category, so a level correction can still be applied afterward.
  if (!["levelup", "reject"].includes(a[12] || "")) return respond(400, { error: "Hanya untuk appeal berkeputusan 'Koreksi level' atau 'Tolak'." });
  if ((a[11] || "") === "applied") return respond(400, { error: "Koreksi level sudah pernah diterapkan." });
  // Nama pemain target dari registrasi yang di-appeal.
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rrow = (rRes.data.values || []).find((r) => r[0] === a[3]);
  const allNames = [];
  if (rrow) { const d = regParseReg(rrow).data; for (const p of [d.player1, d.player2]) if (p && p.name) allNames.push(p.name); }
  const want = Array.isArray(body && body.players) && body.players.length ? body.players.map(regEloKey) : null;
  const targets = allNames.filter((n) => !want || want.includes(regEloKey(n)));
  if (!targets.length) return respond(400, { error: "Tidak ada pemain untuk dikoreksi." });
  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const eMap = ddEloMap(eRes.data.values || []);
  const now = new Date().toISOString();
  const rows = [], applied = [];
  for (const nm of targets) {
    const e = eMap[regEloKey(nm)]; const cur = e && e.elo != null ? e.elo : 1350;
    if (targetElo > cur) { rows.push([`CURATION:${appealId}`, nm, targetElo, targetElo - cur, 0, 0, now]); applied.push({ name: nm, from: cur, to: targetElo }); }
    else applied.push({ name: nm, from: cur, to: cur, skipped: "tidak dinaikkan (sudah ≥ target)" });
  }
  if (rows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: rows } });
  const done = applied.filter((x) => !x.skipped).map((x) => `${x.name} ${x.from}→${x.to}`).join("; ") || "-";
  const note = `${a[14] || ""} | KOREKSI LEVEL → ${targetLevel} (${targetElo}) [${done}] @ ${now}`.trim();
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!L${asr}:O${asr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [["applied", "levelup", a[13] || now, note]] } });
  return respond(200, { success: true, targetLevel, targetElo, applied });
}
async function regAppealDecision(appealId, body, params) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const decision = String((body && body.decision) || "").trim(); // lolos | reject | levelup
  if (!["lolos", "reject", "levelup"].includes(decision)) return respond(400, { error: "Keputusan tidak valid." });
  const aRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!A2:O` });
  const aRows = aRes.data.values || [];
  const ai = aRows.findIndex((r) => r[0] === appealId);
  if (ai < 0) return respond(404, { error: "Appeal tidak ditemukan." });
  const a = aRows[ai], asr = ai + 2;
  if (!regEventScopeOk(body, params, a[1])) return REG_UNAUTH; // scope ke event appeal ini
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.appeals}!L${asr}:O${asr}`, valueInputOption: "USER_ENTERED",
    requestBody: { values: [[decision, decision, new Date().toISOString(), String((body && body.note) || "")]] } });
  // reject / levelup → keluarkan pasangan target dari kelas ini (buka slot).
  let targetUpdated = false;
  if ((decision === "reject" || decision === "levelup") && a[3]) {
    const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
    const rows = rRes.data.values || [];
    const ri = rows.findIndex((r) => r[0] === a[3]);
    if (ri >= 0) {
      const rp = regParseReg(rows[ri]);
      const d = rp.data;
      d.curation = { decision, note: String((body && body.note) || ""), at: new Date().toISOString() };
      // refund manual bila sudah bayar
      if (rp.paymentProofUrl) d.refund = "pending";
      // koreksi level: catat niat (penulisan ELO/passport dilakukan lewat aksi terpisah yang ber-audit)
      if (decision === "levelup") d.levelUp = { requested: true, note: String((body && body.note) || "") };
      await regUpdateRegStatus(sheets, ri, "rejected", d);
      targetUpdated = true;
      // Email hasil ke pasangan terkait (best-effort).
      try {
        const emails = [d.player1 && d.player1.email, d.player2 && d.player2.email];
        const body2 = decision === "levelup"
          ? `<p>After review, the team <b>${escHtml(rp.team)}</b> was assessed to be above this category's level, so it <b>cannot play in this category</b>. The level/history will be updated on the Trekkr profile.</p>`
          : `<p>We're sorry — after review, the registration of <b>${escHtml(rp.team)}</b> in this category <b>cannot proceed</b>.</p>`;
        const refundLine = rp.paymentProofUrl ? `<p>Since your payment has been received, the committee <b>will process a refund</b>. We will contact you.</p>` : "";
        await regNotify(emails, `Curation result — ${a[1] || ""}`, regEmailShell("Curation result", body2 + refundLine));
      } catch (e) {}
    }
  }
  return respond(200, { success: true, decision, targetUpdated });
}
// Finalisasi / sinkronisasi 1 kategori. Idempotent & bisa dijalankan ulang:
//  • impor pasangan baru (received/approved) ke entrants, dan
//  • BUANG entrant usang — pasangan yang pendaftarannya tak lagi terkonfirmasi
//    (ditolak/dihapus/pindah kategori), mis. tim yang dicabut setelah finalisasi.
// Hanya menolak bila BENAR-BENAR tak ada pasangan terkonfirmasi untuk kategori ini.
// ---- Import registrations from a Google Form responses sheet ----------------
// Admin pastes the responses-sheet URL; we read it with the service account and
// append one Registrations row per valid pair (status "received"), keyed to the
// event's form. Idempotent: existing pairs are skipped, so it can be re-run to
// pull new responses. Photos / payment proofs are stored as their raw Drive
// links (no re-upload). The responses sheet must be shared (Viewer) with the
// service account email, which the access error reports.
function gsheetIdFrom(s) {
  const t = String(s || "").trim();
  const m = t.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  return /^[a-zA-Z0-9_-]{20,}$/.test(t) ? t : "";
}
// Map a Google-Form category label to this event's category CODE (MD/WD/MIXED).
// "" = skip (BATAL / refund / unrecognised).
function regFormCatCode(s) {
  const t = String(s || "").toLowerCase().replace(/[’'`]/g, "").replace(/\s+/g, " ").trim();
  if (!t || /batal|refund|cancel|withdraw/.test(t)) return "";
  if (/\bmix/.test(t)) return "MIXED";
  if (/women|ladies|putri|female|\bwd\b/.test(t)) return "WD";
  if (/\bmen|putra|male|\bmd\b/.test(t)) return "MD";
  return "";
}
async function regImportFromSheet(eventId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const ssId = gsheetIdFrom(body && (body.sheetUrl || body.sheetId));
  if (!ssId) return respond(400, { error: "URL / ID Google Sheet tidak valid." });
  // Guard: never read our own internal database as a "form sheet".
  if (SHEET_ID && ssId === SHEET_ID) return respond(400, { error: "URL itu mengarah ke database internal turnamenpadel, bukan sheet respons Google Form. Buka Google Form responses sheet, salin URL-nya (https://docs.google.com/spreadsheets/d/<id>/edit), lalu tempel di sini." });
  // Event must exist (live or not yet archived).
  const evR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:D` }).catch(() => ({ data: { values: [] } }));
  if (!(evR.data.values || []).some((x) => x[0] === eventId)) return respond(404, { error: "Event tidak ditemukan." });
  // Build category CODE -> { tid, level } from the event's tournaments.
  const tR = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }).catch(() => ({ data: { values: [] } }));
  const catMap = {};
  (tR.data.values || []).forEach((x) => { if (x[1] === eventId && x[0]) { const code = String(x[2] || "").toUpperCase().trim(); if (code && !catMap[code]) catMap[code] = { tid: x[0], level: x[3] || "" }; } });
  if (!Object.keys(catMap).length) { console.error("[import-sheet] no categories for event", eventId); return respond(400, { error: "Event ini belum punya kategori. Buat kategori (MD/WD/MIXED) dulu di engine." }); }

  // Read the external responses sheet. Resolve the real tab name(s) via metadata
  // (an unqualified A1 range can miss the data), then read each tab and keep the
  // one with the most rows. Metadata access failing = not shared with us.
  const sa = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL || "(service account email)";
  let meta;
  try { meta = await sheets.spreadsheets.get({ spreadsheetId: ssId, fields: "properties.title,sheets.properties.title" }); }
  catch (e) {
    const detail = (e && (e.message || String(e))) || "unknown";
    console.error("[import-sheet] metadata read FAILED", "ssId=" + ssId, "detail=" + detail);
    return respond(400, { error: "Tidak bisa membaca Google Sheet (ID: " + ssId + "). Detail: " + detail + ". Jika ini soal akses, buka Share di sheet dan beri akses Viewer ke " + sa + ", lalu coba lagi.", needShareWith: sa, detail });
  }
  const tabs = (meta.data.sheets || []).map((s) => s.properties && s.properties.title).filter(Boolean);
  let grid = [], usedTab = "", lastErr = "";
  for (const title of tabs) {
    try {
      const r = await sheets.spreadsheets.values.get({ spreadsheetId: ssId, range: `'${String(title).replace(/'/g, "''")}'!A1:AD` });
      const v = r.data.values || [];
      if (v.length > grid.length) { grid = v; usedTab = title; }
    } catch (e) { lastErr = (e && (e.message || String(e))) || ""; }
  }
  if (grid.length < 2) {
    const ssTitle = (meta.data.properties && meta.data.properties.title) || "(untitled)";
    console.error("[import-sheet] empty grid", "ssId=" + ssId, "title=" + ssTitle, "tabs=" + tabs.join("|"), "lastErr=" + lastErr);
    return respond(400, { error: `Sheet terbaca tapi tanpa baris data. ID terbaca: ${ssId}; spreadsheet: "${ssTitle}"; tab: ${tabs.join(", ") || "(tidak ada)"}${lastErr ? "; error baca tab: " + lastErr : ""}. Pastikan URL yang ditempel adalah sheet RESPONS form (bukan form atau folder), dan datanya ada di tab tersebut.` });
  }
  const header = (grid[0] || []).map((h) => String(h || "").toLowerCase());
  const findCol = (pred) => header.findIndex(pred);
  const pcol = (n, kws) => findCol((h) => h.includes("player " + n) && kws.some((k) => h.includes(k)));
  const C = {
    cat: findCol((h) => h.includes("category")),
    pay: findCol((h) => h.includes("proof of payment") || (h.includes("payment") && h.includes("proof"))),
    p1name: pcol("1", ["full name", "name"]), p1phone: pcol("1", ["phone", "whatsapp"]), p1email: pcol("1", ["email"]),
    p1ig: pcol("1", ["instagram"]), p1reclub: pcol("1", ["reclub"]), p1photo: pcol("1", ["photo"]), p1jersey: pcol("1", ["jersey", "size"]),
    p2name: pcol("2", ["full name", "name"]), p2phone: pcol("2", ["phone", "whatsapp"]), p2email: pcol("2", ["email"]),
    p2ig: pcol("2", ["instagram"]), p2reclub: pcol("2", ["reclub"]), p2photo: pcol("2", ["photo"]), p2jersey: pcol("2", ["jersey", "size"]),
  };
  if (C.cat < 0 || C.p1name < 0 || C.p2name < 0) { console.error("[import-sheet] columns not recognised", "tab=" + usedTab, "header=" + header.join("|")); return respond(400, { error: "Kolom tak dikenali (butuh CATEGORY, PLAYER 1/2 FULL NAME). Pastikan ini sheet respons form yang benar." }); }

  // Existing pairs for this event's form -> dedupe (re-run safe).
  const formId = regFormIdForEvent(eventId);
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }).catch(() => ({ data: { values: [] } }));
  const pairKey = (a, b) => [normName(a), normName(b)].sort().join("|");
  const existing = new Set();
  (rRes.data.values || []).forEach((r) => { if (r[1] !== formId) return; let d = {}; try { d = JSON.parse(r[8] || "{}"); } catch (e) {} const a = (d.player1 || {}).name, b = (d.player2 || {}).name; if (a || b) existing.add(pairKey(a, b)); });

  const cell = (row, i) => (i >= 0 && row[i] != null ? String(row[i]).trim() : "");
  const genderFor = (code) => code === "MD" ? "M" : code === "WD" ? "F" : ""; // mixed = unknown per slot
  const now = new Date().toISOString();
  const seen = new Set();
  const out = []; const res = { imported: 0, skippedBatal: 0, skippedNoCat: 0, skippedNoName: 0, skippedDup: 0, byCat: {} };
  for (let i = 1; i < grid.length; i++) {
    const row = grid[i] || [];
    const n1 = cell(row, C.p1name), n2 = cell(row, C.p2name);
    const catRaw = cell(row, C.cat);
    if (!n1 && !n2 && !catRaw) continue; // blank line
    if (/batal|refund|cancel/i.test(catRaw)) { res.skippedBatal++; continue; }
    const code = regFormCatCode(catRaw);
    if (!code || !catMap[code]) { res.skippedNoCat++; continue; }
    if (!n1 || !n2) { res.skippedNoName++; continue; }
    const key = pairKey(n1, n2);
    if (existing.has(key) || seen.has(key)) { res.skippedDup++; continue; }
    seen.add(key);
    const t = catMap[code];
    const mk = (nm, cols) => ({ name: nm, phone: cell(row, cols.phone), email: cell(row, cols.email), ig: cell(row, cols.ig),
      reclub: cell(row, cols.reclub), nick: "", dob: "", gender: genderFor(code), region: "", jersey: cell(row, cols.jersey),
      photoUrl: cell(row, cols.photo), ktpUrl: "", match: null, isNew: true });
    const p1 = mk(n1, { phone: C.p1phone, email: C.p1email, ig: C.p1ig, reclub: C.p1reclub, jersey: C.p1jersey, photo: C.p1photo });
    const p2 = mk(n2, { phone: C.p2phone, email: C.p2email, ig: C.p2ig, reclub: C.p2reclub, jersey: C.p2jersey, photo: C.p2photo });
    const data = { category: t.tid, categoryLabel: code, level: t.level, teamName: `${n1} + ${n2}`,
      player1: p1, player2: p2, answers: {}, waiver: true, infoTrue: true, source: "gsheet-import" };
    const pay = cell(row, C.pay);
    out.push([regGenId("reg"), formId, now, data.teamName, p1.gender || "M", p1.phone || "", p1.photoUrl || "", pay || "", JSON.stringify(data), t.tid, "received"]);
    res.imported++; res.byCat[code] = (res.byCat[code] || 0) + 1;
  }
  if (out.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A:K`, valueInputOption: "USER_ENTERED", requestBody: { values: out } });
  console.error("[import-sheet] DONE", "ssId=" + ssId, "tab=" + usedTab, "rows=" + (grid.length - 1), JSON.stringify(res));
  return respond(200, Object.assign({ success: true, totalRows: grid.length - 1, usedTab }, res));
}
async function regFinalizeCategory(eventId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets); await ensureTabs(sheets);
  const tid = String((body && body.category) || "").trim();
  const t = await tGetTournamentRow(sheets, tid);
  if (!t || t.tournament.eventId !== eventId) return respond(400, { error: "Kategori tidak valid untuk event ini." });
  const category = t.tournament.category;
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const now = new Date().toISOString();
  const pairKey = (a, b) => [normName(a), normName(b)].sort().join("|");
  const nm = (p) => (p && p.match && p.match.name) || (p && p.name) || ""; // nama kanonik bila cocok DB
  // DESIRED: setiap pasangan yang masih TERKONFIRMASI (received/approved/imported) —
  // kunci pakai ejaan terdaftar maupun kanonik agar tak salah buang entrant valid.
  const confirmed = new Set();
  const formRows = []; const toMark = [];
  rows.forEach((r, i) => {
    if (r[1] !== regFormIdForEvent(eventId)) return;
    const rp = regParseReg(r);
    if (rp.category !== tid) return;
    if (!["received", "approved", "imported"].includes(rp.status)) return; // lewati waitlist/rejected
    const p1 = rp.data.player1 || {}, p2 = rp.data.player2 || {};
    confirmed.add(pairKey(p1.name, p2.name));
    confirmed.add(pairKey(nm(p1), nm(p2)));
    if (rp.status === "imported") return; // sudah jadi entrant — tak perlu diimpor lagi
    // Carry the custom team name (col I / f[8]) so it reaches the entrant (t_entrants col K).
    const teamName = String((rp.data && rp.data.teamName) || "").trim();
    formRows.push([now, category, nm(p1), p1.ig || "", nm(p2), p2.ig || "", p1.phone || "", tid, teamName]);
    toMark.push(i);
  });
  if (!confirmed.size) return respond(400, { error: "Tidak ada pasangan Terkonfirmasi untuk difinalisasi." });
  // 1) Impor pasangan baru (bila ada).
  let imported = 0;
  if (formRows.length) {
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.t_form}!A:I`, valueInputOption: "USER_ENTERED", requestBody: { values: formRows } });
    const imp = await tImport(tid, { overrides: {} });
    let impData = {}; try { impData = JSON.parse(imp.body); } catch (e) {}
    if (imp.statusCode !== 200) return respond(imp.statusCode, { error: (impData && impData.error) || "Import gagal." });
    imported = (impData && impData.imported) || 0;
    for (const i of toMark) { try { await regUpdateRegStatus(sheets, i, "imported"); } catch (e) {} }
  }
  // 2) Buang entrant usang: pasangan yang tak ada di set terkonfirmasi (dibaca SETELAH impor
  //    agar entrant baru ikut terhitung). Baris dikosongkan (bukan dihapus) supaya indeks
  //    baris lain tak bergeser; pembaca memfilter baris ber-tournamentId kosong.
  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const blankRow = ["", "", "", "", "", "", "", "", "", "", ""]; // kosongkan A..K (11 kolom)
  const clearData = []; const removed = [];
  (eRes.data.values || []).forEach((x, i) => {
    if (x[0] !== tid) return;
    if (confirmed.has(pairKey(x[2], x[4]))) return; // masih terkonfirmasi → simpan
    clearData.push({ range: `${TABS.t_entrants}!A${i + 2}:K${i + 2}`, values: [blankRow] });
    removed.push(`${x[2]} / ${x[4]}`);
  });
  if (clearData.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "RAW", data: clearData } });
  return respond(200, { success: true, finalized: imported, imported, removed: removed.length, removedPairs: removed, confirmed: confirmed.size });
}
// Admin AUDIT: per category, compare the CONFIRMED registrations (received/approved/
// imported) against the current entrants by PAIR, and report name differences:
//  • missingFromEntrants — pasangan approved yang BELUM ada di entrants (perlu finalisasi),
//  • extraInEntrants — entrant yang pasangannya TAK ada di pendaftaran terkonfirmasi
//    (usang / salah / diganti). Pencocokan pakai pasangan ternormalisasi (ejaan terdaftar
//    maupun kanonik), jadi beda kapital/alias tidak dihitung sebagai beda.
async function regAuditEntrants(eventId) {
  const sheets = getSheets(); await ensureRegTabs(sheets); await ensureTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const pairKey = (a, b) => [normName(a), normName(b)].sort().join("|");
  const nm = (p) => (p && p.match && p.match.name) || (p && p.name) || "";
  const [rRes, eRes, tRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
  ]);
  const meta = {}; const order = [];
  (tRes.data.values || []).forEach((x) => { if (x[1] === eventId && x[0]) { meta[x[0]] = { category: x[2] || "", level: x[3] || "" }; order.push(x[0]); } });
  // Confirmed registrations per tid: one entry per pair, with both key spellings.
  const conf = {}; const confKeys = {};
  (rRes.data.values || []).forEach((r) => {
    if (r[1] !== formId) return;
    const rp = regParseReg(r);
    if (!["received", "approved", "imported"].includes(rp.status)) return;
    const tid = rp.category; if (!tid) return;
    const p1 = rp.data.player1 || {}, p2 = rp.data.player2 || {};
    const keys = [pairKey(p1.name, p2.name), pairKey(nm(p1), nm(p2))];
    const disp = `${nm(p1) || p1.name || "?"} / ${nm(p2) || p2.name || "?"}`;
    (conf[tid] = conf[tid] || []).push({ keys, disp });
    (confKeys[tid] = confKeys[tid] || new Set()); keys.forEach((k) => confKeys[tid].add(k));
    if (!meta[tid]) { meta[tid] = { category: "", level: "" }; if (!order.includes(tid)) order.push(tid); }
  });
  // Entrants per tid.
  const ent = {}; const entKeys = {};
  (eRes.data.values || []).forEach((x) => {
    const tid = x[0]; if (!tid) return;
    const k = pairKey(x[2], x[4]); const disp = `${x[2] || "?"} / ${x[4] || "?"}`;
    (ent[tid] = ent[tid] || []).push({ key: k, disp });
    (entKeys[tid] = entKeys[tid] || new Set()).add(k);
    if (!meta[tid]) { meta[tid] = { category: "", level: "" }; if (!order.includes(tid)) order.push(tid); }
  });
  const categories = order.map((tid) => {
    const ek = entKeys[tid] || new Set(); const ck = confKeys[tid] || new Set();
    const missingFromEntrants = (conf[tid] || []).filter((c) => !c.keys.some((k) => ek.has(k))).map((c) => c.disp);
    const extraInEntrants = (ent[tid] || []).filter((e) => !ck.has(e.key)).map((e) => e.disp);
    return {
      tournamentId: tid, category: meta[tid].category, level: meta[tid].level,
      approvedCount: (conf[tid] || []).length, entrantCount: (ent[tid] || []).length,
      missingFromEntrants, extraInEntrants,
      inSync: missingFromEntrants.length === 0 && extraInEntrants.length === 0,
    };
  });
  return respond(200, { success: true, eventId, categories });
}
// Admin: backfill entrant team names from registrations, for categories finalized
// BEFORE the custom team name was carried into the entrant. For each entrant of this
// category whose team name is blank, find the matching registration (same pair of
// players) and copy its custom team name. Idempotent — only fills blanks, never
// overwrites — so it is safe to run repeatedly.
async function tBackfillTeamNames(tid, body, params) {
  const sheets = getSheets(); await ensureTabs(sheets); await ensureRegTabs(sheets);
  const t = await tGetTournamentRow(sheets, tid);
  if (!t) return respond(404, { error: "Kategori tidak ditemukan." });
  const eventId = t.tournament.eventId;
  if (!regEventScopeOk(body, params, eventId)) return respond(403, { error: "Tidak berhak." });
  const pairKey = (a, b) => [normName(a), normName(b)].sort().join("|");
  // Map of pasangan (ternormalisasi) -> nama tim kustom, dari pendaftaran kategori ini.
  const formId = regFormIdForEvent(eventId);
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const nmOf = (p) => (p && p.match && p.match.name) || (p && p.name) || "";
  const tnByPair = new Map();
  (rRes.data.values || []).forEach((r) => {
    if (r[1] !== formId) return;
    const rp = regParseReg(r);
    if (rp.category !== tid) return;
    const tn = String((rp.data && rp.data.teamName) || "").trim();
    if (!tn) return;
    const p1 = rp.data.player1 || {}, p2 = rp.data.player2 || {};
    // Index by both the registered and the canonical (DB-matched) spelling so entrants
    // whose names were canonicalised at import still match.
    tnByPair.set(pairKey(p1.name, p2.name), tn);
    tnByPair.set(pairKey(nmOf(p1), nmOf(p2)), tn);
  });
  if (!tnByPair.size) return respond(200, { success: true, updated: 0, note: "Tidak ada nama tim kustom pada pendaftaran kategori ini." });
  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:K` });
  const updates = [];
  (eRes.data.values || []).forEach((x, i) => {
    if (x[0] !== tid) return;                 // kategori ini saja
    if (String(x[10] || "").trim()) return;   // sudah ada nama tim → jangan timpa
    const tn = tnByPair.get(pairKey(x[2], x[4]));
    if (tn) updates.push({ range: `${TABS.t_entrants}!K${i + 2}`, values: [[tn]] });
  });
  if (updates.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { valueInputOption: "USER_ENTERED", data: updates } });
  return respond(200, { success: true, updated: updates.length });
}
// Undang peserta waitlist untuk membayar (saat ada slot kosong).
async function regInvitePay(eventId, body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const regId = String((body && body.regId) || "").trim();
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const ri = rows.findIndex((r) => r[0] === regId && r[1] === formId);
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  const rp = regParseReg(rows[ri]);
  if (rp.status !== "waitlist") return respond(400, { error: "Hanya untuk pendaftar waitlist." });
  const token = require("crypto").randomBytes(8).toString("hex");
  const d = rp.data; d.payToken = token;
  await regUpdateRegStatus(sheets, ri, "invited", d);
  const cat = (config.categories || {})[rp.category] || {};
  const link = `${REG_PUBLIC_BASE}/bayar/${encodeURIComponent(eventId)}?r=${encodeURIComponent(regId)}&t=${token}`;
  const html = regEmailShell("A slot is available — please complete your payment", `
    <p>Good news! A slot has opened in <b>${escHtml(regCatDisplay(cat) || rp.category)}</b> (${escHtml(frow[1] || "")}), and the registration of <b>${escHtml(rp.team)}</b> can now continue.</p>
    <p>Total: <b>${cat.fee ? "Rp" + (parseInt(String(cat.fee).replace(/\D/g, "")) || 0).toLocaleString("id-ID") : "-"}</b></p>
    <p><a href="${link}" style="display:inline-block;background:#FF6A00;color:#0A0A0B;font-weight:700;text-decoration:none;padding:12px 20px;border-radius:8px">Continue to payment →</a></p>`);
  const sent = await regNotify([d.player1 && d.player1.email, d.player2 && d.player2.email], `Slot available — ${frow[1] || ""}`, html);
  return respond(200, { success: true, sent, regId });
}
// Peserta waitlist yang diundang mengunggah bukti transfer → status received.
async function regPay(body) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const eventId = String((body && body.eventId) || "").trim();
  const formId = regFormIdForEvent(eventId);
  const regId = String((body && body.regId) || "").trim();
  const token = String((body && body.token) || "").trim();
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = rRes.data.values || [];
  const ri = rows.findIndex((r) => r[0] === regId && r[1] === formId);
  if (ri < 0) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  const rp = regParseReg(rows[ri]);
  if (!rp.data.payToken || rp.data.payToken !== token) return respond(403, { error: "Link pembayaran tidak valid." });
  if (!["invited", "waitlist"].includes(rp.status)) return respond(400, { error: "Pembayaran sudah tidak diperlukan (status: " + rp.status + ")." });
  if (!body.proof) return respond(400, { error: "Bukti transfer wajib diunggah." });
  const frow = await regFindFormRow(sheets, formId);
  let config = {}; try { config = JSON.parse((frow && frow[4]) || "{}"); } catch (e) {}
  const folderId = config.driveFolderId || process.env.REG_DRIVE_FOLDER_ID || "";
  let payUrl = ""; try { payUrl = await uploadImageSmart(body.proof, `pay_${regId}_${Date.now()}.jpg`, folderId); } catch (e) {}
  const sr = ri + 2;
  const d = rp.data; delete d.payToken;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!H${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[payUrl]] } });
  await regUpdateRegStatus(sheets, ri, "received", d);
  return respond(200, { success: true });
}
// Info ringkas untuk halaman bayar (nominal + rekening).
async function regPayInfo(eventId, params) {
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const formId = regFormIdForEvent(eventId);
  const frow = await regFindFormRow(sheets, formId);
  if (!frow) return respond(404, { error: "Form tidak ditemukan." });
  let config = {}; try { config = JSON.parse(frow[4] || "{}"); } catch (e) {}
  const regId = (params && params.r) || "", token = (params && params.t) || "";
  const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const row = (rRes.data.values || []).find((r) => r[0] === regId && r[1] === formId);
  if (!row) return respond(404, { error: "Pendaftaran tidak ditemukan." });
  const rp = regParseReg(row);
  if (!rp.data.payToken || rp.data.payToken !== token) return respond(403, { error: "Link tidak valid." });
  const cat = (config.categories || {})[rp.category] || {};
  return respond(200, { team: rp.team, category: cat.label || rp.category, fee: cat.fee || "",
    account: (config.payment || {}).account || "", status: rp.status, eventName: frow[1] || "",
    theme: config.theme === "nightmode" ? "nightmode" : "daylight" });
}

// ==============================================================
// DEDUP + SEED AGENT  (fuzzy match di kode, AI hanya untuk judgment)
// ==============================================================
function ddNorm(s) {
  return String(s || "").toLowerCase()
    .normalize("NFKD").replace(/[\u0300-\u036f]/g, "")
    .replace(/[()]/g, " ")
    .replace(/[^a-z0-9 ]/g, " ")
    .replace(/\s+/g, " ").trim();
}
function ddTokens(s) { return ddNorm(s).split(" ").filter(Boolean); }
function ddLev(a, b) {
  const m = a.length, n = b.length;
  if (!m) return n; if (!n) return m;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    for (let j = 1; j <= n; j++) {
      const c = a[i - 1] === b[j - 1] ? 0 : 1;
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + c);
    }
    prev = cur;
  }
  return prev[n];
}
function ddSim(a, b) {
  const na = ddNorm(a), nb = ddNorm(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1;
  const ta = ddTokens(a), tb = ddTokens(b);
  const sa = new Set(ta), sb = new Set(tb);
  let inter = 0; sa.forEach((t) => { if (sb.has(t)) inter++; });
  const uni = new Set([...ta, ...tb]).size || 1;
  const jacc = inter / uni;
  const cont = inter / (Math.min(sa.size, sb.size) || 1);
  const L = Math.max(na.length, nb.length) || 1;
  const levR = 1 - ddLev(na, nb) / L;
  let score = Math.max(jacc, 0.55 * cont + 0.45 * levR, levR);
  if (Math.min(sa.size, sb.size) === 1) score = Math.min(score, 0.72); // nama 1 kata = ambigu
  return Math.round(score * 100) / 100;
}
function ddBand(s) { return s >= 0.92 ? "match" : s >= 0.75 ? "review" : "new"; }
function ddEloMap(eloRows) {
  const m = {};
  (eloRows || []).forEach((r) => {
    const nm = (r[1] || "").trim(); if (!nm) return;
    const key = nm.toLowerCase();
    const e = parseInt(r[2]), w = parseInt(r[4]) || 0, l = parseInt(r[5]) || 0, ts = r[6] || "";
    if (!m[key]) m[key] = { name: nm, elo: 1350, matches: 0, lastSeen: "" };
    if (!isNaN(e)) m[key].elo = e;        // baris terakhir = ELO terkini
    m[key].matches += w + l;
    if (ts > m[key].lastSeen) m[key].lastSeen = ts;
  });
  return m;
}
async function ddAiAdjudicate(pairs) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key || !pairs.length) return null;
  const list = pairs.map((p, i) => `${i}. "${p.a}"  vs  "${p.b}"`).join("\n");
  const prompt = `Kamu memverifikasi duplikat nama pemain padel Indonesia. Untuk tiap pasang, tentukan apakah MERUJUK ORANG YANG SAMA. Pertimbangkan: nama panggilan/julukan, inisial, variasi ejaan, urutan kata, tambahan kata dalam kurung. Hati-hati: nama depan umum yang sama (mis. "Andi") belum tentu orang sama.\nBalas HANYA JSON array, tanpa teks lain: [{"i":0,"same":true,"confidence":0.0,"reason":"singkat"}]\n\n${list}`;
  try {
    const r = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01" },
      body: JSON.stringify({ model: process.env.ANTHROPIC_MODEL || "claude-haiku-4-5-20251001", max_tokens: 1024, messages: [{ role: "user", content: prompt }] }),
    });
    const j = await r.json();
    let txt = (j.content || []).filter((c) => c.type === "text").map((c) => c.text).join("").trim();
    txt = txt.replace(/```json|```/g, "").trim();
    const arr = JSON.parse(txt);
    const out = {}; arr.forEach((o) => { out[o.i] = o; });
    return out;
  } catch (e) { console.error("ddAi:", e.message); return null; }
}
async function ddPlayersScan() {
  const sheets = getSheets();
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const players = (pRes.data.values || []).map((r) => {
    const em = eMap[(r[0] || "").toLowerCase()] || {};
    return { name: r[0] || "", ig: r[1] || "", verified: r[2] === "TRUE", gender: (r[4] || "M").toUpperCase(),
      region: r[5] || "", photoUrl: r[6] || "", elo: em.elo == null ? 1350 : em.elo, matches: em.matches || 0, lastSeen: em.lastSeen || "" };
  }).filter((p) => p.name);
  const parent = players.map((_, i) => i);
  const find = (x) => { while (parent[x] !== x) { parent[x] = parent[parent[x]]; x = parent[x]; } return x; };
  for (let i = 0; i < players.length; i++)
    for (let j = i + 1; j < players.length; j++)
      if (ddSim(players[i].name, players[j].name) >= 0.85) parent[find(i)] = find(j);
  const groups = {};
  players.forEach((p, i) => { const g = find(i); (groups[g] = groups[g] || []).push(p); });
  let clusters = Object.values(groups).filter((g) => g.length > 1).map((g) => {
    g.sort((a, b) => (b.matches - a.matches) || (b.verified - a.verified) || (b.elo - a.elo));
    return { canonical: g[0].name, members: g, maxScore: Math.max(...g.slice(1).map((m) => ddSim(g[0].name, m.name))) };
  });
  clusters.sort((a, b) => b.members.length - a.members.length || b.maxScore - a.maxScore);
  return respond(200, { clusters, totalPlayers: players.length, dupGroups: clusters.length });
}
async function ddMatch(body) {
  const sheets = getSheets();
  let inputs = [];
  if (body.formId) {
    await ensureRegTabs(sheets);
    const rres = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
    (rres.data.values || []).filter((r) => r[1] === body.formId).forEach((r) => inputs.push({ name: r[3] || "", regId: r[0], gender: r[4] || "", status: r[10] || "received" }));
  } else if (Array.isArray(body.names)) {
    inputs = body.names.map((n) => ({ name: String(n || "") }));
  }
  inputs = inputs.filter((x) => x.name.trim());
  if (!inputs.length) return respond(400, { error: "names atau formId wajib" });
  const defaultSeed = parseInt(body.defaultSeed) || 1350;
  const [pRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:K` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const eMap = ddEloMap(eRes.data.values || []);
  const players = (pRes.data.values || []).map((r) => ({ name: r[0] || "", gender: (r[4] || "M").toUpperCase(), region: r[5] || "" })).filter((p) => p.name);
  const results = inputs.map((inp) => {
    const cands = players.map((p) => {
      const em = eMap[p.name.toLowerCase()] || {};
      return { name: p.name, score: ddSim(inp.name, p.name), elo: em.elo == null ? 1350 : em.elo, matches: em.matches || 0, gender: p.gender, region: p.region };
    }).filter((c) => c.score >= 0.6).sort((a, b) => b.score - a.score).slice(0, 3);
    const best = cands[0];
    const band = best ? ddBand(best.score) : "new";
    return { input: inp.name, regId: inp.regId || null, regStatus: inp.status || null, status: band,
      suggestedSeed: band === "match" && best ? best.elo : defaultSeed, candidates: cands };
  });
  const reviewPairs = [], idxMap = [];
  results.forEach((res, ri) => { if (res.status === "review" && res.candidates[0]) { idxMap.push(ri); reviewPairs.push({ a: res.input, b: res.candidates[0].name }); } });
  const ai = await ddAiAdjudicate(reviewPairs);
  if (ai) {
    idxMap.forEach((ri, k) => {
      const v = ai[k]; if (!v) return;
      const res = results[ri];
      res.ai = { verdict: v.same ? "same" : "different", confidence: v.confidence, reason: v.reason };
      if (v.same && v.confidence >= 0.6) { res.status = "match"; res.suggestedSeed = res.candidates[0].elo; }
      else if (!v.same && v.confidence >= 0.6) { res.status = "new"; res.suggestedSeed = defaultSeed; }
    });
  }
  return respond(200, { results, aiUsed: !!ai, count: results.length });
}
async function ddApply(body) {
  const { regId, resolvedName, seed, action } = body; // action: "link" | "new"
  if (!regId) return respond(400, { error: "regId wajib" });
  const sheets = getSheets(); await ensureRegTabs(sheets);
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
  const rows = res.data.values || [];
  const ri = rows.findIndex((r) => r[0] === regId);
  if (ri < 0) return respond(404, { error: "Registrasi tidak ditemukan" });
  const sr = ri + 2, row = rows[ri];
  const finalName = (resolvedName || row[3] || "").trim();
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!D${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[finalName]] } });
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!K${sr}`, valueInputOption: "USER_ENTERED", requestBody: { values: [[action === "link" ? "linked" : "seeded"]] } });
  if (action !== "link") {
    const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:M` });
    const prows = pRes.data.values || [];
    const exists = prows.some((r) => (r[0] || "").toLowerCase() === finalName.toLowerCase());
    if (!exists) {
      const now = new Date().toISOString();
      const gender = (row[4] || "M").toUpperCase().startsWith("F") ? "F" : "M";
      // Tahap 5: bawa email/HP pendaftar ke baris pemain baru (email=identitas).
      let email = "", phone = "";
      try { const d = JSON.parse(row[8] || "{}"); [d.player1, d.player2].forEach((pp) => { if (pp && normName(pp.name) === normName(finalName)) { if (pp.email) email = String(pp.email).trim(); if (pp.phone) phone = String(pp.phone).trim(); } }); } catch (e) {}
      if (email) { const ne = normEmailLc(email); if (prows.some((r) => normEmailLc(r[11]) === ne)) email = ""; } // jaga keunikan
      await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:M`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [[finalName, "", "FALSE", finalName, gender, "", row[6] || "", "", now, "", "", email, phone]] } });
      await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED",
        requestBody: { values: [["INITIAL", finalName, parseInt(seed) || 1350, 0, 0, 0, now]] } });
    }
  }
  return respond(200, { success: true, name: finalName });
}
async function ddMerge(body) {
  const { canonical, aliases } = body;
  if (!canonical || !Array.isArray(aliases) || !aliases.length) return respond(400, { error: "canonical & aliases wajib" });
  const alset = new Set(aliases.filter((a) => a && a.toLowerCase() !== canonical.toLowerCase()).map((a) => a.toLowerCase()));
  if (!alset.size) return respond(400, { error: "tidak ada alias valid" });
  const sheets = getSheets();
  // 1) rebind ELO_Log kolom B (alias -> canonical), 1x tulis kolom B
  const eRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` });
  const eRows = eRes.data.values || [];
  let rebind = 0;
  const colB = eRows.map((r) => { const nm = r[1] || ""; if (alset.has(nm.toLowerCase())) { rebind++; return [canonical]; } return [nm]; });
  if (colB.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!B2:B${colB.length + 1}`, valueInputOption: "USER_ENTERED", requestBody: { values: colB } });
  // 2) rebind Registrations kolom D
  try {
    const rRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!A2:K` });
    const rRows = rRes.data.values || [];
    if (rRows.length) {
      const colD = rRows.map((r) => { const nm = r[3] || ""; return [alset.has(nm.toLowerCase()) ? canonical : nm]; });
      await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${TABS.registrations}!D2:D${colD.length + 1}`, valueInputOption: "USER_ENTERED", requestBody: { values: colD } });
    }
  } catch (e) { console.error("merge reg:", e.message); }
  // 3) hapus baris alias di Players (perlu sheetId, hapus dari bawah)
  let removed = 0;
  try {
    const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID, fields: "sheets(properties(sheetId,title))" });
    const sh = (meta.data.sheets || []).find((s) => s.properties.title === TABS.players);
    const sheetId = sh ? sh.properties.sheetId : null;
    const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:A` });
    const names = (pRes.data.values || []).map((r) => r[0] || "");
    const delRows = [];
    names.forEach((nm, i) => { if (alset.has(nm.toLowerCase())) delRows.push(i + 1); }); // i=0 -> sheet row 2 -> api index 1
    if (sheetId != null && delRows.length) {
      delRows.sort((a, b) => b - a);
      const requests = delRows.map((idx) => ({ deleteDimension: { range: { sheetId, dimension: "ROWS", startIndex: idx, endIndex: idx + 1 } } }));
      await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests } });
      removed = delRows.length;
    }
  } catch (e) { console.error("merge players:", e.message); }
  return respond(200, { success: true, canonical, merged: [...alset], eloRebind: rebind, playersRemoved: removed });
}

// ==============================================================
// RECAP TURNAMEN OTOMATIS  (fakta dihitung di kode, AI menulis caption)
// ==============================================================
function rcTeam(ent, id) { return (ent[id] && ent[id].team) || id || "?"; }
function rcAggregate(ms, has) {
  const agg = {};
  ms.filter((m) => has(m.scoreA) && has(m.scoreB)).forEach((m) => {
    const a = m.entrantA, b = m.entrantB, sa = Number(m.scoreA), sb = Number(m.scoreB);
    [a, b].forEach((e) => { if (!agg[e]) agg[e] = { id: e, w: 0, l: 0, gf: 0, ga: 0 }; });
    agg[a].gf += sa; agg[a].ga += sb; agg[b].gf += sb; agg[b].ga += sa;
    if (sa > sb) { agg[a].w++; agg[b].l++; } else if (sb > sa) { agg[b].w++; agg[a].l++; }
  });
  Object.values(agg).forEach((x) => { x.pd = x.gf - x.ga; });
  return agg;
}
async function tRecapData(sheets, id) {
  const [trRes, evRes, enRes, mRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }),
  ]);
  const trow = (trRes.data.values || []).find((x) => x[0] === id);
  if (!trow) return null;
  const ev = (evRes.data.values || []).find((x) => x[0] === trow[1]) || [];
  const catName = { WD: "Women's Doubles", MD: "Men's Doubles", XD: "Mixed Doubles" }[trow[2]] || trow[2] || "";
  const event = { name: ev[1] || "", venue: ev[2] || "", date: ev[3] || "", courts: parseInt(ev[5]) || 0 };
  const tournament = { category: catName, level: trow[3] || "", status: trow[7] || "" };
  const ent = {};
  (enRes.data.values || []).filter((x) => x[0] === id).forEach((x) => {
    ent[x[1]] = { id: x[1], team: `${x[2] || ""}${x[4] ? " & " + x[4] : ""}`, p1: x[2] || "", p2: x[4] || "", seed: parseInt(x[6]) || 0 };
  });
  const ms = (mRes.data.values || []).map(mapMatchRow).filter((m) => m.tournamentId === id);
  const has = (v) => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
  const done = ms.filter((m) => has(m.scoreA) && has(m.scoreB));
  if (!done.length) return { ready: false, tournament, event, totals: { entrants: Object.keys(ent).length, matchesDone: 0, matchesTotal: ms.length } };

  let points = 0; done.forEach((m) => { points += Number(m.scoreA) + Number(m.scoreB); });
  const agg = rcAggregate(done, has);
  const aggArr = Object.values(agg).sort((x, y) => y.pd - x.pd || y.w - x.w);
  const dominant = aggArr[0] ? { team: rcTeam(ent, aggArr[0].id), w: aggArr[0].w, l: aggArr[0].l, pd: aggArr[0].pd } : null;

  // Champion / runner-up: playoff bracket utama (round numerik tertinggi). Juara 3: round "BRONZE".
  const playoff = done.filter((m) => m.stage === "PLAYOFF");
  const mainPo = playoff.filter((m) => !/bronze/i.test(String(m.round)) && !isNaN(Number(m.round)));
  let champion = null, runnerUp = null, finalScore = "";
  if (mainPo.length) {
    const maxR = Math.max(...mainPo.map((m) => Number(m.round)));
    const fin = mainPo.filter((m) => Number(m.round) === maxR).slice(-1)[0];
    if (fin && fin.winner) {
      const loser = fin.entrantA === fin.winner ? fin.entrantB : fin.entrantA;
      champion = { team: rcTeam(ent, fin.winner), seed: (ent[fin.winner] || {}).seed || 0 };
      runnerUp = { team: rcTeam(ent, loser), seed: (ent[loser] || {}).seed || 0 };
      const wsA = fin.entrantA === fin.winner;
      finalScore = wsA ? `${fin.scoreA}-${fin.scoreB}` : `${fin.scoreB}-${fin.scoreA}`;
    }
  }
  const bronzeM = playoff.find((m) => /bronze/i.test(String(m.round)) && m.winner);
  const bronze = bronzeM ? { team: rcTeam(ent, bronzeM.winner) } : null;

  // Upset terbesar (seed pemenang < seed lawan, gap terbesar)
  let biggestUpset = null;
  done.forEach((m) => {
    if (!m.winner) return;
    const loser = m.entrantA === m.winner ? m.entrantB : m.entrantA;
    const ws = (ent[m.winner] || {}).seed || 0, ls = (ent[loser] || {}).seed || 0;
    if (ws && ls && ws < ls) {
      const gap = ls - ws;
      if (!biggestUpset || gap > biggestUpset.gap) {
        const wsA = m.entrantA === m.winner;
        biggestUpset = { winner: rcTeam(ent, m.winner), winnerSeed: ws, loser: rcTeam(ent, loser), loserSeed: ls, gap,
          score: wsA ? `${m.scoreA}-${m.scoreB}` : `${m.scoreB}-${m.scoreA}`, stage: m.stage === "PLAYOFF" ? "playoff" : "grup" };
      }
    }
  });

  // Blowout terbesar & playoff terketat
  let blowout = null, closest = null;
  done.forEach((m) => {
    const diff = Math.abs(Number(m.scoreA) - Number(m.scoreB));
    if (!blowout || diff > blowout.margin) blowout = { winner: rcTeam(ent, m.winner), score: `${m.scoreA}-${m.scoreB}`, margin: diff };
    if (m.stage === "PLAYOFF" && (!closest || diff < closest.margin)) closest = { a: rcTeam(ent, m.entrantA), b: rcTeam(ent, m.entrantB), score: `${m.scoreA}-${m.scoreB}`, margin: diff };
  });

  // Cinderella: seed terendah yang menembus playoff
  const poEntrants = new Set(); playoff.forEach((m) => { poEntrants.add(m.entrantA); poEntrants.add(m.entrantB); });
  let cinderella = null;
  poEntrants.forEach((eid) => {
    const s = (ent[eid] || {}).seed || 0; if (!s) return;
    if (!cinderella || s < cinderella.seed) cinderella = { team: rcTeam(ent, eid), seed: s };
  });

  // Juara grup
  const groups = {};
  done.filter((m) => m.stage === "GROUP").forEach((m) => { (groups[m.groupLabel] = groups[m.groupLabel] || []).push(m); });
  const groupWinners = Object.keys(groups).sort().map((g) => {
    const a = rcAggregate(groups[g], has);
    const top = Object.values(a).sort((x, y) => y.w - x.w || y.pd - x.pd)[0];
    return top ? { group: g, team: rcTeam(ent, top.id), w: top.w, pd: top.pd } : null;
  }).filter(Boolean);

  return { ready: true, tournament, event,
    totals: { entrants: Object.keys(ent).length, matchesDone: done.length, matchesTotal: ms.length, points },
    champion, runnerUp, finalScore, bronze, dominant, biggestUpset, blowout, closest, cinderella, groupWinners };
}
function rcFallback(f) {
  const L = [];
  L.push(`🏆 ${f.event.name || f.tournament.category} — Recap`);
  if (f.champion) L.push(`Juara: ${f.champion.team}${f.finalScore ? ` (final ${f.finalScore}${f.runnerUp ? " vs " + f.runnerUp.team : ""})` : ""}`);
  if (f.bronze) L.push(`Juara 3: ${f.bronze.team}`);
  if (f.biggestUpset) L.push(`Kejutan terbesar: ${f.biggestUpset.winner} menumbangkan ${f.biggestUpset.loser} (${f.biggestUpset.score})`);
  if (f.dominant) L.push(`Tim paling dominan: ${f.dominant.team} (${f.dominant.w}-${f.dominant.l}, selisih +${f.dominant.pd})`);
  if (f.cinderella && (!f.champion || f.cinderella.team !== f.champion.team)) L.push(`Cinderella: ${f.cinderella.team} tembus playoff dari seed terendah`);
  L.push(`${f.totals.matchesDone} match dimainkan, ${f.totals.points || 0} poin tercipta.`);
  const ig = L.join("\n") + "\n\n#padel #trekkr #turnamenpadel";
  return { ig, story: L.join("\n"), highlights: L.slice(1, 6), fallback: true };
}
async function rcAiWrite(facts, tone) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return null;
  const prompt = `Kamu copywriter media sosial untuk platform padel Trekkr. Tulis recap turnamen dari FAKTA berikut.\nWAJIB: hanya gunakan nama, tim, skor, dan angka yang ADA di fakta. JANGAN mengarang nama/skor/statistik apa pun.\nBahasa Indonesia, gaya ${tone || "energik"}. Sebut juara, runner-up, juara 3, kejutan/upset, dan tim dominan bila ada.\nBalas HANYA JSON valid tanpa teks lain:\n{"ig":"caption Instagram maks 90 kata, ada emoji secukupnya dan 4-6 hashtag relevan diakhir","story":"recap naratif 2-3 paragraf untuk caption panjang / broadcast WhatsApp","highlights":["3-5 highlight singkat satu baris"]}\n\nFAKTA:\n${JSON.stringify(facts)}`;
  try {
    const r = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01" },
      body: JSON.stringify({ model: process.env.ANTHROPIC_RECAP_MODEL || "claude-sonnet-4-6", max_tokens: 1400, messages: [{ role: "user", content: prompt }] }),
    });
    const j = await r.json();
    let txt = (j.content || []).filter((c) => c.type === "text").map((c) => c.text).join("").trim();
    txt = txt.replace(/```json|```/g, "").trim();
    const o = JSON.parse(txt);
    if (!o.ig) return null;
    return { ig: o.ig, story: o.story || o.ig, highlights: Array.isArray(o.highlights) ? o.highlights : [], fallback: false };
  } catch (e) { console.error("rcAi:", e.message); return null; }
}
async function tRecap(body) {
  const id = body.tournamentId;
  if (!id) return respond(400, { error: "tournamentId wajib" });
  const sheets = getSheets(); await ensureTabs(sheets);
  const facts = await tRecapData(sheets, id);
  if (!facts) return respond(404, { error: "Turnamen tidak ditemukan" });
  if (!facts.ready) return respond(200, { ready: false, facts, message: "Belum ada match selesai untuk turnamen ini." });
  let recap = await rcAiWrite(facts, body.tone);
  const aiUsed = !!recap;
  if (!recap) recap = rcFallback(facts);
  return respond(200, { ready: true, facts, recap, aiUsed });
}

// ==============================================================
// RECAP TURNAMEN OTOMATIS  (template sekarang, AI headline opsional)
// ==============================================================
function recapCatName(c) {
  const map = { WD: "Women's Doubles", MD: "Men's Doubles", XD: "Mixed Doubles", WS: "Women's", MS: "Men's" };
  return map[String(c || "").toUpperCase()] || c || "";
}
async function recapList() {
  const sheets = getSheets();
  const [tRes, eRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
  ]);
  const evMap = {};
  (eRes.data.values || []).forEach((r) => { evMap[r[0]] = { name: r[1] || "", venue: r[2] || "", date: r[3] || "" }; });
  const list = (tRes.data.values || []).map((x) => {
    const ev = evMap[x[1]] || {};
    return { tournamentId: x[0], eventId: x[1], category: x[2] || "", categoryName: recapCatName(x[2]),
      level: x[3] || "", status: x[7] || "", eventName: ev.name, venue: ev.venue, date: ev.date, createdAt: x[9] || "" };
  }).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
  return respond(200, { tournaments: list });
}
async function recapAiHeadline(facts) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return null;
  const prompt = `Kamu copywriter media sosial untuk platform padel "Trekkr". Dari fakta turnamen ini, buat 1 headline pendek (maksimal 6 kata, penuh energi) + 1 caption Instagram 2-3 baris (bahasa Indonesia santai, boleh emoji). Akhiri caption dengan "Rate. Compete. Rise. · trekkr.online".\nBalas HANYA JSON: {"headline":"...","caption":"..."}\n\nFAKTA:\n${JSON.stringify(facts)}`;
  try {
    const r = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01" },
      body: JSON.stringify({ model: process.env.ANTHROPIC_MODEL || "claude-haiku-4-5-20251001", max_tokens: 700, messages: [{ role: "user", content: prompt }] }),
    });
    const j = await r.json();
    let txt = (j.content || []).filter((c) => c.type === "text").map((c) => c.text).join("").trim().replace(/```json|```/g, "").trim();
    return JSON.parse(txt);
  } catch (e) { console.error("recapAi:", e.message); return null; }
}
async function recapBuild(tournamentId) {
  const sheets = getSheets();
  const [tRes, eRes, enRes, mRes, elRes] = await Promise.all([
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_tournaments}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_events}!A2:H` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_entrants}!A2:J` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.t_matches}!A2:P` }),
    sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A2:G` }),
  ]);
  const trow = (tRes.data.values || []).find((x) => x[0] === tournamentId);
  if (!trow) return respond(404, { error: "Tournament not found" });
  const eventId = trow[1], category = trow[2] || "", level = trow[3] || "";
  const ev = (eRes.data.values || []).find((x) => x[0] === eventId) || [];
  const event = { name: ev[1] || "Turnamen", venue: ev[2] || "", date: ev[3] || "", category, categoryName: recapCatName(category), level };

  // entrant map
  const emap = {};
  (enRes.data.values || []).filter((r) => r[0] === tournamentId).forEach((r) => {
    const p1 = r[2] || "", p2 = r[4] || "";
    emap[r[1]] = { label: p2 ? `${p1} / ${p2}` : p1, players: [p1, p2].filter(Boolean), seed: parseInt(r[6]) || 0 };
  });
  const lbl = (id) => (emap[id] ? emap[id].label : id || "—");

  const matches = (mRes.data.values || []).filter((r) => r[0] === tournamentId);
  const done = matches.filter((r) => r[14] === "DONE" && r[13]);

  // champion via playoff final (MAIN, round tertinggi)
  let champion = null, runnerUp = null, finalScore = null;
  const main = matches.filter((r) => r[2] === "PLAYOFF" && (r[4] || "") === "MAIN" && r[14] === "DONE" && r[13]);
  if (main.length) {
    const maxRound = Math.max(...main.map((r) => parseInt(r[5]) || 0));
    const fin = main.find((r) => (parseInt(r[5]) || 0) === maxRound);
    if (fin) { champion = fin[13]; runnerUp = fin[13] === fin[9] ? fin[10] : fin[9]; finalScore = fin[13] === fin[9] ? `${fin[11]}-${fin[12]}` : `${fin[12]}-${fin[11]}`; }
  }
  const bronzeM = matches.find((r) => r[2] === "PLAYOFF" && (r[4] || "") === "BRONZE" && r[14] === "DONE" && r[13]);
  const bronze = bronzeM ? bronzeM[13] : null;

  // MVP: kenaikan ELO terbesar di sesi event
  const sessionId = "SES_TRN_" + eventId;
  const gain = {};
  (elRes.data.values || []).forEach((r) => {
    if (r[0] === sessionId && r[1]) { gain[r[1]] = (gain[r[1]] || 0) + (parseInt(r[3]) || 0); }
  });
  let mvp = null;
  Object.keys(gain).forEach((nm) => { if (!mvp || gain[nm] > mvp.gain) mvp = { name: nm, gain: gain[nm] }; });

  // Upset terbesar: pemenang seed lebih rendah, gap terbesar
  let upset = null;
  done.forEach((r) => {
    const w = r[13], a = r[9], b = r[10], loser = w === a ? b : a;
    const sw = (emap[w] || {}).seed || 0, sl = (emap[loser] || {}).seed || 0;
    if (sw && sl && sw < sl) {
      const gapv = sl - sw, margin = Math.abs((parseInt(r[11]) || 0) - (parseInt(r[12]) || 0));
      if (!upset || gapv > upset.gap || (gapv === upset.gap && margin > upset.margin))
        upset = { winner: lbl(w), loser: lbl(loser), score: `${r[11]}-${r[12]}`, gap: gapv, margin };
    }
  });

  const teams = Object.keys(emap).length;
  const stats = {
    matches: done.length, teams,
    players: (enRes.data.values || []).filter((r) => r[0] === tournamentId).reduce((s, r) => s + [r[2], r[4]].filter(Boolean).length, 0),
    games: done.reduce((s, r) => s + (parseInt(r[11]) || 0) + (parseInt(r[12]) || 0), 0),
  };

  const recap = {
    event, finished: !!champion,
    champion: champion ? lbl(champion) : null, finalScore,
    runnerUp: runnerUp ? lbl(runnerUp) : null,
    bronze: bronze ? lbl(bronze) : null,
    mvp, upset: upset ? { winner: upset.winner, loser: upset.loser, score: upset.score } : null, stats,
  };

  // caption template baku
  const champLine = recap.champion ? `🏆 ${recap.champion} — JUARA ${event.categoryName || ""} ${event.name}!`.trim() : `📋 Recap ${event.name}`;
  let cap = champLine + "\n";
  if (recap.runnerUp) cap += `🥈 ${recap.runnerUp}\n`;
  if (recap.bronze) cap += `🥉 ${recap.bronze}\n`;
  cap += "\n";
  if (mvp) cap += `🔥 MVP: ${mvp.name} (${mvp.gain >= 0 ? "+" : ""}${mvp.gain} ELO)\n`;
  if (recap.upset) cap += `⚡ Upset: ${recap.upset.winner} kalahkan ${recap.upset.loser} ${recap.upset.score}\n`;
  cap += `\n${stats.teams} tim · ${stats.matches} match${event.venue ? " · " + event.venue : ""}\n\nRate. Compete. Rise. · trekkr.online`;
  recap.headline = recap.champion ? `${recap.champion} Juara!` : event.name;
  recap.caption = cap;

  // lapisan AI opsional
  const ai = await recapAiHeadline({ event: event.name, venue: event.venue, category: event.categoryName, champion: recap.champion, runnerUp: recap.runnerUp, bronze: recap.bronze, mvp, upset: recap.upset, stats });
  if (ai && ai.headline) recap.headline = ai.headline;
  if (ai && ai.caption) recap.caption = ai.caption;
  recap.aiUsed = !!ai;

  return respond(200, { recap });
}

// ==============================================================
// RANKED EVENT — 36-player two-phase tiered Mexicano (fixed-time)
// Ranking utama = selisih poin kumulatif; ELO global = tiebreak.
// Fase 1: 1 pool seeding. Fase 2: 3 tier (Emas/Perak/Perunggu) paralel
// di 6 court (2+2+2). Skeleton (main/istirahat + jam) dibuat di awal;
// court+partner+lawan diisi dinamis per gelombang dari klasemen.
// ==============================================================
const RE = { events: "RE_Events", players: "RE_Players", waves: "RE_Waves", matches: "RE_Matches" };
const RE_HEADERS = {
  RE_Events: ["Event_ID", "Name", "Venue", "Date", "Start_Time", "Status", "Phase", "Courts", "Match_Minutes", "P1_Waves", "P2_Waves", "Current_Wave", "Created_At", "Category"],
  RE_Players: ["Event_ID", "Player_ID", "Name", "Canonical", "Start_Elo", "Tier", "Claimed_At", "Status", "Level", "Gender"],
  RE_Waves: ["Event_ID", "Wave", "Phase", "Start_Time", "Status", "Rest_IDs"],
  RE_Matches: ["Event_ID", "Match_ID", "Wave", "Phase", "Tier", "Court", "A1", "A2", "B1", "B2", "Score_A", "Score_B", "Status", "Scorer", "Updated_At"],
};
let RE_READY = false;
let RE_QU = "";
async function reEnsureTabs(sheets) {
  if (RE_READY) return;
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = (meta.data.sheets || []).map((s) => s.properties.title);
  const toCreate = Object.keys(RE_HEADERS).filter((t) => !existing.includes(t));
  if (!toCreate.length) { RE_READY = true; return; }
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: toCreate.map((title) => ({ addSheet: { properties: { title } } })) } });
  for (const title of toCreate) {
    await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${title}!A1`, valueInputOption: "RAW", requestBody: { values: [RE_HEADERS[title]] } });
  }
  RE_READY = true;
}
async function reGet(sheets, tab, range, qu) {
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${tab}!${range}`, quotaUser: (qu || RE_QU) || undefined }).catch(() => ({ data: { values: [] } }));
  return r.data.values || [];
}
// One API read for many ranges + a 5s TTL cache: collapses per-request reads
// (5 tabs -> 1 call) and lets concurrent pollers within a 5s window share it.
// Quota: "read requests/min/user" counts the single service account, so this is
// the main lever against sheets.googleapis.com rate-limit errors.
let __reCache = {};
function reCacheClear() { __reCache = {}; }
async function reBatchGet(sheets, ranges, qu, fresh) {
  const key = ranges.join("|"), now = Date.now(), hit = __reCache[key];
  if (!fresh && hit && (now - hit.t) < 5000) return hit.data.map((a) => a.map((r) => (Array.isArray(r) ? r.slice() : r)));
  const res = await sheets.spreadsheets.values.batchGet({ spreadsheetId: SHEET_ID, ranges, quotaUser: (qu || RE_QU) || undefined }).catch(() => ({ data: { valueRanges: [] } }));
  const out = ranges.map((_, i) => ((res.data.valueRanges && res.data.valueRanges[i] && res.data.valueRanges[i].values) || []));
  __reCache[key] = { t: now, data: out };
  return out.map((a) => a.map((r) => (Array.isArray(r) ? r.slice() : r)));
}
function reEventObj(row) {
  return { id: row[0], name: row[1], venue: row[2], date: row[3], startTime: row[4], status: row[5] || "phase1", phase: parseInt(row[6]) || 1, courts: parseInt(row[7]) || 6, matchMinutes: parseInt(row[8]) || 15, p1Waves: parseInt(row[9]) || 5, p2Waves: parseInt(row[10]) || 6, currentWave: parseInt(row[11]) || 0, createdAt: row[12] || "", category: row[13] || "open" };
}
function rePlayerObj(row) {
  return { eventId: row[0], id: row[1], name: row[2], canonical: row[3] || row[2], startElo: parseInt(row[4]) || 1350, tier: row[5] || "", claimedAt: row[6] || "", status: row[7] || "active", level: row[8] || "", gender: (row[9] || "M").toUpperCase() };
}
function reMatchObj(row) {
  const sa = (row[10] === "" || row[10] == null) ? null : Number(row[10]);
  const sb = (row[11] === "" || row[11] == null) ? null : Number(row[11]);
  return { eventId: row[0], matchId: row[1], wave: parseInt(row[2]) || 0, phase: parseInt(row[3]) || 1, tier: row[4] || "", court: parseInt(row[5]) || 0, a: [row[6], row[7]], b: [row[8], row[9]], scoreA: sa, scoreB: sb, status: row[12] || "pending", scorer: row[13] || "", updatedAt: row[14] || "" };
}
function reWaveObj(row) {
  return { eventId: row[0], wave: parseInt(row[1]) || 0, phase: parseInt(row[2]) || 1, startTime: row[3] || "", status: row[4] || "pending", rest: String(row[5] || "").split(",").filter(Boolean) };
}
function reMatchView(m, nameById) {
  return { matchId: m.matchId, wave: m.wave, phase: m.phase, tier: m.tier, court: m.court, status: m.status, teamA: [nameById[m.a[0]] || "?", nameById[m.a[1]] || "?"], teamB: [nameById[m.b[0]] || "?", nameById[m.b[1]] || "?"], aIds: [m.a[0], m.a[1]], bIds: [m.b[0], m.b[1]], scoreA: m.scoreA, scoreB: m.scoreB };
}
// ELO state (global) from ELO_Log rows: latest elo + cumulative matchCount per name.
function reEloStateFromRows(rows) {
  const st = {};
  for (const r of rows) {
    if (!r[1]) continue;
    const k = normName(r[1]);
    if (!st[k]) st[k] = { name: r[1], elo: 1350, matchCount: 0, hist: 0 };
    const elo = parseInt(r[2]) || 1350, w = parseInt(r[4]) || 0, l = parseInt(r[5]) || 0;
    if (r[0] !== "INITIAL") { st[k].elo = elo; st[k].matchCount += w + l; st[k].hist++; }
    else if (st[k].hist === 0) st[k].elo = elo;
  }
  return st;
}
// Even rest spread: pick `restPerWave` resters each wave, fewest-rests-first,
// avoid back-to-back rest, random tiebreak.
function reBuildRest(ids, waves, restPerWave) {
  const cnt = {}; ids.forEach((id) => (cnt[id] = 0));
  let last = new Set(); const out = [];
  for (let w = 0; w < waves; w++) {
    if (restPerWave <= 0) { out.push([]); continue; }
    const pool = ids.slice().sort((x, y) => {
      if (cnt[x] !== cnt[y]) return cnt[x] - cnt[y];
      const lx = last.has(x) ? 1 : 0, ly = last.has(y) ? 1 : 0;
      if (lx !== ly) return lx - ly;
      return Math.random() - 0.5;
    });
    const rest = pool.slice(0, restPerWave);
    rest.forEach((id) => cnt[id]++);
    last = new Set(rest); out.push(rest);
  }
  return out;
}
// Pick `need` resters from active ids: fewest rests so far rest now, avoid
// resting the same players two waves running, random tiebreak. Makes wave
// generation robust to late arrivals / no-shows / dropouts.
function reChooseRest(ids, need, restCount, lastSet) {
  if (need <= 0) return [];
  const pool = ids.slice().sort((x, y) => {
    const rx = restCount[x] || 0, ry = restCount[y] || 0;
    if (rx !== ry) return rx - ry;
    const lx = lastSet && lastSet.has(x) ? 1 : 0, ly = lastSet && lastSet.has(y) ? 1 : 0;
    if (lx !== ly) return lx - ly;
    return Math.random() - 0.5;
  });
  return pool.slice(0, need);
}
// Canonical Mexicano pairing per court: top4 -> 1+4 vs 2+3, etc.
function rePairCourts(sortedIds, courtNums) {
  const pairs = [];
  for (let c = 0; c < courtNums.length; c++) {
    const g = sortedIds.slice(c * 4, c * 4 + 4);
    if (g.length < 4) break;
    pairs.push({ court: courtNums[c], a: [g[0], g[3]], b: [g[1], g[2]] });
  }
  return pairs;
}
// Standings by cumulative point-differential (primary), optional secondary diff
// (tieMatches, e.g. phase-1 for phase-2 ordering), then global ELO.
function reStandings(matches, playerIds, eloById, phaseFilter, tieMatches) {
  const diff = {}, played = {};
  playerIds.forEach((id) => { diff[id] = 0; played[id] = 0; });
  for (const m of matches) {
    if (m.status !== "done" || m.scoreA == null || m.scoreB == null) continue;
    if (phaseFilter && m.phase !== phaseFilter) continue;
    m.a.forEach((x) => { if (diff[x] != null) { diff[x] += (m.scoreA - m.scoreB); played[x]++; } });
    m.b.forEach((x) => { if (diff[x] != null) { diff[x] += (m.scoreB - m.scoreA); played[x]++; } });
  }
  const tdiff = {};
  if (tieMatches) {
    playerIds.forEach((id) => (tdiff[id] = 0));
    for (const m of tieMatches) {
      if (m.status !== "done" || m.scoreA == null) continue;
      m.a.forEach((x) => { if (tdiff[x] != null) tdiff[x] += (m.scoreA - m.scoreB); });
      m.b.forEach((x) => { if (tdiff[x] != null) tdiff[x] += (m.scoreB - m.scoreA); });
    }
  }
  const elo = (id) => (eloById[id] != null ? eloById[id] : 1350);
  const ordered = playerIds.slice().sort((x, y) => {
    if (diff[y] !== diff[x]) return diff[y] - diff[x];
    if (tieMatches && tdiff[y] !== tdiff[x]) return tdiff[y] - tdiff[x];
    return elo(y) - elo(x);
  });
  return { ordered, diff, played };
}
function reEloByIdMap(players, eloState) {
  const m = {};
  players.forEach((p) => { const s = eloState[normName(p.canonical || p.name)]; m[p.id] = s ? s.elo : p.startElo; });
  return m;
}

async function reListEvents() {
  const sheets = getSheets(); await reEnsureTabs(sheets);
  const [evRows] = await reBatchGet(sheets, [`${RE.events}!A2:N`]);
  return respond(200, { events: evRows.map(reEventObj) }, { "Cache-Control": "no-store" });
}

async function reCreateEvent(body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); reCacheClear();
  const defaultLevel = String(body.defaultLevel || "lower_bronze");
  const category = String(body.category || "open").toLowerCase(); // open|men|women|mixed
  const catGender = category === "men" ? "M" : (category === "women" ? "F" : "");
  const normGender = (g) => {
    const u = String(g || "").trim().toUpperCase();
    if (!u) return "";
    if (u === "F" || u[0] === "W" || u.startsWith("PUTRI") || u.startsWith("PEREMPUAN") || u.startsWith("CEW")) return "F";
    if (u === "M" || u[0] === "L" || u[0] === "M" || u.startsWith("PUTRA") || u.startsWith("PRIA") || u.startsWith("COW")) return "M";
    return "";
  };
  const roster = (body.players || []).map((p) => {
    if (p && typeof p === "object") return { name: String(p.name || "").trim(), level: String(p.level || "").trim(), gender: normGender(p.gender) };
    const parts = String(p || "").split("|");
    return { name: String(parts[0] || "").trim(), level: String(parts[1] || "").trim(), gender: normGender(parts[2]) };
  }).filter((x) => x.name);
  const N = roster.length;
  if (N < 24 || N % 12 !== 0) return respond(400, { error: `Jumlah pemain harus kelipatan 12 dan minimal 24 (sekarang ${N}). Ideal 36.` });
  const courts = parseInt(body.courts) || 6;
  const matchMinutes = parseInt(body.matchMinutes) || 15;
  const p1Waves = parseInt(body.p1Waves) || 5;
  const p2Waves = parseInt(body.p2Waves) || 6;
  const startTime = normClock(body.startTime) || "13:00";
  const interval = matchMinutes + 3;
  const eventId = genId("RE");
  const now = new Date().toISOString();
  const eloRows = await reGet(sheets, TABS.elo_log, "A2:G");
  const eloState = reEloStateFromRows(eloRows);
  const playerRows = roster.map((p) => {
    const k = normName(p.name);
    const lvl = p.level || defaultLevel;
    const elo = eloState[k] ? eloState[k].elo : levelToElo(lvl);
    const g = p.gender || catGender || "M";
    return [eventId, genId("REP"), p.name, p.name, elo, "", "", "active", lvl, g];
  });
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.events}!A:N`, valueInputOption: "USER_ENTERED", requestBody: { values: [[eventId, body.name || "Ranked Event", body.venue || "", body.date || "", startTime, "phase1", 1, courts, matchMinutes, p1Waves, p2Waves, 0, now, category]] } });
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.players}!A:J`, valueInputOption: "USER_ENTERED", requestBody: { values: playerRows } });
  // Seed an INITIAL ELO_Log row for anyone new to the global system, so their
  // first match is rated from their level floor (not the 1350 default).
  const seen = new Set();
  const initRows = [];
  playerRows.forEach((r) => {
    const k = normName(r[2]);
    if (eloState[k] || seen.has(k)) return;
    seen.add(k);
    initRows.push(["INITIAL", r[2], r[4], 0, 0, 0, now]);
  });
  if (initRows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: initRows } });
  await reRegisterGlobals(sheets, playerRows.map((r) => ({ name: r[2], gender: r[9] }))).catch((e) => console.error("re globals:", e));
  const waveRows = [];
  for (let w = 0; w < p1Waves; w++) waveRows.push([eventId, w + 1, 1, addMinutesToTime(startTime, w * interval), "pending", ""]);
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.waves}!A:F`, valueInputOption: "USER_ENTERED", requestBody: { values: waveRows } });
  return respond(200, { eventId, name: body.name || "Ranked Event", category, courts, matchMinutes, p1Waves, p2Waves, totalWaves: p1Waves + p2Waves, players: playerRows.map(rePlayerObj) });
}

// Register event participants into the global Players tab if they're not there
// yet, so their results show a real profile (gender) on trekkr.online.
async function reRegisterGlobals(sheets, people) {
  if (!people || !people.length) return;
  const pRes = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A2:A` }).catch(() => ({ data: { values: [] } }));
  const have = new Set((pRes.data.values || []).map((r) => normName(r[0])));
  const now = new Date().toISOString();
  const seen = new Set();
  const rows = [];
  for (const p of people) {
    const k = normName(p.name);
    if (!k || have.has(k) || seen.has(k)) continue;
    seen.add(k);
    rows.push([p.name, "", "FALSE", p.name, (p.gender || "M").toUpperCase(), "", "", "", now]);
  }
  if (rows.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.players}!A:I`, valueInputOption: "USER_ENTERED", requestBody: { values: rows } });
}

async function reGenerateWave(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:gen:" + eventId;
  const [evRows, allPRows, wRowsAll, mRowsAll, eloRows] = await reBatchGet(sheets,
    [`${RE.events}!A2:N`, `${RE.players}!A2:J`, `${RE.waves}!A2:F`, `${RE.matches}!A2:O`, `${TABS.elo_log}!A2:G`], null, true);
  const ei = evRows.findIndex((r) => r[0] === eventId);
  if (ei < 0) return respond(404, { error: "Event not found" });
  const ev = reEventObj(evRows[ei]);
  if (ev.status === "done") return respond(400, { error: "Event sudah selesai." });
  const players = allPRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const matches = mRowsAll.filter((r) => r[0] === eventId).map(reMatchObj);
  let waves = wRowsAll.filter((r) => r[0] === eventId).map(reWaveObj);
  const eloState = reEloStateFromRows(eloRows);
  const eloById = reEloByIdMap(players, eloState);
  const active = players.filter((p) => p.status !== "withdrawn");

  if (ev.currentWave > 0) {
    const cur = matches.filter((m) => m.wave === ev.currentWave);
    if (cur.length && cur.some((m) => m.status !== "done")) return respond(409, { error: `Gelombang ${ev.currentWave} belum lengkap skornya.` });
  }
  const totalWaves = ev.p1Waves + ev.p2Waves;
  if (ev.currentWave >= totalWaves) return respond(400, { error: "Semua gelombang sudah dibuat." });
  if (active.length < 4) return respond(400, { error: `Pemain aktif hanya ${active.length}. Minimal 4 untuk membuat gelombang.` });

  // rest balance: how many waves each player has sat out so far (active only),
  // plus who sat out the previous wave (to avoid back-to-back rest).
  const playedCount = {}; players.forEach((p) => (playedCount[p.id] = 0));
  matches.forEach((m) => [...m.a, ...m.b].forEach((id) => { if (playedCount[id] != null) playedCount[id]++; }));
  const restCount = {}; players.forEach((p) => (restCount[p.id] = Math.max(0, ev.currentWave - (playedCount[p.id] || 0))));
  const prevPlayed = new Set(); matches.filter((m) => m.wave === ev.currentWave).forEach((m) => [...m.a, ...m.b].forEach((id) => prevPlayed.add(id)));
  const lastResters = new Set(active.filter((p) => !prevPlayed.has(p.id)).map((p) => p.id));

  let phase = ev.phase, cutJustHappened = false;
  const tierOf = {}; players.forEach((p) => { if (p.tier) tierOf[p.id] = p.tier; });

  // CUT to phase 2 after the last phase-1 wave: tier only ACTIVE players.
  if (phase === 1 && ev.currentWave >= ev.p1Waves) {
    const act = active.slice();
    const st1 = reStandings(matches, act.map((p) => p.id), eloById, 1);
    const tierSize = Math.floor(act.length / 3);
    st1.ordered.forEach((id, i) => { tierOf[id] = i < tierSize ? "Emas" : (i < 2 * tierSize ? "Perak" : "Perunggu"); });
    const outP = allPRows.map((r) => { const c = r.slice(); while (c.length < 10) c.push(""); if (r[0] === eventId && tierOf[r[1]]) c[5] = tierOf[r[1]]; return c.slice(0, 10); });
    if (outP.length) await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.players}!A2:J${outP.length + 1}`, valueInputOption: "USER_ENTERED", requestBody: { values: outP } });
    const interval = ev.matchMinutes + 3;
    const lastP1Wave = waves.find((w) => w.wave === ev.p1Waves);
    const baseTime = lastP1Wave ? addMinutesToTime(lastP1Wave.startTime, interval) : addMinutesToTime(ev.startTime, ev.p1Waves * interval);
    const newWaveRows = [];
    for (let w = 0; w < ev.p2Waves; w++) newWaveRows.push([eventId, ev.p1Waves + w + 1, 2, addMinutesToTime(baseTime, w * interval), "pending", ""]);
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.waves}!A:F`, valueInputOption: "USER_ENTERED", requestBody: { values: newWaveRows } });
    waves = waves.concat(newWaveRows.map(reWaveObj));
    phase = 2; cutJustHappened = true;
  }

  const nextWaveNum = ev.currentWave + 1;
  const wave = waves.find((w) => w.wave === nextWaveNum);
  if (!wave) return respond(400, { error: `Slot gelombang ${nextWaveNum} tidak ditemukan.` });
  phase = wave.phase;
  const matchRows = []; const nowGen = new Date().toISOString();
  if (phase === 1) {
    const ids = active.map((p) => p.id);
    const courtsRun = Math.min(ev.courts, Math.floor(ids.length / 4));
    const need = ids.length - courtsRun * 4;
    const restS = new Set(reChooseRest(ids, need, restCount, lastResters));
    const playing = ids.filter((id) => !restS.has(id));
    const st = reStandings(matches, playing, eloById, 1);
    const courtNums = Array.from({ length: courtsRun }, (_, i) => i + 1);
    rePairCourts(st.ordered, courtNums).forEach((pr) => matchRows.push([eventId, genId("REM"), nextWaveNum, 1, "", pr.court, pr.a[0], pr.a[1], pr.b[0], pr.b[1], "", "", "pending", "", nowGen]));
  } else {
    const cpt = Math.floor(ev.courts / 3);
    const tiers = ["Emas", "Perak", "Perunggu"];
    const tieMatches = matches.filter((m) => m.phase === 1);
    tiers.forEach((t, ti) => {
      const ids = active.filter((p) => tierOf[p.id] === t).map((p) => p.id);
      const courtsRun = Math.min(cpt, Math.floor(ids.length / 4));
      if (courtsRun < 1) return;
      const need = ids.length - courtsRun * 4;
      const restS = new Set(reChooseRest(ids, need, restCount, lastResters));
      const playing = ids.filter((id) => !restS.has(id));
      const st = reStandings(matches, playing, eloById, 2, tieMatches);
      const courtsForTier = Array.from({ length: courtsRun }, (_, i) => ti * cpt + i + 1);
      rePairCourts(st.ordered, courtsForTier).forEach((pr) => matchRows.push([eventId, genId("REM"), nextWaveNum, 2, t, pr.court, pr.a[0], pr.a[1], pr.b[0], pr.b[1], "", "", "pending", "", nowGen]));
    });
  }
  if (!matchRows.length) return respond(400, { error: "Tidak ada pemain aktif yang cukup untuk membentuk court di gelombang ini." });
  await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.matches}!A:O`, valueInputOption: "USER_ENTERED", requestBody: { values: matchRows } });
  const erow = evRows[ei].slice(); while (erow.length < 14) erow.push("");
  erow[5] = phase === 2 ? "phase2" : "phase1"; erow[6] = phase; erow[11] = nextWaveNum;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.events}!A${ei + 2}:N${ei + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [erow.slice(0, 14)] } });
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  reCacheClear();
  return respond(200, { wave: nextWaveNum, phase, cut: cutJustHappened, startTime: wave.startTime, matches: matchRows.map((r) => reMatchView(reMatchObj(r), nameById)) });
}

async function reRoster(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:roster:" + eventId;
  const action = String(body.action || "");
  const pRows = await reGet(sheets, RE.players, "A2:J");
  if (action === "add") {
    const name = String(body.name || "").trim();
    if (!name) return respond(400, { error: "Nama wajib." });
    const evRows = await reGet(sheets, RE.events, "A2:N");
    const evRow = evRows.find((r) => r[0] === eventId);
    if (!evRow) return respond(404, { error: "Event not found" });
    const ev = reEventObj(evRow);
    const eloRows = await reGet(sheets, TABS.elo_log, "A2:G");
    const eloState = reEloStateFromRows(eloRows);
    const level = String(body.level || "lower_bronze");
    const elo = eloState[normName(name)] ? eloState[normName(name)].elo : levelToElo(level);
    const gender = (String(body.gender || (ev.category === "men" ? "M" : ev.category === "women" ? "F" : "M")).toUpperCase()[0] === "F") ? "F" : "M";
    let tier = "";
    if (ev.phase >= 2) tier = body.tier || "Perunggu"; // late arrival in phase 2 joins a tier
    const row = [eventId, genId("REP"), name, name, elo, tier, "", "active", level, gender];
    await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${RE.players}!A:J`, valueInputOption: "USER_ENTERED", requestBody: { values: [row] } });
    if (!eloState[normName(name)]) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: [["INITIAL", name, elo, 0, 0, 0, new Date().toISOString()]] } });
    await reRegisterGlobals(sheets, [{ name, gender }]).catch((e) => console.error("re globals:", e));
    reCacheClear();
    return respond(200, { ok: true, player: rePlayerObj(row) });
  }
  const abs = pRows.findIndex((r) => r[0] === eventId && r[1] === body.playerId);
  if (abs < 0) return respond(404, { error: "Pemain tidak ditemukan" });
  const row = pRows[abs].slice(); while (row.length < 10) row.push("");
  if (action === "withdraw") row[7] = "withdrawn";
  else if (action === "reactivate") row[7] = "active";
  else if (action === "setlevel") { row[8] = String(body.level || row[8]); row[4] = levelToElo(row[8]); }
  else if (action === "setgender") { row[9] = (String(body.gender || "").toUpperCase()[0] === "F") ? "F" : "M"; }
  else return respond(400, { error: "action tidak dikenal (add/withdraw/reactivate/setlevel/setgender)" });
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.players}!A${abs + 2}:J${abs + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [row.slice(0, 10)] } });
  reCacheClear();
  return respond(200, { ok: true, player: rePlayerObj(row) });
}

async function reSwapPlayer(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:swap:" + eventId;
  const { matchId, outPlayerId, inPlayerId } = body;
  if (!matchId || !outPlayerId || !inPlayerId) return respond(400, { error: "matchId, outPlayerId, inPlayerId wajib." });
  if (outPlayerId === inPlayerId) return respond(400, { error: "Pemain keluar & masuk sama." });
  const [mRows, pRows] = await reBatchGet(sheets, [`${RE.matches}!A2:O`, `${RE.players}!A2:J`], null, true);
  const idx = mRows.findIndex((r) => r[0] === eventId && r[1] === matchId);
  if (idx < 0) return respond(404, { error: "Match tidak ditemukan." });
  const m = reMatchObj(mRows[idx]);
  if (m.status === "done") return respond(409, { error: "Match sudah ada skornya, tidak bisa diganti." });
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const inP = players.find((p) => p.id === inPlayerId);
  if (!inP) return respond(404, { error: "Pemain pengganti tidak ditemukan." });
  if (inP.status === "withdrawn") return respond(400, { error: "Pengganti berstatus withdrawn. Aktifkan dulu." });
  const sameWave = mRows.filter((r) => r[0] === eventId && parseInt(r[2]) === m.wave).map(reMatchObj);
  const clash = sameWave.find((x) => x.matchId !== matchId && [...x.a, ...x.b].includes(inPlayerId));
  if (clash) return respond(409, { error: `Pengganti sudah main di court ${clash.court} gelombang ini.` });
  const row = mRows[idx].slice(); while (row.length < 15) row.push("");
  let pos = -1;[6, 7, 8, 9].forEach((c) => { if (row[c] === outPlayerId) pos = c; });
  if (pos < 0) return respond(400, { error: "Pemain yang diganti tidak ada di match ini." });
  row[pos] = inPlayerId;
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.matches}!A${idx + 2}:O${idx + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [row.slice(0, 15)] } });
  reCacheClear();
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  return respond(200, { ok: true, match: reMatchView(reMatchObj(row), nameById) });
}

// Delete data rows (row 2+) whose column `colIdx` equals `matchVal`, bottom-up
// via deleteDimension (safe, no full-sheet rewrite). Returns count deleted.
async function reDeleteMatching(sheets, sheetId, tabTitle, range, colIdx, matchVal) {
  const rows = await reGet(sheets, tabTitle, range);
  const dels = [];
  rows.forEach((r, i) => { if ((r[colIdx] || "") === matchVal) dels.push(i + 1); }); // i+1: header is sheet row 1 (index 0)
  if (!dels.length) return 0;
  dels.sort((a, b) => b - a);
  const requests = dels.map((rowIndex) => ({ deleteDimension: { range: { sheetId, dimension: "ROWS", startIndex: rowIndex, endIndex: rowIndex + 1 } } }));
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests } });
  return dels.length;
}

// Cleanup tool. body: { elo (default true), venue, event }.
// elo   -> remove this event's ELO_Log rows (session SES_RE_<id>) so global ELO is restored
// venue -> remove this event's rows from the venue weekly log
// event -> delete all RE_* rows for this event
async function rePurge(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:purge:" + eventId;
  const opt = body || {};
  const doElo = opt.elo !== false, doVenue = !!opt.venue, doEvent = !!opt.event;
  const removed = { elo: 0, venue: 0, events: 0, players: 0, waves: 0, matches: 0 };
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const idOf = (t) => { const s = (meta.data.sheets || []).find((x) => x.properties.title === t); return s ? s.properties.sheetId : null; };
  if (doElo) {
    const id = idOf(TABS.elo_log);
    if (id != null) removed.elo = await reDeleteMatching(sheets, id, TABS.elo_log, "A2:G", 0, "SES_RE_" + eventId);
  }
  if (doVenue) {
    const evRows = await reGet(sheets, RE.events, "A2:N");
    const ev = evRows.find((r) => r[0] === eventId);
    if (ev && ev[2]) { try { await writeTournamentVenueRows(sheets, ev[2], [], "RE_" + eventId); removed.venue = 1; } catch (e) { console.error("venue purge:", e); } }
  }
  if (doEvent) {
    for (const [tab, range, key] of [[RE.matches, "A2:O", "matches"], [RE.waves, "A2:F", "waves"], [RE.players, "A2:J", "players"], [RE.events, "A2:N", "events"]]) {
      const id = idOf(tab);
      if (id != null) removed[key] = await reDeleteMatching(sheets, id, tab, range, 0, eventId);
    }
  }
  reCacheClear();
  return respond(200, { ok: true, removed });
}

// Recompute this event's ELO accurately so the player passports are correct:
// purge the event's existing ELO rows, seed INITIAL at each new player's level
// floor, then replay every finished match in time order with the proper base.
async function reRebuildElo(eventId) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:rebuild:" + eventId;
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const idOf = (t) => { const s = (meta.data.sheets || []).find((x) => x.properties.title === t); return s ? s.properties.sheetId : null; };
  const eloId = idOf(TABS.elo_log);
  let purged = 0;
  if (eloId != null) purged = await reDeleteMatching(sheets, eloId, TABS.elo_log, "A2:G", 0, "SES_RE_" + eventId);
  const [pRows, mRows, eloRows] = await reBatchGet(sheets, [`${RE.players}!A2:J`, `${RE.matches}!A2:O`, `${TABS.elo_log}!A2:G`], null, true);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const nameById = {}, startById = {}; players.forEach((p) => { nameById[p.id] = p.canonical || p.name; startById[p.id] = p.startElo; });
  const eloState = reEloStateFromRows(eloRows);
  const now = new Date().toISOString();
  const base = {}, mc = {}, initRows = [];
  const ensure = (id) => {
    if (base[id] != null) return;
    const nm = nameById[id] || id; const s = eloState[normName(nm)];
    if (s) { base[id] = s.elo; mc[id] = s.matchCount; }
    else { base[id] = startById[id] != null ? startById[id] : 1350; mc[id] = 0; initRows.push(["INITIAL", nm, base[id], 0, 0, 0, now]); }
  };
  const matches = mRows.filter((r) => r[0] === eventId).map(reMatchObj).filter((m) => m.status === "done" && m.scoreA != null);
  matches.sort((a, b) => (a.updatedAt || "").localeCompare(b.updatedAt || "") || a.wave - b.wave || a.court - b.court);
  const sess = "SES_RE_" + eventId;
  const replay = [];
  for (const m of matches) {
    const ids = [m.a[0], m.a[1], m.b[0], m.b[1]];
    ids.forEach(ensure);
    const P = ids.map((id) => ({ name: nameById[id] || id, elo: base[id], matchCount: mc[id] }));
    const res = rmCalcElo(P[0], P[1], P[2], P[3], m.scoreA, m.scoreB);
    const ts = m.updatedAt || now;
    res.forEach((r, i) => { const id = ids[i]; base[id] = r.newElo; mc[id] += (r.w + r.l); replay.push([sess, P[i].name, r.newElo, r.delta, r.w, r.l, ts]); });
  }
  const out = initRows.concat(replay);
  if (out.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: out } });
  reCacheClear();
  return respond(200, { ok: true, purgedWrongRows: purged, seededInitial: initRows.length, ratedMatches: replay.length, matches: matches.length });
}

async function reSubmitScore(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:score:" + eventId;
  const matchId = body.matchId;
  const scoreA = Math.max(0, Math.round(Number(body.scoreA)));
  const scoreB = Math.max(0, Math.round(Number(body.scoreB)));
  if (!matchId || isNaN(scoreA) || isNaN(scoreB)) return respond(400, { error: "matchId, scoreA, scoreB wajib." });
  const [mRows, pRows, eloRows] = await reBatchGet(sheets,
    [`${RE.matches}!A2:O`, `${RE.players}!A2:J`, `${TABS.elo_log}!A2:G`], null, true);
  const idx = mRows.findIndex((r) => r[0] === eventId && r[1] === matchId);
  if (idx < 0) return respond(404, { error: "Match not found" });
  const m = reMatchObj(mRows[idx]);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.canonical || p.name));
  const pById = {}; players.forEach((p) => (pById[p.id] = p.startElo));
  const eloState = reEloStateFromRows(eloRows);
  const getP = (id) => {
    const nm = nameById[id] || id;
    const s = eloState[normName(nm)];
    const startById = pById[id];
    const base = s ? s.elo : (startById != null ? startById : 1350);
    return { name: nm, elo: base, matchCount: s ? s.matchCount : 0 };
  };
  const now = new Date().toISOString();
  const appended = [];
  try {
    const P = [getP(m.a[0]), getP(m.a[1]), getP(m.b[0]), getP(m.b[1])];
    const res = rmCalcElo(P[0], P[1], P[2], P[3], scoreA, scoreB);
    const sess = "SES_RE_" + eventId;
    res.forEach((r, i) => appended.push([sess, P[i].name, r.newElo, r.delta, r.w, r.l, now]));
  } catch (e) { console.error("re elo:", e); }
  if (appended.length) await sheets.spreadsheets.values.append({ spreadsheetId: SHEET_ID, range: `${TABS.elo_log}!A:G`, valueInputOption: "USER_ENTERED", requestBody: { values: appended } });
  const rowNum = idx + 2;
  const updated = [eventId, m.matchId, m.wave, m.phase, m.tier, m.court, m.a[0], m.a[1], m.b[0], m.b[1], scoreA, scoreB, "done", body.scorer || "", now];
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.matches}!A${rowNum}:O${rowNum}`, valueInputOption: "USER_ENTERED", requestBody: { values: [updated] } });
  const waveMatches = mRows.filter((r) => r[0] === eventId && parseInt(r[2]) === m.wave).map(reMatchObj);
  const remaining = waveMatches.filter((x) => x.matchId !== m.matchId && x.status !== "done").length;
  const waveComplete = remaining === 0;
  let eventDone = false;
  if (waveComplete) {
    const evRows = await reGet(sheets, RE.events, "A2:N");
    const ei = evRows.findIndex((r) => r[0] === eventId);
    if (ei >= 0) {
      const ev = reEventObj(evRows[ei]);
      if (ev.currentWave >= ev.p1Waves + ev.p2Waves) {
        const row = evRows[ei].slice(); while (row.length < 14) row.push(""); row[5] = "done";
        await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.events}!A${ei + 2}:N${ei + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [row.slice(0, 14)] } });
        eventDone = true;
      }
      // Sync this event's finished matches into the venue weekly log (idempotent).
      if (ev.venue) {
        try {
          const allDone = mRows.filter((r) => r[0] === eventId).map(reMatchObj);
          allDone.push({ ...m, scoreA, scoreB, status: "done" }); // include the just-saved one
          const vrows = reVenueRows(ev, players, allDone);
          if (vrows.length) await writeTournamentVenueRows(sheets, ev.venue, vrows, "RE_" + eventId);
        } catch (e) { console.error("re venue sync:", e); }
      }
    }
  }
  reCacheClear();
  return respond(200, { ok: true, matchId, scoreA, scoreB, waveComplete, eventDone });
}

// Build venue weekly-log rows from finished event matches.
// Columns: [Week, Date, P1_T1, P2_T1, P1_T2, P2_T2, Score_T1, Score_T2, Gender, Source_URL]
function reVenueRows(event, players, matches) {
  const nameById = {}, genderById = {};
  players.forEach((p) => { nameById[p.id] = p.name; genderById[p.id] = p.gender || "M"; });
  const wk = `W${getWeekNumber(new Date())}`;
  const date = event.date || new Date().toISOString().split("T")[0];
  const seen = new Set();
  const out = [];
  matches.forEach((m) => {
    if (m.status !== "done" || m.scoreA == null || m.scoreB == null) return;
    if (seen.has(m.matchId)) return; seen.add(m.matchId);
    const gs = [...m.a, ...m.b].map((id) => genderById[id] || "M");
    const g = gs.every((x) => x === gs[0]) ? gs[0] : "X";
    out.push([wk, date, nameById[m.a[0]] || "", nameById[m.a[1]] || "", nameById[m.b[0]] || "", nameById[m.b[1]] || "", m.scoreA, m.scoreB, g, "RE_" + event.id]);
  });
  return out;
}

async function reScorerView(eventId, set) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:scorer:" + String(set || "A").toUpperCase() + ":" + eventId;
  const [evRows, pRows, mRows] = await reBatchGet(sheets, [`${RE.events}!A2:N`, `${RE.players}!A2:J`, `${RE.matches}!A2:O`]);
  const ev = evRows.find((r) => r[0] === eventId); if (!ev) return respond(404, { error: "Event not found" });
  const event = reEventObj(ev);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  const matches = mRows.filter((r) => r[0] === eventId).map(reMatchObj);
  const cur = matches.filter((m) => m.wave === event.currentWave);
  const doneAll = cur.filter((m) => m.status === "done").length;
  const half = Math.floor(event.courts / 2);
  const S = String(set || "A").toUpperCase();
  const filt = S === "A" ? (c) => c <= half : (c) => c > half;
  const mine = cur.filter((m) => filt(m.court)).sort((a, b) => a.court - b.court).map((m) => reMatchView(m, nameById));
  return respond(200, {
    event: { id: event.id, name: event.name, currentWave: event.currentWave, phase: event.phase, matchMinutes: event.matchMinutes },
    set: S, courts: S === "A" ? `1-${half}` : `${half + 1}-${event.courts}`,
    progress: { done: doneAll, total: cur.length },
    matches: mine,
    canGenerateNext: cur.length > 0 && doneAll === cur.length && event.currentWave < event.p1Waves + event.p2Waves,
  }, { "Cache-Control": "no-store" });
}

async function rePlayerView(eventId, playerId) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:p:" + playerId;
  const [evRows, pRows, wRows, mRows, eloRows] = await reBatchGet(sheets, [`${RE.events}!A2:N`, `${RE.players}!A2:J`, `${RE.waves}!A2:F`, `${RE.matches}!A2:O`, `${TABS.elo_log}!A2:G`]);
  const ev = evRows.find((r) => r[0] === eventId); if (!ev) return respond(404, { error: "Event not found" });
  const event = reEventObj(ev);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const me = players.find((p) => p.id === playerId); if (!me) return respond(404, { error: "Pemain tidak ditemukan" });
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  const matches = mRows.filter((r) => r[0] === eventId).map(reMatchObj);
  const waves = wRows.filter((r) => r[0] === eventId).map(reWaveObj).sort((a, b) => a.wave - b.wave);
  const eloState = reEloStateFromRows(eloRows);
  const eloById = reEloByIdMap(players, eloState);
  const generated = new Set(matches.map((m) => m.wave));
  const sched = waves.map((w) => {
    const mm = matches.find((m) => m.wave === w.wave && (m.a.includes(playerId) || m.b.includes(playerId)));
    if (mm) {
      const onA = mm.a.includes(playerId);
      const partner = (onA ? mm.a : mm.b).find((x) => x !== playerId);
      const opp = onA ? mm.b : mm.a;
      const myScore = onA ? mm.scoreA : mm.scoreB, oppScore = onA ? mm.scoreB : mm.scoreA;
      return { wave: w.wave, phase: w.phase, time: w.startTime, rest: false, court: mm.court, tier: mm.tier, partner: nameById[partner] || "?", opponents: opp.map((x) => nameById[x] || "?"), status: mm.status, myScore, oppScore };
    }
    // generated wave but I'm not in it -> I rested; not generated yet -> scheduled
    if (generated.has(w.wave)) return { wave: w.wave, phase: w.phase, time: w.startTime, rest: true, court: null, status: "rest" };
    return { wave: w.wave, phase: w.phase, time: w.startTime, rest: false, court: null, status: "scheduled" };
  });
  const next = me.status === "withdrawn" ? null : sched.find((s) => !s.rest && s.status !== "done" && s.status !== "rest");
  const statPhase = event.phase >= 2 ? 2 : 1;
  const tieM = event.phase >= 2 ? matches.filter((m) => m.phase === 1) : null;
  const stAll = reStandings(matches, players.map((p) => p.id), eloById, statPhase, tieM);
  let ord = [];
  if (event.phase >= 2 && players.some((p) => p.tier)) {
    for (const t of ["Emas", "Perak", "Perunggu"]) {
      const ids = players.filter((p) => p.tier === t).map((p) => p.id);
      const s = reStandings(matches, ids, eloById, 2, tieM);
      ord = ord.concat(s.ordered.map((id) => ({ id, tier: t })));
    }
  } else {
    ord = stAll.ordered.map((id) => ({ id, tier: "" }));
  }
  const inOrd = new Set(ord.map((o) => o.id));
  stAll.ordered.filter((id) => !inOrd.has(id)).forEach((id) => ord.push({ id, tier: "" }));
  const statusById = {}; players.forEach((p) => (statusById[p.id] = p.status));
  const ranking = ord.map((o, i) => ({ rank: i + 1, playerId: o.id, name: nameById[o.id], tier: o.tier, diff: stAll.diff[o.id] || 0, me: o.id === playerId, withdrawn: statusById[o.id] === "withdrawn" }));
  const myRank = ranking.findIndex((r) => r.me) + 1;
  return respond(200, {
    event: { id: event.id, name: event.name, status: event.status, phase: event.phase, startTime: event.startTime },
    me: { id: me.id, name: me.name, tier: me.tier, elo: eloById[me.id], diff: stAll.diff[playerId] || 0, played: stAll.played[playerId] || 0, rank: myRank, scopeSize: players.length, status: me.status, level: me.level },
    next: next || null, schedule: sched, ranking,
  }, { "Cache-Control": "no-store" });
}

async function reRanking(eventId) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:rank:" + eventId;
  const [evRows, pRows, mRows, eloRows] = await reBatchGet(sheets, [`${RE.events}!A2:N`, `${RE.players}!A2:J`, `${RE.matches}!A2:O`, `${TABS.elo_log}!A2:G`]);
  const ev = evRows.find((r) => r[0] === eventId); if (!ev) return respond(404, { error: "Event not found" });
  const event = reEventObj(ev);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  const matches = mRows.filter((r) => r[0] === eventId).map(reMatchObj);
  const eloState = reEloStateFromRows(eloRows);
  const eloById = reEloByIdMap(players, eloState);
  const phaseForStats = event.phase >= 2 ? 2 : 1;
  const tieM = event.phase >= 2 ? matches.filter((m) => m.phase === 1) : null;
  const stAll = reStandings(matches, players.map((p) => p.id), eloById, phaseForStats, tieM);
  let ordered = [];
  if (event.phase >= 2 && players.some((p) => p.tier)) {
    for (const t of ["Emas", "Perak", "Perunggu"]) {
      const ids = players.filter((p) => p.tier === t).map((p) => p.id);
      const st = reStandings(matches, ids, eloById, 2, tieM);
      ordered = ordered.concat(st.ordered.map((id) => ({ id, tier: t })));
    }
  } else {
    ordered = stAll.ordered.map((id) => ({ id, tier: "" }));
  }
  const inOrd = new Set(ordered.map((o) => o.id));
  stAll.ordered.filter((id) => !inOrd.has(id)).forEach((id) => ordered.push({ id, tier: "" }));
  const statusById = {}; players.forEach((p) => (statusById[p.id] = p.status));
  const ranking = ordered.map((o, i) => ({ rank: i + 1, playerId: o.id, name: nameById[o.id], tier: o.tier, diff: stAll.diff[o.id] || 0, played: stAll.played[o.id] || 0, elo: eloById[o.id] || 1350, withdrawn: statusById[o.id] === "withdrawn" }));
  return respond(200, { event: { id: event.id, name: event.name, status: event.status, phase: event.phase }, ranking, final: event.status === "done" }, { "Cache-Control": "no-store" });
}

async function reClaim(eventId, body) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:claim:" + eventId;
  const pRows = await reGet(sheets, RE.players, "A2:J");
  const abs = pRows.findIndex((r) => r[0] === eventId && (r[1] === body.playerId || normName(r[2]) === normName(body.name || "")));
  if (abs < 0) return respond(404, { error: "Pemain tidak ditemukan" });
  const row = pRows[abs].slice(); while (row.length < 10) row.push(""); row[6] = new Date().toISOString();
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET_ID, range: `${RE.players}!A${abs + 2}:J${abs + 2}`, valueInputOption: "USER_ENTERED", requestBody: { values: [row.slice(0, 10)] } });
  reCacheClear();
  return respond(200, { ok: true, playerId: row[1], name: row[2] });
}

async function reGetEvent(eventId) {
  const sheets = getSheets(); await reEnsureTabs(sheets); RE_QU = "re:ev:" + eventId;
  const [evRows, pRows, wRows, mRows, eloRows] = await reBatchGet(sheets, [`${RE.events}!A2:N`, `${RE.players}!A2:J`, `${RE.waves}!A2:F`, `${RE.matches}!A2:O`, `${TABS.elo_log}!A2:G`]);
  const ev = evRows.find((r) => r[0] === eventId); if (!ev) return respond(404, { error: "Event not found" });
  const event = reEventObj(ev);
  const players = pRows.filter((r) => r[0] === eventId).map(rePlayerObj);
  const nameById = {}; players.forEach((p) => (nameById[p.id] = p.name));
  const waves = wRows.filter((r) => r[0] === eventId).map(reWaveObj).sort((a, b) => a.wave - b.wave);
  const matchObjs = mRows.filter((r) => r[0] === eventId).map(reMatchObj);
  const matches = matchObjs.map((m) => reMatchView(m, nameById));
  const eloState = reEloStateFromRows(eloRows);
  const eloById = reEloByIdMap(players, eloState);
  const cur = matchObjs.filter((m) => m.wave === event.currentWave);
  const doneCur = cur.filter((m) => m.status === "done").length;
  const half = Math.floor(event.courts / 2);
  return respond(200, {
    event, players: players.map((p) => ({ id: p.id, name: p.name, tier: p.tier, elo: eloById[p.id], claimed: !!p.claimedAt, status: p.status, level: p.level, gender: p.gender, levelLabel: getTierName(eloById[p.id]) })),
    activeCount: players.filter((p) => p.status !== "withdrawn").length,
    waves, matches,
    scorers: { A: `court 1-${half}`, B: `court ${half + 1}-${event.courts}` },
    currentWave: { wave: event.currentWave, done: doneCur, total: cur.length, canGenerateNext: event.currentWave === 0 || (cur.length > 0 && doneCur === cur.length && event.currentWave < event.p1Waves + event.p2Waves) },
  }, { "Cache-Control": "no-store" });
}
