// server.js
// Minimal WhatsApp bot MVP: Twilio webhook -> conversational flow -> Google Sheets append
import express from "express";
import bodyParser from "body-parser";
import { google } from "googleapis";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import validateEmail from "validator/lib/isEmail.js";
import isURL from "validator/lib/isURL.js";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(bodyParser.urlencoded({ extended: true }));
app.use(bodyParser.json());

// ---------- CONFIG: replace via env or hardcode for quick demo ----------
const PORT = process.env.PORT || 3000;
const GOOGLE_SERVICE_ACCOUNT_KEY = process.env.GOOGLE_SERVICE_ACCOUNT_KEY || "./service-account.json"; // path to download
const SPREADSHEET_ID = process.env.SPREADSHEET_ID || "<YOUR_SHEET_ID>";
// ---------------------------------------------------------------------

// Load service account JSON
const keyFilePath = path.resolve(GOOGLE_SERVICE_ACCOUNT_KEY);
if (!fs.existsSync(keyFilePath)) {
  console.warn("Google service account file not found at", keyFilePath);
}

// Prepare Google sheets auth
const auth = new google.auth.GoogleAuth({
  keyFile: keyFilePath,
  scopes: ["https://www.googleapis.com/auth/spreadsheets"],
});
const sheets = google.sheets({ version: "v4", auth });

// --- Questions ordered list ---
const QUESTIONS = [
  { id: "company", text: "1) Company name and website (website optional). Example: ACME Ltd, https://acme.com", required: true, validate: (v)=> v.length>1 },
  { id: "base", text: "2) Where is your company currently based or operating? (city, country)", required: false },
  { id: "activity", text: "3) What is your current business activity or main product/service?", required: false },
  { id: "services", text:
    "4) What services are you looking for in MENA/GCC? Reply with numbers separated by commas:\n1) Market Opportunity Analysis\n2) Competitor Benchmarking\n3) Go-to-Market Strategy\n4) Customer Segmentation\n5) Feasibility Study\n6) Business Model Adaptation\n7) Business Plan\n8) Search for Partners/Distributors\n9) Other (reply text)",
    required: false,
    parse: (v) => {
      const map = {1:"Market Opportunity",2:"Competitor Benchmarking",3:"Go-to-Market",4:"Customer Segmentation",5:"Feasibility Study",6:"Business Model Adaptation",7:"Business Plan",8:"Search for Partners",9:"Other"};
      const nums = v.match(/\d+/g);
      if (nums) return nums.map(n=>map[n]||n).join("; ");
      return v;
    }
  },
  { id: "priority_markets", text: "5) Which market(s) are your priority? Reply comma separated:\nUAE, Saudi, Other GCC, Wider MENA, Other", required: false },
  { id: "product_desc", text: "6) What product or service are you planning to offer in this market? (short description)", required: true, validate: (v)=> v.length>5 },
  { id: "target_customer", text: "7) Who is your target customer? Reply with one: B2C / B2B / B2G / Distributors / Other", required: false },
  { id: "stage", text: "8) Current stage in GCC/MENA? Reply: Exploring / ReadyNotLaunched / LaunchedNeedTraction / OperatingLookingToGrow / Other", required: false },
  { id: "goals", text: "9) What are your goals for next 6–12 months? (pick or write): Enter market / Validate demand / Increase sales / Find partners / Raise funding / Other", required: false },
  { id: "timeline", text: "10) Expected timeline? Urgent(1-2 weeks) / Soon(1 month) / Medium(2-3 months) / Long-term", required: false },
  { id: "full_name", text: "Your full name & role (required)", required: true, validate: v=> v.split(" ").length>=1 },
  { id: "email", text: "Your email (required)", required: true, validate: v=> validateEmail(v) },
  { id: "phone", text: "Your phone number / WhatsApp (required)", required: true, validate: v=> v.replace(/\D/g,"").length>=7 },
  { id: "anything_else", text: "Anything else you'd like us to know? (deadlines, constraints)", required: false },
  { id: "consent", text: "Do you consent to us using your data to follow up? Reply YES or NO", required: true, validate: v=> /yes|y|no|n/i.test(v) },
];

// In-memory state store: { phoneNumber: { index: int, answers: {} } }
// For MVP it's fine. For production, use Redis or DB.
const sessions = new Map();

// Helper: send Twilio-style reply (Twilio expects TwiML or plain text; returning plain text works)
function twilioReplyText(res, text) {
  // simple reply as text/plain
  res.set("Content-Type", "text/plain");
  return res.send(text);
}

// Validate and parse answer according to question definition
function handleAnswer(q, raw) {
  const v = (raw||"").trim();
  if (q.validate && !q.validate(v)) return { ok:false, reason: "invalid" };
  const value = q.parse ? q.parse(v) : v;
  return { ok:true, value };
}

// Build row matching sheet columns
function buildRow(phone, session) {
  const a = session.answers;
  const row = [
    new Date().toISOString(),
    phone,
    a.company || "",
    a.base || "",
    a.activity || "",
    a.services || "",
    a.priority_markets || "",
    a.product_desc || "",
    a.target_customer || "",
    a.stage || "",
    a.goals || "",
    a.timeline || "",
    a.full_name || "",
    a.email || "",
    a.phone || "",
    a.anything_else || "",
    (a.consent || "").toString()
  ];
  return row;
}

// Append row to Google Sheet
async function appendToSheet(row) {
  const req = {
    spreadsheetId: SPREADSHEET_ID,
    range: "Sheet1!A1", // adjust sheet name if needed
    valueInputOption: "RAW",
    insertDataOption: "INSERT_ROWS",
    requestBody: {
      values: [row],
    },
    auth: await auth.getClient(),
  };
  return sheets.spreadsheets.values.append(req);
}

// Helper to start the flow (first message)
function startFlow(phone) {
  sessions.set(phone, { index: 0, answers: {} });
  return QUESTIONS[0].text;
}

// main webhook: Twilio will POST form-encoded with fields like From and Body
app.post("/webhook", async (req, res) => {
  try {
    const from = req.body.From || req.body.from || req.body.WaId || "unknown";
    const body = (req.body.Body || req.body.Body || req.body.body || "").trim();
    if (!from) return twilioReplyText(res, "Error: no sender id found.");

    let session = sessions.get(from);
    // If user types 'start' or 'restart'
    if (!session || /^(hi|hello|start|restart)$/i.test(body)) {
      const startText = startFlow(from);
      return twilioReplyText(res, startText);
    }

    // support 'back' command to go to previous question
    if (/^back$/i.test(body)) {
      session.index = Math.max(0, session.index - 1);
      const q = QUESTIONS[session.index];
      sessions.set(from, session);
      return twilioReplyText(res, `Going back. ${q.text}`);
    }

    // support 'change n' to jump to question n
    const changeMatch = body.match(/^change\s+(\d+)/i);
    if (changeMatch) {
      const n = parseInt(changeMatch[1],10)-1;
      if (n>=0 && n<QUESTIONS.length) {
        session.index = n;
        sessions.set(from, session);
        return twilioReplyText(res, `Okay, editing Q${n+1}: ${QUESTIONS[n].text}`);
      } else {
        return twilioReplyText(res, `Invalid question number. Must be 1-${QUESTIONS.length}`);
      }
    }

    // otherwise treat body as answer to current question
    const q = QUESTIONS[session.index];
    const result = handleAnswer(q, body);
    if (!result.ok) {
      // reprompt with hint
      return twilioReplyText(res, `I couldn't understand that. ${q.text}`);
    }
    // save answer
    session.answers[q.id] = result.value;
    session.index += 1;

    // If finished
    if (session.index >= QUESTIONS.length) {
      // append to sheet
      try {
        const row = buildRow(from, session);
        await appendToSheet(row);
      } catch (err) {
        console.error("Failed to append sheet:", err);
        // still respond gracefully
        sessions.delete(from);
        return twilioReplyText(res, "Thanks — we received your answers but failed to save to Google Sheets (demo). Check server logs.");
      }
      sessions.delete(from);
      return twilioReplyText(res, "Thanks — we have received your answers. We'll follow up to your email or WhatsApp soon. If you'd like to start again, reply 'start'.");
    }

    // ask next question
    sessions.set(from, session);
    const nextQ = QUESTIONS[session.index];
    return twilioReplyText(res, nextQ.text);

  } catch (err) {
    console.error("webhook error", err);
    return twilioReplyText(res, "Server error. Try again later.");
  }
});

// Simple health
app.get("/", (req,res)=> res.send("WhatsApp bot running. POST /webhook"));

app.listen(PORT, ()=> console.log("Server listening on", PORT));
