import { useState, useRef, useEffect } from "react";

const GEMINI_MODEL = "gemini-2.0-flash-lite";
const LS_KEY = "fl_gemini_key";
const LS_SCRIPT = "fl_script_url";
const LS_TXN = "fl_transactions";

const CHAT_SYS = `You are a personal finance assistant with FULL MEMORY of all transactions.
Respond ONLY with valid JSON, no markdown, no extra text.

FOR ADDING a transaction:
{"reply":"friendly message","action":"add","transaction":{"type":"income","amount":50000,"category":"Salary","description":"monthly salary","emoji":"💼","date":null},"deleteId":null}

FOR DELETING a transaction (user says delete/remove/undo/cancel a transaction):
{"reply":"friendly message describing what you deleted","action":"delete","transaction":null,"deleteId":"EXACT_ID_FROM_LIST"}
Search the FULL TRANSACTION LIST below for matching description, amount, date, category.
If multiple matches exist, list them and ask user to clarify.
If no match found, say so clearly.

FOR SUMMARY or questions:
{"reply":"answer","action":"none","transaction":null,"deleteId":null}

Rules:
- type must be: income or expense
- date: YYYY-MM-DD or null for today
- deleteId must be the exact numeric id string from the transaction list, or null
Income categories: Salary 💼, Freelance 💻, Business 🏢, Investment 📈, Gift 🎁, Refund 🔄, Other Income 💰
Expense categories: Food 🍱, Transport 🚗, Shopping 🛍️, Entertainment 🎬, Health 💊, Bills 💡, Groceries 🛒, Rent 🏠, Education 📚, Other 📦`;

const SCAN_SYS = `You are an expert at reading payment screenshots, UPI receipts, and bank statements. Extract ALL transactions.
Respond ONLY with valid JSON, no markdown:
{"summary":"what you found","transactions":[{"type":"income","amount":50000,"category":"Salary","description":"salary credit","emoji":"💼","date":"2024-01-15"}]}
type: income or expense. date: YYYY-MM-DD or null.
Income categories: Salary 💼, Freelance 💻, Business 🏢, Investment 📈, Gift 🎁, Refund 🔄, Other Income 💰
Expense categories: Food 🍱, Transport 🚗, Shopping 🛍️, Entertainment 🎬, Health 💊, Bills 💡, Groceries 🛒, Rent 🏠, Education 📚, Other 📦`;

const SCRIPT_CODE = `function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    if (data.action === "delete" && data.transactionId) {
      var lastRow = sheet.getLastRow();
      for (var i = 2; i <= lastRow; i++) {
        var cellVal = sheet.getRange(i, 9).getValue();
        if (String(cellVal) === String(data.transactionId)) {
          sheet.deleteRow(i);
          return ContentService.createTextOutput(JSON.stringify({status:"deleted"})).setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService.createTextOutput(JSON.stringify({status:"not_found"})).setMimeType(ContentService.MimeType.JSON);
    }

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Date","Time","Type","Category","Description","Amount","Emoji","Balance","ID"]);
      sheet.getRange(1,1,1,9).setBackground("#3d3d66").setFontColor("#ffffff").setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
    sheet.appendRow([data.date,data.time,data.type,data.category,data.description,data.amount,data.emoji,data.balance,data.transactionId]);
    var lr = sheet.getLastRow();
    sheet.getRange(lr,1,1,9).setBackground(data.type==="INCOME" ? "#e8f5e9" : "#ffebee");
    return ContentService.createTextOutput(JSON.stringify({status:"ok"})).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({status:"error",message:err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}`;

const EXP_C = { Food: "#f97316", Transport: "#3b82f6", Shopping: "#a855f7", Entertainment: "#ec4899", Health: "#22c55e", Bills: "#eab308", Groceries: "#14b8a6", Rent: "#f43f5e", Education: "#06b6d4", Other: "#94a3b8" };
const INC_C = { Salary: "#10b981", Freelance: "#6366f1", Business: "#f59e0b", Investment: "#3b82f6", Gift: "#ec4899", Refund: "#14b8a6", "Other Income": "#94a3b8" };
const ALL_C = Object.assign({}, EXP_C, INC_C);
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const FMONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["S", "M", "T", "W", "T", "F", "S"];

const fmt = (n) => "₹" + Math.abs(Number(n) || 0).toLocaleString("en-IN");
const fmtT = (d) => d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
const fmtD = (d) => d.toLocaleDateString("en-IN", { day: "numeric", month: "short", year: "numeric" });
const dKey = (y, m, d) => y + "-" + String(m + 1).padStart(2, "0") + "-" + String(d).padStart(2, "0");
const getDIM = (y, m) => new Date(y, m + 1, 0).getDate();
const getFD = (y, m) => new Date(y, m, 1).getDay();

function fileToBase64(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result.split(",")[1]);
    r.onerror = rej;
    r.readAsDataURL(file);
  });
}

function parseJSON(raw) {
  try {
    return JSON.parse(raw.replace(/```json/g, "").replace(/```/g, "").trim());
  } catch {
    return null;
  }
}

function lsGet(key) { try { return localStorage.getItem(key) || ""; } catch { return ""; } }
function lsSet(key, val) { try { localStorage.setItem(key, val); } catch {} }

function loadTxns() {
  try {
    const r = localStorage.getItem(LS_TXN);
    if (!r) return [];
    return JSON.parse(r).map((t) => ({ ...t, date: new Date(t.date) }));
  } catch { return []; }
}

function saveTxns(txns) {
  try {
    localStorage.setItem(LS_TXN, JSON.stringify(txns.map((t) => ({ ...t, date: t.date.toISOString() }))));
  } catch {}
}

async function sendToSheet(url, txn, balance) {
  const payload = {
    action: "add",
    date: txn.date.toLocaleDateString("en-IN", { day: "2-digit", month: "2-digit", year: "numeric" }),
    time: fmtT(txn.date),
    type: txn.type.toUpperCase(),
    category: txn.category,
    description: txn.description,
    amount: txn.type === "income" ? txn.amount : -txn.amount,
    emoji: txn.emoji,
    balance,
    transactionId: String(txn.id),
  };
  await fetch(url, { method: "POST", mode: "no-cors", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) });
}

async function deleteFromSheet(url, transactionId) {
  const payload = { action: "delete", transactionId: String(transactionId) };
  await fetch(url, { method: "POST", mode: "no-cors", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) });
}
let _workingModel = null;

async function callGemini(apiKey, parts) {
  if (_workingModel) {
    try {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${_workingModel}:generateContent?key=${apiKey}`;
      const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ contents: [{ parts }] }) });
      const data = await res.json();
      if (!data.error) return data.candidates?.[0]?.content?.parts?.[0]?.text || "{}";
      _workingModel = null;
    } catch (_) { _workingModel = null; }
  }
  let preferredModels = ["gemini-2.5-flash-preview-05-20", "gemini-2.5-flash", "gemini-2.0-flash", "gemini-2.0-flash-exp"];
  try {
    const listRes = await fetch(`https://generativelanguage.googleapis.com/v1beta/models?key=${apiKey}`);
    const listData = await listRes.json();
    if (listData.models) {
      const available = listData.models
        .filter(m => m.supportedGenerationMethods?.includes("generateContent"))
        .map(m => m.name.replace("models/", ""))
        .filter(m => m.includes("2.5") || m.includes("2.0"));
      available.sort((a, b) => (a.includes("2.5") ? -1 : b.includes("2.5") ? 1 : 0));
      preferredModels = [...new Set([...available, ...preferredModels])];
    }
  } catch (_) {}
  let lastErr = "No working model found. Please check your API key at aistudio.google.com";
  for (const model of preferredModels) {
    try {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;
      const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ contents: [{ parts }] }) });
      const data = await res.json();
      if (data.error) { lastErr = data.error.message; continue; }
      _workingModel = model;
      return data.candidates?.[0]?.content?.parts?.[0]?.text || "{}";
    } catch (e) { lastErr = e.message; }
  }
  throw new Error(lastErr);
}

function BoldText({ text }) {
  const parts = (text || "").split(/(\*[^*]+\*)/g);
  return parts.map((s, i) =>
    s.startsWith("*") && s.endsWith("*")
      ? <strong key={i} style={{ color: "#86efac" }}>{s.slice(1, -1)}</strong>
      : s
  );
}

export default function App() {
  const now = new Date();
  const [step, setStep] = useState(() => lsGet(LS_KEY) ? "done" : "gemini");
  const [keyDraft, setKeyDraft] = useState("");
  const [keyError, setKeyError] = useState("");
  const [urlDraft, setUrlDraft] = useState("");
  const [geminiKey, setGeminiKey] = useState(() => lsGet(LS_KEY));
  const [scriptUrl, setScriptUrl] = useState(() => lsGet(LS_SCRIPT));
  const [transactions, setTransactions] = useState(loadTxns);
  const [sheetMsg, setSheetMsg] = useState("");
  const [copied, setCopied] = useState(false);
  const [messages, setMessages] = useState([{
    id: 1, from: "bot", time: new Date(),
    text: "👋 Welcome to *Finance Ledger*!\n\n💬 Type to log income or expenses\n🗑️ Say *delete coffee 200 on 6 March* to remove any entry\n📷 Upload screenshots or bank PDFs"
  }]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [tab, setTab] = useState("chat");
  const [scanResult, setScanResult] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const [calMonth, setCalMonth] = useState({ y: now.getFullYear(), m: now.getMonth() });
  const [calSel, setCalSel] = useState(null);
  const [lFilter, setLFilter] = useState("all");
  const [lMonth, setLMonth] = useState("all");
  const bottomRef = useRef(null);
  const fileRef = useRef(null);
  const pdfRef = useRef(null);

  useEffect(() => { saveTxns(transactions); }, [transactions]);
  useEffect(() => { bottomRef.current?.scrollIntoView({ behavior: "smooth" }); }, [messages, loading]);

  const totalIncome = transactions.filter((t) => t.type === "income").reduce((a, t) => a + t.amount, 0);
  const totalExpense = transactions.filter((t) => t.type === "expense").reduce((a, t) => a + t.amount, 0);
  const balance = totalIncome - totalExpense;

  function saveKey() {
    const k = keyDraft.trim();
    if (!k) { setKeyError("Please enter your API key."); return; }
    if (!k.startsWith("AIza") || k.length < 30) { setKeyError("Key should start with AIza. Re-copy from AI Studio."); return; }
    lsSet(LS_KEY, k); setGeminiKey(k); setStep("sheets");
  }

  function saveUrl() {
    const u = urlDraft.trim();
    if (u && !u.startsWith("https://script.google.com")) { alert("URL should start with https://script.google.com"); return; }
    lsSet(LS_SCRIPT, u || "skip"); setScriptUrl(u || "skip"); setStep("done");
  }

  function addTxns(list) {
    const mapped = list.map((t, i) => ({
      id: Date.now() + i,
      type: t.type === "income" ? "income" : "expense",
      amount: Number(t.amount) || 0,
      category: t.category || "Other",
      description: t.description || "",
      emoji: t.emoji || "📦",
      date: t.date ? new Date(t.date + "T00:00:00") : new Date(),
    }));
    setTransactions((prev) => {
      const updated = [...prev, ...mapped];
      if (scriptUrl && scriptUrl !== "skip") {
        const bal = updated.filter((t) => t.type === "income").reduce((a, t) => a + t.amount, 0)
          - updated.filter((t) => t.type === "expense").reduce((a, t) => a + t.amount, 0);
        mapped.forEach((t) => {
          setSheetMsg("📤 Saving to Sheets...");
          sendToSheet(scriptUrl, t, bal)
            .then(() => setSheetMsg("✅ Saved to Sheets!"))
            .catch(() => setSheetMsg("⚠️ Sheet sync failed"))
            .finally(() => setTimeout(() => setSheetMsg(""), 3000));
        });
      }
      return updated;
    });
    return mapped;
  }

  function deleteTxnById(id) {
    setTransactions((prev) => prev.filter((t) => String(t.id) !== String(id)));
    if (scriptUrl && scriptUrl !== "skip") {
      setSheetMsg("🗑️ Deleting from Sheets...");
      deleteFromSheet(scriptUrl, id)
        .then(() => setSheetMsg("✅ Deleted from Sheets!"))
        .catch(() => setSheetMsg("⚠️ Sheet delete failed"))
        .finally(() => setTimeout(() => setSheetMsg(""), 3000));
    }
  }

  async function sendChat() {
    const text = input.trim();
    if (!text || loading) return;
    setInput("");
    setMessages((p) => [...p, { id: Date.now(), from: "user", time: new Date(), text }]);
    setLoading(true);

    // Full memory — send ALL transactions to Gemini
    const txnMemory = transactions.map((t) => ({
      id: String(t.id),
      type: t.type,
      amount: t.amount,
      category: t.category,
      description: t.description,
      date: t.date.toISOString().split("T")[0],
    }));

    const ctx = transactions.length
      ? `\n\nCURRENT LEDGER — ${transactions.length} transactions | Income: ${fmt(totalIncome)} | Expenses: ${fmt(totalExpense)} | Balance: ${fmt(balance)}\n\nFULL TRANSACTION LIST (use exact "id" value for deleteId):\n${JSON.stringify(txnMemory)}`
      : "\n\nLedger is currently empty.";

    try {
      const raw = await callGemini(geminiKey, [{ text: CHAT_SYS + ctx + "\n\nUser message: " + text }]);
      const parsed = parseJSON(raw) || { reply: raw, action: "none", transaction: null, deleteId: null };

      let deletedTxn = null;

      if (parsed.action === "add" && parsed.transaction) {
        addTxns([parsed.transaction]);
      }

      if (parsed.action === "delete" && parsed.deleteId) {
        deletedTxn = transactions.find((t) => String(t.id) === String(parsed.deleteId));
        if (deletedTxn) {
          deleteTxnById(parsed.deleteId);
        }
      }

      setMessages((p) => [...p, {
        id: Date.now() + 1,
        from: "bot",
        time: new Date(),
        text: parsed.reply || "Got it!",
        transaction: parsed.action === "add" ? parsed.transaction : null,
        deletedTxn,
      }]);
    } catch (e) {
      setMessages((p) => [...p, { id: Date.now() + 1, from: "bot", time: new Date(), text: "⚠️ " + e.message }]);
    }
    setLoading(false);
  }

  async function scanFile(file) {
    const isImg = file.type.startsWith("image/");
    const isPDF = file.type === "application/pdf";
    if (!isImg && !isPDF) {
      setMessages((p) => [...p, { id: Date.now(), from: "bot", time: new Date(), text: "⚠️ Please upload an image or PDF." }]);
      return;
    }
    setLoading(true);
    const b64 = await fileToBase64(file);
    setMessages((p) => [...p,
      { id: Date.now(), from: "user", time: new Date(), text: "📎 " + file.name, isFile: true, fileName: file.name, fileType: isPDF ? "pdf" : "image" },
      { id: Date.now() + 1, from: "bot", time: new Date(), text: "🔍 Scanning your file..." },
    ]);
    try {
      const parts = [
        { text: SCAN_SYS + "\n\nExtract all transactions from this file:" },
        { inline_data: { mime_type: isImg ? file.type : "application/pdf", data: b64 } },
      ];
      const raw = await callGemini(geminiKey, parts);
      const parsed = parseJSON(raw);
      if (!parsed?.transactions?.length) {
        setMessages((p) => [...p, { id: Date.now(), from: "bot", time: new Date(), text: "😕 No transactions found. Try a clearer image." }]);
        setLoading(false);
        return;
      }
      setScanResult({ transactions: parsed.transactions, summary: parsed.summary || "", fileName: file.name });
      setMessages((p) => [...p, {
        id: Date.now(), from: "bot", time: new Date(),
        text: `✅ Found *${parsed.transactions.length} transaction${parsed.transactions.length > 1 ? "s" : ""}*!\n\n${parsed.summary || ""}\n\nReview and confirm below.`,
        hasScanAction: true,
      }]);
      setTab("review");
    } catch (e) {
      setMessages((p) => [...p, { id: Date.now(), from: "bot", time: new Date(), text: "⚠️ Scan error: " + e.message }]);
    }
    setLoading(false);
  }

  function handleFile(e) { const f = e.target.files?.[0]; if (f) scanFile(f); e.target.value = ""; }
  function handleDrop(e) { e.preventDefault(); setDragOver(false); const f = e.dataTransfer.files?.[0]; if (f) scanFile(f); }

  function confirmScan() {
    if (!scanResult) return;
    const added = addTxns(scanResult.transactions);
    const inc = added.filter((t) => t.type === "income").reduce((a, t) => a + t.amount, 0);
    const exp = added.filter((t) => t.type === "expense").reduce((a, t) => a + t.amount, 0);
    setMessages((p) => [...p, { id: Date.now(), from: "bot", time: new Date(), text: `🎉 Recorded *${added.length} transactions*!\n📈 Income: ${fmt(inc)}\n📉 Expenses: ${fmt(exp)}` }]);
    setScanResult(null); setTab("chat");
  }

  function rejectScan() {
    setScanResult(null);
    setMessages((p) => [...p, { id: Date.now(), from: "bot", time: new Date(), text: "↩️ Discarded." }]);
    setTab("chat");
  }

  function removeItem(i) {
    setScanResult((p) => {
      if (!p) return p;
      const t = p.transactions.filter((_, j) => j !== i);
      if (!t.length) { setTimeout(rejectScan, 0); return null; }
      return { ...p, transactions: t };
    });
  }

  const txnsOnDay = (y, m, d) => transactions.filter((t) => t.date.getFullYear() === y && t.date.getMonth() === m && t.date.getDate() === d);
  const selDayTxns = calSel ? transactions.filter((t) => dKey(t.date.getFullYear(), t.date.getMonth(), t.date.getDate()) === calSel) : [];
  const mKeys = [...new Set(transactions.map((t) => t.date.getFullYear() + "-" + String(t.date.getMonth() + 1).padStart(2, "0")))].sort().reverse();
  const filtered = transactions.filter((t) => {
    const mk = t.date.getFullYear() + "-" + String(t.date.getMonth() + 1).padStart(2, "0");
    return (lMonth === "all" || mk === lMonth) && (lFilter === "all" || t.type === lFilter);
  }).sort((a, b) => b.date - a.date);
  const grouped = filtered.reduce((acc, t) => { const k = fmtD(t.date); if (!acc[k]) acc[k] = []; acc[k].push(t); return acc; }, {});
  const monthly = (() => {
    const m = {};
    transactions.forEach((t) => {
      const k = t.date.getFullYear() + "-" + String(t.date.getMonth() + 1).padStart(2, "0");
      if (!m[k]) m[k] = { inc: 0, exp: 0, label: MONTHS[t.date.getMonth()] + "'" + String(t.date.getFullYear()).slice(2) };
      if (t.type === "income") m[k].inc += t.amount; else m[k].exp += t.amount;
    });
    return Object.values(m).slice(-6);
  })();
  const expCats = (() => { const c = {}; transactions.filter((t) => t.type === "expense").forEach((t) => { c[t.category] = (c[t.category] || 0) + t.amount; }); return Object.entries(c).sort((a, b) => b[1] - a[1]).slice(0, 6); })();
  const incCats = (() => { const c = {}; transactions.filter((t) => t.type === "income").forEach((t) => { c[t.category] = (c[t.category] || 0) + t.amount; }); return Object.entries(c).sort((a, b) => b[1] - a[1]).slice(0, 4); })();
  const maxBar = monthly.length ? Math.max(...monthly.flatMap((m) => [m.inc, m.exp]), 1) : 1;
  const tabs = [
    { id: "chat", icon: "💬" }, { id: "ledger", icon: "📒" },
    { id: "calendar", icon: "📅" }, { id: "stats", icon: "📊" },
    ...(scanResult ? [{ id: "review", icon: "🔍", badge: scanResult.transactions.length }] : []),
  ];

  const S = {
    card: { background: "#13131a", border: "1px solid rgba(255,255,255,0.05)", borderRadius: 14, padding: "12px 14px", marginBottom: 12 },
    inp: { width: "100%", background: "#161620", border: "1px solid rgba(255,255,255,0.1)", borderRadius: 12, padding: "11px 14px", color: "#e2e8f0", fontSize: 13, fontFamily: "inherit", boxSizing: "border-box", outline: "none" },
  };

  // ── SETUP STEP 1 ──────────────────────────────────────
  if (step === "gemini") return (
    <div style={{ fontFamily: "'Segoe UI',sans-serif", background: "#030305", minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ width: "100%", maxWidth: 400, background: "#0e0e14", borderRadius: 24, border: "1px solid rgba(255,255,255,0.08)", padding: 28 }}>
        <div style={{ textAlign: "center", marginBottom: 22 }}>
          <div style={{ fontSize: 50, marginBottom: 10 }}>⚖️</div>
          <div style={{ color: "#fff", fontWeight: 800, fontSize: 22 }}>Finance Ledger</div>
          <div style={{ color: "#444", fontSize: 13, marginTop: 4 }}>Step 1 of 2 — AI Setup</div>
        </div>
        <div style={{ background: "rgba(16,185,129,0.08)", border: "1px solid rgba(16,185,129,0.2)", borderRadius: 14, padding: 14, marginBottom: 18 }}>
          <div style={{ color: "#34d399", fontWeight: 700, fontSize: 13, marginBottom: 8 }}>✅ 100% Free — No Credit Card</div>
          <div style={{ color: "#666", fontSize: 12, lineHeight: 1.85 }}>
            1. Go to <span style={{ color: "#60a5fa" }}>aistudio.google.com</span><br />
            2. Sign in with Google<br />
            3. Click "Get API Key"<br />
            4. Create API Key in new project<br />
            5. Copy and paste below
          </div>
        </div>
        <div style={{ color: "#555", fontSize: 11, marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.8 }}>Gemini API Key</div>
        <input
          type="password" value={keyDraft}
          onChange={(e) => { setKeyDraft(e.target.value); setKeyError(""); }}
          onKeyDown={(e) => { if (e.key === "Enter") saveKey(); }}
          placeholder="AIzaSy..."
          style={{ ...S.inp, border: "1px solid " + (keyError ? "rgba(239,68,68,0.5)" : "rgba(255,255,255,0.1)"), marginBottom: keyError ? 6 : 14 }}
        />
        {keyError && <div style={{ color: "#f87171", fontSize: 12, marginBottom: 10 }}>{keyError}</div>}
        <button onClick={saveKey} disabled={!keyDraft.trim()} style={{ width: "100%", padding: "13px 0", borderRadius: 14, background: keyDraft.trim() ? "linear-gradient(135deg,#4338ca,#6366f1)" : "#1e1e28", border: "none", color: "#fff", fontWeight: 700, fontSize: 15, cursor: keyDraft.trim() ? "pointer" : "default", marginBottom: 10 }}>
          Save &amp; Continue →
        </button>
        <div style={{ textAlign: "center", color: "#2a2a2a", fontSize: 11 }}>🔒 Saved in your browser only</div>
      </div>
    </div>
  );

  // ── SETUP STEP 2 ──────────────────────────────────────
  if (step === "sheets") return (
    <div style={{ fontFamily: "'Segoe UI',sans-serif", background: "#030305", minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 16, overflowY: "auto" }}>
      <div style={{ width: "100%", maxWidth: 460, background: "#0e0e14", borderRadius: 24, border: "1px solid rgba(255,255,255,0.08)", padding: 28, margin: "20px auto" }}>
        <div style={{ textAlign: "center", marginBottom: 20 }}>
          <div style={{ fontSize: 44, marginBottom: 8 }}>📊</div>
          <div style={{ color: "#fff", fontWeight: 800, fontSize: 20 }}>Connect Google Sheets</div>
          <div style={{ color: "#444", fontSize: 13, marginTop: 4 }}>Step 2 of 2 — Optional</div>
        </div>
        <div style={{ background: "#13131a", border: "1px solid rgba(255,255,255,0.06)", borderRadius: 14, padding: 16, marginBottom: 16 }}>
          <div style={{ color: "#a5b4fc", fontWeight: 700, fontSize: 13, marginBottom: 12 }}>How to connect:</div>
          {[
            ["1", "Create a Google Sheet", "sheets.google.com → click +"],
            ["2", "Open Apps Script", "Extensions → Apps Script"],
            ["3", "Paste the code below", "Delete existing code → paste → Save (Ctrl+S)"],
            ["4", "Deploy as Web App", "Deploy → New deployment → Web App → Anyone → Deploy"],
            ["5", "Paste the URL below", "Copy the Web App URL and paste it here"],
          ].map(([n, t, d]) => (
            <div key={n} style={{ display: "flex", gap: 10, marginBottom: 10 }}>
              <div style={{ width: 22, height: 22, borderRadius: "50%", background: "rgba(99,102,241,0.3)", color: "#a5b4fc", fontSize: 11, fontWeight: 700, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>{n}</div>
              <div>
                <div style={{ color: "#e2e8f0", fontSize: 12, fontWeight: 600, marginBottom: 2 }}>{t}</div>
                <div style={{ color: "#555", fontSize: 11 }}>{d}</div>
              </div>
            </div>
          ))}
        </div>
        <div style={{ marginBottom: 16 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
            <div style={{ color: "#555", fontSize: 11, textTransform: "uppercase", letterSpacing: 0.8 }}>Apps Script Code</div>
            <button onClick={() => { navigator.clipboard.writeText(SCRIPT_CODE); setCopied(true); setTimeout(() => setCopied(false), 2000); }}
              style={{ background: copied ? "rgba(16,185,129,0.2)" : "rgba(99,102,241,0.2)", border: "1px solid " + (copied ? "rgba(16,185,129,0.3)" : "rgba(99,102,241,0.3)"), borderRadius: 8, padding: "3px 10px", color: copied ? "#34d399" : "#a5b4fc", fontSize: 11, fontWeight: 600, cursor: "pointer" }}>
              {copied ? "✅ Copied!" : "📋 Copy Code"}
            </button>
          </div>
          <pre style={{ background: "#0a0a0f", border: "1px solid rgba(255,255,255,0.06)", borderRadius: 10, padding: 10, fontSize: 10, color: "#64748b", overflow: "auto", maxHeight: 110, margin: 0 }}>{SCRIPT_CODE}</pre>
        </div>
        <div style={{ color: "#555", fontSize: 11, marginBottom: 6, textTransform: "uppercase", letterSpacing: 0.8 }}>Web App URL</div>
        <input type="text" value={urlDraft} onChange={(e) => setUrlDraft(e.target.value)}
          placeholder="https://script.google.com/macros/s/.../exec"
          style={{ ...S.inp, marginBottom: 14 }} />
        <button onClick={saveUrl} style={{ width: "100%", padding: "13px 0", borderRadius: 14, background: "linear-gradient(135deg,#166534,#16a34a)", border: "none", color: "#fff", fontWeight: 700, fontSize: 14, cursor: "pointer", marginBottom: 10 }}>
          {urlDraft.trim() ? "✅ Save & Start →" : "⏭ Skip (local only)"}
        </button>
        <div style={{ textAlign: "center", color: "#2a2a2a", fontSize: 11 }}>You can connect Sheets later via ⚙️ Settings</div>
      </div>
    </div>
  );

  // ── MAIN APP ──────────────────────────────────────────
  return (
    <div style={{ fontFamily: "'Segoe UI',sans-serif", background: "#030305", minHeight: "100vh", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: 12 }}>
      <div
        onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
        onDragLeave={() => setDragOver(false)}
        onDrop={handleDrop}
        style={{ width: "100%", maxWidth: 440, background: "#0c0c10", borderRadius: 28, border: dragOver ? "2px dashed #6366f1" : "1px solid rgba(255,255,255,0.07)", overflow: "hidden", boxShadow: "0 50px 120px rgba(0,0,0,0.95)", display: "flex", flexDirection: "column", height: "min(860px,97vh)", position: "relative" }}
      >
        {/* Header */}
        <div style={{ background: "linear-gradient(135deg,#0a0a14,#111128)", padding: "14px 16px 10px", borderBottom: "1px solid rgba(255,255,255,0.06)" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
            <div style={{ width: 42, height: 42, borderRadius: 14, background: "linear-gradient(135deg,#6366f1,#8b5cf6)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>⚖️</div>
            <div style={{ flex: 1 }}>
              <div style={{ color: "#fff", fontWeight: 800, fontSize: 17 }}>Finance Ledger</div>
              <div style={{ color: "#444", fontSize: 11 }}>{sheetMsg || (loading ? "⏳ thinking..." : (scriptUrl && scriptUrl !== "skip" ? "● Gemini + Sheets" : "● Gemini AI"))}</div>
            </div>
            <button onClick={() => { setStep("gemini"); setKeyDraft(""); setKeyError(""); }}
              style={{ background: "rgba(99,102,241,0.12)", border: "1px solid rgba(99,102,241,0.2)", borderRadius: 10, padding: "5px 10px", color: "#6366f1", fontSize: 12, cursor: "pointer" }}>⚙️</button>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            {[
              ["Income", totalIncome, "rgba(16,185,129,0.1)", "rgba(16,185,129,0.2)", "#6ee7b7", "#34d399"],
              ["Expenses", totalExpense, "rgba(239,68,68,0.08)", "rgba(239,68,68,0.18)", "#fca5a5", "#f87171"],
              ["Balance", balance, balance >= 0 ? "rgba(99,102,241,0.1)" : "rgba(239,68,68,0.08)", balance >= 0 ? "rgba(99,102,241,0.25)" : "rgba(239,68,68,0.2)", "#a5b4fc", balance >= 0 ? "#818cf8" : "#f87171"],
            ].map(([label, val, bg, bdr, lc, vc]) => (
              <div key={label} style={{ flex: 1, background: bg, border: "1px solid " + bdr, borderRadius: 12, padding: "8px 10px", textAlign: "center" }}>
                <div style={{ color: lc, fontSize: 10, fontWeight: 600, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 2 }}>{label}</div>
                <div style={{ color: vc, fontWeight: 800, fontSize: 15 }}>{label === "Balance" && val < 0 ? "-" : ""}{fmt(val)}</div>
              </div>
            ))}
          </div>
        </div>

        {/* Tabs */}
        <div style={{ display: "flex", background: "#09090d", borderBottom: "1px solid rgba(255,255,255,0.05)" }}>
          {tabs.map((t) => (
            <button key={t.id} onClick={() => setTab(t.id)}
              style={{ flex: 1, padding: "10px 4px", background: "none", border: "none", color: tab === t.id ? "#818cf8" : "#333", fontSize: 18, cursor: "pointer", borderBottom: tab === t.id ? "2px solid #6366f1" : "2px solid transparent", position: "relative" }}>
              {t.icon}
              {t.badge && <span style={{ background: "#ef4444", color: "#fff", fontSize: 8, fontWeight: 700, borderRadius: "50%", width: 14, height: 14, display: "inline-flex", alignItems: "center", justifyContent: "center", position: "absolute", top: 6, right: "18%" }}>{t.badge}</span>}
            </button>
          ))}
        </div>

        {/* CHAT TAB */}
        {tab === "chat" && (
          <div style={{ display: "flex", flexDirection: "column", flex: 1, overflow: "hidden" }}>
            <div style={{ flex: 1, overflowY: "auto", padding: "12px 12px 6px", background: "#0b0b0f" }}>
              {messages.map((msg) => (
                <div key={msg.id} style={{ display: "flex", justifyContent: msg.from === "user" ? "flex-end" : "flex-start", marginBottom: 6, alignItems: "flex-end", gap: 6 }}>
                  {msg.from === "bot" && <div style={{ width: 26, height: 26, borderRadius: "50%", background: "rgba(99,102,241,0.2)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, flexShrink: 0 }}>⚖️</div>}
                  <div style={{ maxWidth: "76%", background: msg.from === "user" ? "linear-gradient(135deg,#4338ca,#6366f1)" : "#14141c", borderRadius: msg.from === "user" ? "16px 16px 4px 16px" : "4px 16px 16px 16px", padding: "9px 12px", border: msg.from === "bot" ? "1px solid rgba(255,255,255,0.06)" : "none" }}>
                    {msg.isFile && <div style={{ background: "rgba(255,255,255,0.05)", borderRadius: 8, padding: "5px 8px", marginBottom: 6, display: "flex", alignItems: "center", gap: 6 }}><span>{msg.fileType === "pdf" ? "📄" : "🖼️"}</span><span style={{ color: "#555", fontSize: 11 }}>{msg.fileName}</span></div>}

                    {/* Added transaction card */}
                    {msg.transaction && (
                      <div style={{ background: msg.transaction.type === "income" ? "rgba(16,185,129,0.12)" : "rgba(239,68,68,0.1)", border: "1px solid " + (msg.transaction.type === "income" ? "rgba(16,185,129,0.25)" : "rgba(239,68,68,0.2)"), borderRadius: 10, padding: "7px 10px", marginBottom: 7, display: "flex", alignItems: "center", gap: 10 }}>
                        <span style={{ fontSize: 20 }}>{msg.transaction.emoji}</span>
                        <div>
                          <div style={{ color: msg.transaction.type === "income" ? "#34d399" : "#f87171", fontWeight: 700, fontSize: 15 }}>{msg.transaction.type === "income" ? "+" : "-"}{fmt(msg.transaction.amount)}</div>
                          <div style={{ color: "rgba(255,255,255,0.4)", fontSize: 11 }}>{msg.transaction.category}</div>
                        </div>
                      </div>
                    )}

                    {/* Deleted transaction card */}
                    {msg.deletedTxn && (
                      <div style={{ background: "rgba(239,68,68,0.08)", border: "1px solid rgba(239,68,68,0.2)", borderRadius: 10, padding: "7px 10px", marginBottom: 7, display: "flex", alignItems: "center", gap: 10 }}>
                        <span style={{ fontSize: 18 }}>🗑️</span>
                        <div>
                          <div style={{ color: "#f87171", fontWeight: 700, fontSize: 13, textDecoration: "line-through" }}>{msg.deletedTxn.emoji} {msg.deletedTxn.description} — {fmt(msg.deletedTxn.amount)}</div>
                          <div style={{ color: "rgba(255,255,255,0.3)", fontSize: 11 }}>Deleted · {msg.deletedTxn.category}</div>
                        </div>
                      </div>
                    )}

                    <div style={{ color: msg.from === "user" ? "#c7d2fe" : "#9ca3af", fontSize: 13.5, lineHeight: 1.55, whiteSpace: "pre-wrap" }}><BoldText text={msg.text} /></div>
                    {msg.hasScanAction && <button onClick={() => setTab("review")} style={{ marginTop: 7, background: "rgba(99,102,241,0.15)", border: "1px solid rgba(99,102,241,0.3)", borderRadius: 9, padding: "4px 11px", color: "#a5b4fc", fontSize: 12, fontWeight: 600, cursor: "pointer" }}>→ Review</button>}
                    <div style={{ color: "rgba(255,255,255,0.2)", fontSize: 10, textAlign: "right", marginTop: 3 }}>{fmtT(msg.time)}</div>
                  </div>
                </div>
              ))}
              {loading && (
                <div style={{ display: "flex", justifyContent: "flex-start", marginBottom: 6, alignItems: "flex-end", gap: 6 }}>
                  <div style={{ width: 26, height: 26, borderRadius: "50%", background: "rgba(99,102,241,0.2)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12 }}>⚖️</div>
                  <div style={{ background: "#14141c", border: "1px solid rgba(255,255,255,0.06)", borderRadius: "4px 16px 16px 16px", padding: "11px 14px", display: "flex", gap: 5 }}>
                    {[0, 1, 2].map((i) => <div key={i} style={{ width: 7, height: 7, borderRadius: "50%", background: "#6366f1", animation: "pulse 1.2s infinite", animationDelay: (i * 0.2) + "s" }} />)}
                  </div>
                </div>
              )}
              <div ref={bottomRef} />
            </div>

            <div style={{ background: "#09090d", borderTop: "1px solid rgba(255,255,255,0.04)", padding: "6px 12px", display: "flex", gap: 6, alignItems: "center" }}>
              <input ref={fileRef} type="file" accept="image/*" style={{ display: "none" }} onChange={handleFile} />
              <input ref={pdfRef} type="file" accept=".pdf,application/pdf" style={{ display: "none" }} onChange={handleFile} />
              <button onClick={() => fileRef.current?.click()} style={{ display: "flex", alignItems: "center", gap: 4, background: "rgba(59,130,246,0.1)", border: "1px solid rgba(59,130,246,0.2)", borderRadius: 9, padding: "5px 9px", color: "#60a5fa", fontSize: 11, fontWeight: 600, cursor: "pointer" }}>📷 Screenshot</button>
              <button onClick={() => pdfRef.current?.click()} style={{ display: "flex", alignItems: "center", gap: 4, background: "rgba(168,85,247,0.1)", border: "1px solid rgba(168,85,247,0.2)", borderRadius: 9, padding: "5px 9px", color: "#c084fc", fontSize: 11, fontWeight: 600, cursor: "pointer" }}>📄 Bank PDF</button>
              {scriptUrl && scriptUrl !== "skip" && <span style={{ color: "#22c55e", fontSize: 10, marginLeft: "auto" }}>📊 Sheets on</span>}
            </div>

            <div style={{ padding: "8px 12px 10px", background: "#0c0c10", borderTop: "1px solid rgba(255,255,255,0.05)", display: "flex", gap: 8, alignItems: "flex-end" }}>
              <textarea value={input} onChange={(e) => setInput(e.target.value)}
                onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendChat(); } }}
                placeholder='"salary 50000" · "delete coffee 200 on 6 march"' rows={1}
                style={{ flex: 1, background: "#161620", border: "1px solid rgba(255,255,255,0.07)", borderRadius: 18, padding: "9px 14px", color: "#e2e8f0", fontSize: 13.5, resize: "none", fontFamily: "inherit", lineHeight: 1.4, maxHeight: 70, overflowY: "auto", outline: "none" }} />
              <button onClick={sendChat} disabled={!input.trim() || loading}
                style={{ width: 40, height: 40, borderRadius: "50%", background: input.trim() && !loading ? "linear-gradient(135deg,#4338ca,#6366f1)" : "#161620", border: "none", cursor: input.trim() && !loading ? "pointer" : "default", color: "#fff", fontSize: 17, flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center" }}>➤</button>
            </div>
          </div>
        )}

        {/* LEDGER TAB */}
        {tab === "ledger" && (
          <div style={{ flex: 1, overflowY: "auto", padding: 12, background: "#0b0b0f" }}>
            <div style={{ display: "flex", gap: 6, marginBottom: 10, flexWrap: "wrap" }}>
              {["all", "income", "expense"].map((f) => (
                <button key={f} onClick={() => setLFilter(f)}
                  style={{ padding: "4px 12px", borderRadius: 20, border: "none", cursor: "pointer", fontSize: 12, fontWeight: 600, background: lFilter === f ? (f === "income" ? "rgba(16,185,129,0.2)" : f === "expense" ? "rgba(239,68,68,0.2)" : "rgba(99,102,241,0.2)") : "#161620", color: lFilter === f ? (f === "income" ? "#34d399" : f === "expense" ? "#f87171" : "#a5b4fc") : "#444" }}>
                  {f === "all" ? "All" : f === "income" ? "📈 Income" : "📉 Expenses"}
                </button>
              ))}
              <select value={lMonth} onChange={(e) => setLMonth(e.target.value)}
                style={{ marginLeft: "auto", background: "#161620", border: "1px solid rgba(255,255,255,0.07)", borderRadius: 9, padding: "4px 8px", color: "#888", fontSize: 11, cursor: "pointer", outline: "none" }}>
                <option value="all">All months</option>
                {mKeys.map((mk) => { const p = mk.split("-"); return <option key={mk} value={mk}>{MONTHS[parseInt(p[1]) - 1]} {p[0]}</option>; })}
              </select>
            </div>
            {!filtered.length
              ? <div style={{ textAlign: "center", color: "#2a2a2a", marginTop: 60 }}><div style={{ fontSize: 44, marginBottom: 10 }}>📭</div>No transactions yet.</div>
              : Object.entries(grouped).map(([ds, txns]) => {
                const dI = txns.filter((t) => t.type === "income").reduce((a, t) => a + t.amount, 0);
                const dE = txns.filter((t) => t.type === "expense").reduce((a, t) => a + t.amount, 0);
                return (
                  <div key={ds} style={{ marginBottom: 14 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                      <div style={{ color: "#333", fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8 }}>{ds}</div>
                      <div style={{ flex: 1, height: 1, background: "rgba(255,255,255,0.04)" }} />
                      {dI > 0 && <span style={{ color: "#34d399", fontSize: 11, fontWeight: 700 }}>+{fmt(dI)}</span>}
                      {dE > 0 && <span style={{ color: "#f87171", fontSize: 11, fontWeight: 700 }}>-{fmt(dE)}</span>}
                    </div>
                    {txns.map((t) => (
                      <div key={t.id} style={{ background: "#13131a", border: "1px solid rgba(255,255,255,0.05)", borderRadius: 12, padding: "9px 11px", marginBottom: 6, display: "flex", alignItems: "center", gap: 10 }}>
                        <div style={{ width: 36, height: 36, borderRadius: 10, flexShrink: 0, background: (ALL_C[t.category] || "#666") + "22", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>{t.emoji}</div>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ color: "#dde1e7", fontWeight: 600, fontSize: 13, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{t.description}</div>
                          <div style={{ color: "#3a3a4a", fontSize: 11 }}>{t.category} · {fmtT(t.date)}</div>
                        </div>
                        <div style={{ color: t.type === "income" ? "#34d399" : "#f87171", fontWeight: 700, fontSize: 14, flexShrink: 0 }}>{t.type === "income" ? "+" : "-"}{fmt(t.amount)}</div>
                        {/* Delete button */}
                        <button onClick={() => {
                          if (window.confirm(`Delete "${t.description}" (${fmt(t.amount)})?`)) {
                            deleteTxnById(t.id);
                          }
                        }} style={{ background: "rgba(239,68,68,0.1)", border: "1px solid rgba(239,68,68,0.15)", color: "#f87171", borderRadius: 8, width: 28, height: 28, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>🗑️</button>
                      </div>
                    ))}
                  </div>
                );
              })}
          </div>
        )}

        {/* CALENDAR TAB */}
        {tab === "calendar" && (
          <div style={{ flex: 1, overflowY: "auto", padding: 12, background: "#0b0b0f" }}>
            <div style={{ display: "flex", alignItems: "center", marginBottom: 10 }}>
              <button onClick={() => setCalMonth((p) => { const d = new Date(p.y, p.m - 1, 1); return { y: d.getFullYear(), m: d.getMonth() }; })}
                style={{ background: "#161620", border: "1px solid rgba(255,255,255,0.07)", borderRadius: 9, width: 32, height: 32, color: "#666", cursor: "pointer", fontSize: 18, display: "flex", alignItems: "center", justifyContent: "center" }}>‹</button>
              <div style={{ flex: 1, textAlign: "center", color: "#c7d2fe", fontWeight: 700, fontSize: 15 }}>{FMONTHS[calMonth.m]} {calMonth.y}</div>
              <button onClick={() => setCalMonth((p) => { const d = new Date(p.y, p.m + 1, 1); return { y: d.getFullYear(), m: d.getMonth() }; })}
                style={{ background: "#161620", border: "1px solid rgba(255,255,255,0.07)", borderRadius: 9, width: 32, height: 32, color: "#666", cursor: "pointer", fontSize: 18, display: "flex", alignItems: "center", justifyContent: "center" }}>›</button>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", marginBottom: 4 }}>
              {DAYS.map((d, i) => <div key={i} style={{ textAlign: "center", color: "#2d2d3a", fontSize: 11, fontWeight: 600, padding: "2px 0" }}>{d}</div>)}
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 3 }}>
              {Array(getFD(calMonth.y, calMonth.m)).fill(null).map((_, i) => <div key={"e" + i} />)}
              {Array(getDIM(calMonth.y, calMonth.m)).fill(null).map((_, i) => {
                const d = i + 1;
                const k = dKey(calMonth.y, calMonth.m, d);
                const dt = txnsOnDay(calMonth.y, calMonth.m, d);
                const dI = dt.filter((t) => t.type === "income").reduce((a, t) => a + t.amount, 0);
                const dE = dt.filter((t) => t.type === "expense").reduce((a, t) => a + t.amount, 0);
                const isT = new Date().getDate() === d && new Date().getMonth() === calMonth.m && new Date().getFullYear() === calMonth.y;
                const iS = calSel === k;
                return (
                  <div key={d} onClick={() => setCalSel(iS ? null : k)}
                    style={{ borderRadius: 9, padding: "4px 3px", minHeight: 44, cursor: dt.length ? "pointer" : "default", background: iS ? "rgba(99,102,241,0.2)" : isT ? "rgba(99,102,241,0.08)" : "#111118", border: iS ? "1px solid rgba(99,102,241,0.5)" : isT ? "1px solid rgba(99,102,241,0.2)" : "1px solid rgba(255,255,255,0.04)" }}>
                    <div style={{ textAlign: "center", color: isT ? "#818cf8" : dt.length ? "#cdd0e3" : "#2d2d3a", fontSize: 12, fontWeight: isT ? 700 : 400, marginBottom: 2 }}>{d}</div>
                    {dI > 0 && <div style={{ background: "rgba(16,185,129,0.2)", borderRadius: 3, padding: "1px 2px", textAlign: "center", fontSize: 8, color: "#34d399", fontWeight: 700, marginBottom: 1, overflow: "hidden", whiteSpace: "nowrap" }}>+{fmt(dI)}</div>}
                    {dE > 0 && <div style={{ background: "rgba(239,68,68,0.15)", borderRadius: 3, padding: "1px 2px", textAlign: "center", fontSize: 8, color: "#f87171", fontWeight: 700, overflow: "hidden", whiteSpace: "nowrap" }}>-{fmt(dE)}</div>}
                  </div>
                );
              })}
            </div>
            {calSel && selDayTxns.length > 0 && (
              <div style={{ marginTop: 14 }}>
                <div style={{ color: "#444", fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 8 }}>
                  {new Date(calSel + "T12:00:00").toLocaleDateString("en-IN", { weekday: "long", day: "numeric", month: "long" })}
                </div>
                {selDayTxns.map((t) => (
                  <div key={t.id} style={{ background: "#13131a", border: "1px solid rgba(255,255,255,0.05)", borderRadius: 12, padding: "9px 11px", marginBottom: 6, display: "flex", alignItems: "center", gap: 10 }}>
                    <div style={{ width: 36, height: 36, borderRadius: 10, flexShrink: 0, background: (ALL_C[t.category] || "#666") + "22", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>{t.emoji}</div>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ color: "#dde1e7", fontWeight: 600, fontSize: 13 }}>{t.description}</div>
                      <div style={{ color: "#3a3a4a", fontSize: 11 }}>{t.category}</div>
                    </div>
                    <div style={{ color: t.type === "income" ? "#34d399" : "#f87171", fontWeight: 700, fontSize: 14 }}>{t.type === "income" ? "+" : "-"}{fmt(t.amount)}</div>
                    <button onClick={() => { if (window.confirm(`Delete "${t.description}"?`)) deleteTxnById(t.id); }}
                      style={{ background: "rgba(239,68,68,0.1)", border: "1px solid rgba(239,68,68,0.15)", color: "#f87171", borderRadius: 8, width: 28, height: 28, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>🗑️</button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* STATS TAB */}
        {tab === "stats" && (
          <div style={{ flex: 1, overflowY: "auto", padding: 12, background: "#0b0b0f" }}>
            {!transactions.length
              ? <div style={{ textAlign: "center", color: "#2a2a2a", marginTop: 60 }}><div style={{ fontSize: 44, marginBottom: 10 }}>📊</div>No data yet.</div>
              : <>
                <div style={S.card}>
                  <div style={{ color: "#3a3a4a", fontSize: 10, textTransform: "uppercase", letterSpacing: 1, marginBottom: 6 }}>Net Balance</div>
                  <div style={{ color: balance >= 0 ? "#818cf8" : "#f87171", fontWeight: 900, fontSize: 30 }}>{balance < 0 ? "-" : ""}{fmt(balance)}</div>
                  <div style={{ display: "flex", gap: 16, marginTop: 10 }}>
                    <div><div style={{ color: "#34d399", fontWeight: 700, fontSize: 14 }}>+{fmt(totalIncome)}</div><div style={{ color: "#2d4a3e", fontSize: 10 }}>Total earned</div></div>
                    <div><div style={{ color: "#f87171", fontWeight: 700, fontSize: 14 }}>-{fmt(totalExpense)}</div><div style={{ color: "#4a2020", fontSize: 10 }}>Total spent</div></div>
                    <div><div style={{ color: "#818cf8", fontWeight: 700, fontSize: 14 }}>{transactions.length}</div><div style={{ color: "#2a2a3a", fontSize: 10 }}>Transactions</div></div>
                  </div>
                </div>
                {monthly.length > 0 && (
                  <div style={S.card}>
                    <div style={{ color: "#3a3a4a", fontSize: 10, textTransform: "uppercase", letterSpacing: 1, marginBottom: 12 }}>Monthly Overview</div>
                    <div style={{ display: "flex", gap: 4, alignItems: "flex-end", height: 80 }}>
                      {monthly.map((m, i) => (
                        <div key={i} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 1 }}>
                          <div style={{ width: "100%", display: "flex", gap: 1, alignItems: "flex-end", height: 64 }}>
                            <div style={{ flex: 1, background: "rgba(16,185,129,0.5)", borderRadius: "3px 3px 0 0", height: (m.inc / maxBar * 100) + "%", minHeight: m.inc > 0 ? 2 : 0 }} />
                            <div style={{ flex: 1, background: "rgba(239,68,68,0.5)", borderRadius: "3px 3px 0 0", height: (m.exp / maxBar * 100) + "%", minHeight: m.exp > 0 ? 2 : 0 }} />
                          </div>
                          <div style={{ color: "#333", fontSize: 8, textAlign: "center" }}>{m.label}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
                {expCats.length > 0 && (
                  <div style={S.card}>
                    <div style={{ color: "#3a3a4a", fontSize: 10, textTransform: "uppercase", letterSpacing: 1, marginBottom: 10 }}>Top Expenses</div>
                    {expCats.map(([cat, amt]) => (
                      <div key={cat} style={{ marginBottom: 10 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}><span style={{ color: "#9ca3af", fontSize: 12 }}>{cat}</span><span style={{ color: "#f87171", fontWeight: 600, fontSize: 12 }}>{fmt(amt)}</span></div>
                        <div style={{ height: 4, background: "#1e1e28", borderRadius: 2 }}><div style={{ height: "100%", width: (amt / expCats[0][1] * 100) + "%", background: EXP_C[cat] || "#f87171", borderRadius: 2 }} /></div>
                      </div>
                    ))}
                  </div>
                )}
                {incCats.length > 0 && (
                  <div style={S.card}>
                    <div style={{ color: "#3a3a4a", fontSize: 10, textTransform: "uppercase", letterSpacing: 1, marginBottom: 10 }}>Income Sources</div>
                    {incCats.map(([cat, amt]) => (
                      <div key={cat} style={{ marginBottom: 10 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}><span style={{ color: "#9ca3af", fontSize: 12 }}>{cat}</span><span style={{ color: "#34d399", fontWeight: 600, fontSize: 12 }}>{fmt(amt)}</span></div>
                        <div style={{ height: 4, background: "#1e1e28", borderRadius: 2 }}><div style={{ height: "100%", width: (amt / incCats[0][1] * 100) + "%", background: INC_C[cat] || "#34d399", borderRadius: 2 }} /></div>
                      </div>
                    ))}
                  </div>
                )}
              </>
            }
          </div>
        )}

        {/* REVIEW TAB */}
        {tab === "review" && scanResult && (
          <div style={{ flex: 1, overflowY: "auto", padding: 12, background: "#0b0b0f" }}>
            <div style={{ background: "rgba(99,102,241,0.08)", border: "1px solid rgba(99,102,241,0.2)", borderRadius: 14, padding: "12px 14px", marginBottom: 12 }}>
              <div style={{ color: "#a5b4fc", fontWeight: 700, fontSize: 14, marginBottom: 4 }}>🔍 {scanResult.transactions.length} transactions found</div>
              <div style={{ color: "#555", fontSize: 12 }}>{scanResult.summary}</div>
            </div>
            {scanResult.transactions.map((t, i) => (
              <div key={i} style={{ background: "#13131a", border: "1px solid rgba(255,255,255,0.05)", borderRadius: 12, padding: "9px 11px", marginBottom: 7, display: "flex", alignItems: "center", gap: 10 }}>
                <div style={{ width: 36, height: 36, borderRadius: 10, flexShrink: 0, background: (ALL_C[t.category] || "#666") + "22", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>{t.emoji}</div>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ color: "#dde1e7", fontWeight: 600, fontSize: 13 }}>{t.description}</div>
                  <div style={{ color: "#3a3a4a", fontSize: 11 }}>{t.category}</div>
                </div>
                <div style={{ color: t.type === "income" ? "#34d399" : "#f87171", fontWeight: 700, fontSize: 14, marginRight: 6 }}>{t.type === "income" ? "+" : "-"}{fmt(t.amount)}</div>
                <button onClick={() => removeItem(i)} style={{ background: "rgba(239,68,68,0.1)", border: "1px solid rgba(239,68,68,0.2)", color: "#f87171", borderRadius: 8, width: 28, height: 28, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", justifyContent: "center" }}>✕</button>
              </div>
            ))}
            <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
              <button onClick={rejectScan} style={{ flex: 1, padding: "11px 0", borderRadius: 12, background: "rgba(239,68,68,0.08)", border: "1px solid rgba(239,68,68,0.18)", color: "#f87171", fontWeight: 600, fontSize: 13, cursor: "pointer" }}>✕ Discard</button>
              <button onClick={confirmScan} style={{ flex: 2, padding: "11px 0", borderRadius: 12, background: "linear-gradient(135deg,#4338ca,#6366f1)", border: "none", color: "#fff", fontWeight: 700, fontSize: 13, cursor: "pointer" }}>✓ Record {scanResult.transactions.length} Transactions</button>
            </div>
          </div>
        )}

        {dragOver && (
          <div style={{ position: "absolute", inset: 0, background: "rgba(99,102,241,0.06)", display: "flex", alignItems: "center", justifyContent: "center", pointerEvents: "none", zIndex: 20, border: "2px dashed #6366f1", borderRadius: 28 }}>
            <div style={{ background: "rgba(0,0,0,0.85)", borderRadius: 16, padding: "16px 24px", textAlign: "center" }}>
              <div style={{ fontSize: 36, marginBottom: 8 }}>📂</div>
              <div style={{ color: "#a5b4fc", fontSize: 16, fontWeight: 700 }}>Drop to scan</div>
            </div>
          </div>
        )}
      </div>
      <style>{`
        @keyframes pulse { 0%,60%,100% { transform: translateY(0); opacity: 0.5; } 30% { transform: translateY(-5px); opacity: 1; } }
        ::-webkit-scrollbar { width: 3px; }
        ::-webkit-scrollbar-thumb { background: #1e1e28; border-radius: 4px; }
      `}</style>
    </div>
  );
}
