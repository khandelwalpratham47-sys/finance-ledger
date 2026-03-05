import { useState, useRef, useEffect } from "react";

const SYSTEM_PROMPT = `You are an intelligent WhatsApp expense tracking assistant. Your job is to:
1. Parse natural language expense messages (e.g. "spent 250 on lunch", "paid 1200 for groceries", "uber 85")
2. Extract: amount, category, description, and date (assume today if not mentioned)
3. Reply in a friendly, concise WhatsApp-style tone with a confirmation
4. Also handle queries like "how much did I spend today?", "show my expenses", "total this week", "delete last entry"
5. For summaries, provide a clean breakdown

Always respond with a JSON object in this exact format (no markdown, no extra text):
{
  "reply": "your friendly message here",
  "action": "add" | "summary" | "delete" | "none",
  "expense": {
    "amount": 250,
    "category": "Food",
    "description": "lunch",
    "emoji": "🍱"
  }
}

Categories to use: Food 🍱, Transport 🚗, Shopping 🛍️, Entertainment 🎬, Health 💊, Bills 💡, Groceries 🛒, Other 📦

If the message is not expense-related or is a greeting, set action to "none" and expense to null.
If summarizing, set action to "summary" and expense to null.`;

const CATEGORIES = {
  Food: "🍱", Transport: "🚗", Shopping: "🛍️",
  Entertainment: "🎬", Health: "💊", Bills: "💡",
  Groceries: "🛒", Other: "📦"
};

const CAT_COLORS = {
  Food: "#f97316", Transport: "#3b82f6", Shopping: "#a855f7",
  Entertainment: "#ec4899", Health: "#22c55e", Bills: "#eab308",
  Groceries: "#14b8a6", Other: "#94a3b8"
};

function formatTime(date) {
  return date.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
}

function formatCurrency(n) {
  return "₹" + Number(n).toLocaleString("en-IN");
}

export default function ExpenseTrackerAgent() {
  const [messages, setMessages] = useState([
    {
      id: 1, from: "bot", time: new Date(),
      text: "👋 Hi! I'm your expense tracker.\n\nJust message me like:\n• *spent 250 on lunch*\n• *paid 1200 for groceries*\n• *uber 85*\n• *show my expenses*\n• *total today*"
    }
  ]);
  const [expenses, setExpenses] = useState([]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [tab, setTab] = useState("chat");
  const bottomRef = useRef(null);
  const inputRef = useRef(null);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages, loading]);

  async function sendMessage() {
    const text = input.trim();
    if (!text || loading) return;
    setInput("");

    const userMsg = { id: Date.now(), from: "user", time: new Date(), text };
    setMessages(prev => [...prev, userMsg]);
    setLoading(true);

    const expenseSummary = expenses.length
      ? `\n\nCurrent expenses logged (${expenses.length} total, sum ₹${expenses.reduce((a, e) => a + e.amount, 0)}):\n` +
        expenses.slice(-10).map(e => `- ${e.emoji} ${e.description} ₹${e.amount} (${e.category})`).join("\n")
      : "\n\nNo expenses logged yet.";

    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 500,
          system: SYSTEM_PROMPT + expenseSummary,
          messages: [{ role: "user", content: text }]
        })
      });

      const data = await res.json();
      const raw = data.content?.map(c => c.text || "").join("") || "{}";

      let parsed;
      try {
        const clean = raw.replace(/```json|```/g, "").trim();
        parsed = JSON.parse(clean);
      } catch {
        parsed = { reply: raw, action: "none", expense: null };
      }

      if (parsed.action === "add" && parsed.expense) {
        const newExp = {
          id: Date.now(),
          ...parsed.expense,
          date: new Date(),
          emoji: parsed.expense.emoji || CATEGORIES[parsed.expense.category] || "📦"
        };
        setExpenses(prev => [...prev, newExp]);
      }

      if (parsed.action === "delete") {
        setExpenses(prev => prev.slice(0, -1));
      }

      const botMsg = {
        id: Date.now() + 1, from: "bot", time: new Date(),
        text: parsed.reply || "Got it!",
        expense: parsed.action === "add" ? parsed.expense : null
      };
      setMessages(prev => [...prev, botMsg]);
    } catch (e) {
      setMessages(prev => [...prev, {
        id: Date.now() + 1, from: "bot", time: new Date(),
        text: "⚠️ Something went wrong. Please try again."
      }]);
    }
    setLoading(false);
  }

  function handleKey(e) {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendMessage(); }
  }

  const totalSpent = expenses.reduce((a, e) => a + e.amount, 0);
  const byCategory = expenses.reduce((acc, e) => {
    acc[e.category] = (acc[e.category] || 0) + e.amount;
    return acc;
  }, {});

  const todayExpenses = expenses.filter(e => {
    const today = new Date();
    return e.date.toDateString() === today.toDateString();
  });
  const todayTotal = todayExpenses.reduce((a, e) => a + e.amount, 0);

  return (
    <div style={{
      fontFamily: "'Segoe UI', system-ui, sans-serif",
      background: "#0a0a0a",
      minHeight: "100vh",
      display: "flex",
      flexDirection: "column",
      alignItems: "center",
      justifyContent: "center",
      padding: "16px"
    }}>
      <div style={{
        width: "100%", maxWidth: "420px",
        background: "#111",
        borderRadius: "24px",
        overflow: "hidden",
        boxShadow: "0 32px 80px rgba(0,0,0,0.8), 0 0 0 1px rgba(255,255,255,0.06)",
        display: "flex", flexDirection: "column",
        height: "min(780px, 95vh)"
      }}>

        {/* Header */}
        <div style={{
          background: "linear-gradient(135deg, #1a472a 0%, #16a34a 100%)",
          padding: "16px 20px",
          display: "flex", alignItems: "center", gap: "12px"
        }}>
          <div style={{
            width: 44, height: 44, borderRadius: "50%",
            background: "rgba(255,255,255,0.15)",
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: 22
          }}>💰</div>
          <div style={{ flex: 1 }}>
            <div style={{ color: "#fff", fontWeight: 700, fontSize: 16 }}>Expense Tracker</div>
            <div style={{ color: "rgba(255,255,255,0.7)", fontSize: 12 }}>
              {loading ? "typing..." : "AI Agent • Online"}
            </div>
          </div>
          <div style={{
            background: "rgba(255,255,255,0.15)",
            borderRadius: 20, padding: "4px 12px",
            color: "#fff", fontSize: 13, fontWeight: 600
          }}>
            {formatCurrency(totalSpent)}
          </div>
        </div>

        {/* Tabs */}
        <div style={{
          display: "flex", background: "#1a1a1a",
          borderBottom: "1px solid rgba(255,255,255,0.06)"
        }}>
          {["chat", "expenses", "summary"].map(t => (
            <button key={t} onClick={() => setTab(t)} style={{
              flex: 1, padding: "10px 0",
              background: "none", border: "none",
              color: tab === t ? "#22c55e" : "#666",
              fontSize: 13, fontWeight: 600, cursor: "pointer",
              textTransform: "capitalize",
              borderBottom: tab === t ? "2px solid #22c55e" : "2px solid transparent",
              transition: "all 0.2s"
            }}>{t === "chat" ? "💬 Chat" : t === "expenses" ? "📋 Log" : "📊 Summary"}</button>
          ))}
        </div>

        {/* Chat Tab */}
        {tab === "chat" && (
          <>
            <div style={{
              flex: 1, overflowY: "auto", padding: "16px",
              background: "#0d1117",
              backgroundImage: "radial-gradient(circle at 20% 80%, rgba(22,163,74,0.05) 0%, transparent 50%)"
            }}>
              {messages.map(msg => (
                <div key={msg.id} style={{
                  display: "flex",
                  justifyContent: msg.from === "user" ? "flex-end" : "flex-start",
                  marginBottom: 8
                }}>
                  <div style={{
                    maxWidth: "78%",
                    background: msg.from === "user"
                      ? "linear-gradient(135deg, #16a34a, #15803d)"
                      : "#1e2530",
                    borderRadius: msg.from === "user"
                      ? "18px 18px 4px 18px"
                      : "18px 18px 18px 4px",
                    padding: "10px 14px",
                    boxShadow: "0 2px 8px rgba(0,0,0,0.3)"
                  }}>
                    {msg.expense && (
                      <div style={{
                        background: "rgba(0,0,0,0.2)",
                        borderRadius: 10, padding: "6px 10px",
                        marginBottom: 6, display: "flex",
                        alignItems: "center", gap: 8
                      }}>
                        <span style={{ fontSize: 20 }}>{msg.expense.emoji}</span>
                        <div>
                          <div style={{ color: "#fff", fontWeight: 700, fontSize: 15 }}>
                            {formatCurrency(msg.expense.amount)}
                          </div>
                          <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 11 }}>
                            {msg.expense.category}
                          </div>
                        </div>
                      </div>
                    )}
                    <div style={{
                      color: "#e2e8f0", fontSize: 14, lineHeight: 1.5,
                      whiteSpace: "pre-wrap"
                    }}>
                      {msg.text.replace(/\*(.*?)\*/g, "$1")}
                    </div>
                    <div style={{
                      color: "rgba(255,255,255,0.4)", fontSize: 10,
                      textAlign: "right", marginTop: 4
                    }}>{formatTime(msg.time)}</div>
                  </div>
                </div>
              ))}
              {loading && (
                <div style={{ display: "flex", justifyContent: "flex-start", marginBottom: 8 }}>
                  <div style={{
                    background: "#1e2530", borderRadius: "18px 18px 18px 4px",
                    padding: "12px 16px", display: "flex", gap: 4
                  }}>
                    {[0, 1, 2].map(i => (
                      <div key={i} style={{
                        width: 7, height: 7, borderRadius: "50%",
                        background: "#22c55e",
                        animation: "bounce 1.2s infinite",
                        animationDelay: `${i * 0.2}s`
                      }} />
                    ))}
                  </div>
                </div>
              )}
              <div ref={bottomRef} />
            </div>

            {/* Input */}
            <div style={{
              padding: "12px 16px",
              background: "#111",
              borderTop: "1px solid rgba(255,255,255,0.06)",
              display: "flex", gap: 10, alignItems: "flex-end"
            }}>
              <textarea
                ref={inputRef}
                value={input}
                onChange={e => setInput(e.target.value)}
                onKeyDown={handleKey}
                placeholder="Type an expense... e.g. lunch 250"
                rows={1}
                style={{
                  flex: 1, background: "#1e2530",
                  border: "1px solid rgba(255,255,255,0.1)",
                  borderRadius: 22, padding: "10px 16px",
                  color: "#e2e8f0", fontSize: 14, resize: "none",
                  outline: "none", fontFamily: "inherit",
                  lineHeight: 1.4,
                  maxHeight: 80, overflowY: "auto"
                }}
              />
              <button onClick={sendMessage} disabled={!input.trim() || loading} style={{
                width: 44, height: 44, borderRadius: "50%",
                background: input.trim() && !loading
                  ? "linear-gradient(135deg, #16a34a, #15803d)"
                  : "#2d2d2d",
                border: "none", cursor: input.trim() && !loading ? "pointer" : "default",
                display: "flex", alignItems: "center", justifyContent: "center",
                fontSize: 18, transition: "all 0.2s", flexShrink: 0
              }}>
                ➤
              </button>
            </div>
          </>
        )}

        {/* Expenses Log Tab */}
        {tab === "expenses" && (
          <div style={{ flex: 1, overflowY: "auto", padding: "16px", background: "#0d1117" }}>
            {expenses.length === 0 ? (
              <div style={{ textAlign: "center", color: "#444", marginTop: 60, fontSize: 14 }}>
                <div style={{ fontSize: 48, marginBottom: 12 }}>📭</div>
                No expenses yet.<br />Start chatting to log them!
              </div>
            ) : (
              <>
                <div style={{
                  background: "linear-gradient(135deg, #16a34a22, #15803d11)",
                  border: "1px solid #22c55e33",
                  borderRadius: 14, padding: "14px 16px",
                  marginBottom: 16, display: "flex", justifyContent: "space-between"
                }}>
                  <div>
                    <div style={{ color: "#94a3b8", fontSize: 11, marginBottom: 2 }}>TODAY</div>
                    <div style={{ color: "#22c55e", fontWeight: 700, fontSize: 20 }}>{formatCurrency(todayTotal)}</div>
                  </div>
                  <div style={{ textAlign: "right" }}>
                    <div style={{ color: "#94a3b8", fontSize: 11, marginBottom: 2 }}>ALL TIME</div>
                    <div style={{ color: "#fff", fontWeight: 700, fontSize: 20 }}>{formatCurrency(totalSpent)}</div>
                  </div>
                </div>
                {[...expenses].reverse().map(exp => (
                  <div key={exp.id} style={{
                    background: "#1e2530",
                    borderRadius: 14, padding: "12px 14px",
                    marginBottom: 8, display: "flex",
                    alignItems: "center", gap: 12
                  }}>
                    <div style={{
                      width: 42, height: 42, borderRadius: 12,
                      background: (CAT_COLORS[exp.category] || "#666") + "22",
                      display: "flex", alignItems: "center",
                      justifyContent: "center", fontSize: 20, flexShrink: 0
                    }}>{exp.emoji}</div>
                    <div style={{ flex: 1 }}>
                      <div style={{ color: "#e2e8f0", fontWeight: 600, fontSize: 14 }}>
                        {exp.description}
                      </div>
                      <div style={{ color: "#64748b", fontSize: 11 }}>
                        {exp.category} • {exp.date.toLocaleDateString()}
                      </div>
                    </div>
                    <div style={{
                      color: CAT_COLORS[exp.category] || "#94a3b8",
                      fontWeight: 700, fontSize: 15
                    }}>{formatCurrency(exp.amount)}</div>
                  </div>
                ))}
              </>
            )}
          </div>
        )}

        {/* Summary Tab */}
        {tab === "summary" && (
          <div style={{ flex: 1, overflowY: "auto", padding: "16px", background: "#0d1117" }}>
            {expenses.length === 0 ? (
              <div style={{ textAlign: "center", color: "#444", marginTop: 60, fontSize: 14 }}>
                <div style={{ fontSize: 48, marginBottom: 12 }}>📊</div>
                No data yet.<br />Log some expenses first!
              </div>
            ) : (
              <>
                <div style={{
                  background: "#1e2530", borderRadius: 16,
                  padding: "16px", marginBottom: 16
                }}>
                  <div style={{ color: "#94a3b8", fontSize: 11, marginBottom: 8 }}>TOTAL SPENT</div>
                  <div style={{ color: "#22c55e", fontWeight: 800, fontSize: 32 }}>
                    {formatCurrency(totalSpent)}
                  </div>
                  <div style={{ color: "#64748b", fontSize: 12, marginTop: 4 }}>
                    {expenses.length} transactions
                  </div>
                </div>

                <div style={{ color: "#94a3b8", fontSize: 11, marginBottom: 10, fontWeight: 600 }}>
                  BY CATEGORY
                </div>
                {Object.entries(byCategory).sort((a, b) => b[1] - a[1]).map(([cat, amt]) => {
                  const pct = Math.round((amt / totalSpent) * 100);
                  return (
                    <div key={cat} style={{ marginBottom: 12 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                        <div style={{ color: "#e2e8f0", fontSize: 13 }}>
                          {CATEGORIES[cat]} {cat}
                        </div>
                        <div style={{ color: "#e2e8f0", fontWeight: 600, fontSize: 13 }}>
                          {formatCurrency(amt)} <span style={{ color: "#64748b", fontWeight: 400 }}>({pct}%)</span>
                        </div>
                      </div>
                      <div style={{
                        height: 6, background: "#2d3748",
                        borderRadius: 3, overflow: "hidden"
                      }}>
                        <div style={{
                          height: "100%",
                          width: `${pct}%`,
                          background: CAT_COLORS[cat] || "#22c55e",
                          borderRadius: 3,
                          transition: "width 0.6s ease"
                        }} />
                      </div>
                    </div>
                  );
                })}
              </>
            )}
          </div>
        )}
      </div>

      <style>{`
        @keyframes bounce {
          0%, 60%, 100% { transform: translateY(0); }
          30% { transform: translateY(-6px); }
        }
        ::-webkit-scrollbar { width: 4px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: #333; border-radius: 4px; }
      `}</style>
    </div>
  );
}
