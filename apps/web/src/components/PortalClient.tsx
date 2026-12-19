"use client";

import { useState } from "react";

type TabKey = "insights" | "connectors" | "copilot" | "security";

const DEMO_WORKSPACES = [
  { id: "ws-acme", label: "Acme Demo Foods (Synthetic)" },
  { id: "ws-nova", label: "Nova Demo Homecare (Synthetic)" },
];

const DEMO_CARDS = [
  {
    priority: "CRITICAL" as const,
    module: "Budget Sufficiency",
    title: "High-ROAS Campaign Exhausted Early",
    platform: "Flipkart Minutes",
    detail:
      "Synthetic Demo Campaign 'DEMO_SNACKS_KW_TOP' hit Out of Budget at 13:45 IST (ROAS 3.1). Estimated missed revenue: ₹18,400. Human approval required to adjust cap.",
  },
  {
    priority: "WARNING" as const,
    module: "Keyword Efficiency",
    title: "₹2,450 Spent on Zero-Order Keywords",
    platform: "Blinkit + Amazon",
    detail:
      "3 synthetic exact-match search terms spent ₹2,450 with 0 attributed orders over the last 7 days.",
  },
  {
    priority: "WARNING" as const,
    module: "Data & Delivery Diagnostics",
    title: "Active Campaign With ₹0 Spend",
    platform: "Flipkart National",
    detail:
      "1 synthetic campaign stayed Active for 24h with ₹0 delivery — check SKU stock or bid floor.",
  },
];

export default function PortalClient() {
  const [tab, setTab] = useState<TabKey>("insights");
  const [workspace, setWorkspace] = useState(DEMO_WORKSPACES[0].id);
  const [question, setQuestion] = useState("");
  const [messages, setMessages] = useState<
    Array<{ role: "user" | "assistant"; text: string; cite?: string }>
  >([
    {
      role: "assistant",
      text: "PulseIQ Copilot is running in read-only, Zero-Data-Retention demo mode. Ask about budget exhaustions, wasted keywords, placement ROAS, or missing report days.",
      cite: "Synthetic tenant · RLS scoped · ap-south-1",
    },
  ]);

  function askCopilot(e: React.FormEvent) {
    e.preventDefault();
    const q = question.trim();
    if (!q) return;
    setMessages((prev) => [
      ...prev,
      { role: "user", text: q },
      {
        role: "assistant",
        text: `Demo response for workspace ${workspace}: 1 high-ROAS campaign exhausted at 13:45 IST (ROAS 3.1), and 3 zero-order keywords spent ₹2,450. Connect FastAPI /api/v1/copilot/query for live tenant-scoped answers.`,
        cite: "Tools: get_dod_summary, get_exhausted_campaigns, get_wasted_keywords · ZDR Compliant",
      },
    ]);
    setQuestion("");
  }

  return (
    <main className="shell">
      <header className="topbar">
        <div>
          <div className="brand-row">
            <h1 style={{ margin: 0, fontSize: 20 }}>AdPulse Enterprise</h1>
            <span className="pill">ap-south-1 · RLS Isolated · Demo</span>
          </div>
          <p className="muted" style={{ margin: "4px 0 0" }}>
            Multi-tenant retail media monitoring &amp; agentic copilot (Synthetic demo workspace — zero client data)
          </p>
        </div>

        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <label className="muted" htmlFor="ws-select">Workspace:</label>
          <select
            id="ws-select"
            className="select"
            value={workspace}
            onChange={(e) => setWorkspace(e.target.value)}
          >
            {DEMO_WORKSPACES.map((w) => (
              <option key={w.id} value={w.id}>
                {w.label}
              </option>
            ))}
          </select>
        </div>
      </header>

      <nav className="tabs">
        {(
          [
            ["insights", "Action Cards (Flow)"],
            ["connectors", "Zero-Terminal Onboarding"],
            ["copilot", "PulseIQ Copilot"],
            ["security", "Security & DPDP Compliance"],
          ] as const
        ).map(([id, label]) => (
          <button
            key={id}
            type="button"
            className={`tab-btn ${tab === id ? "active" : ""}`}
            onClick={() => setTab(id)}
          >
            {label}
          </button>
        ))}
      </nav>

      {tab === "insights" && (
        <section className="grid">
          {DEMO_CARDS.map((c) => (
            <article key={c.title} className="card">
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
                <span className={`badge ${c.priority === "CRITICAL" ? "badge-crit" : "badge-warn"}`}>
                  {c.priority}
                </span>
                <span className="muted">{c.platform}</span>
              </div>
              <h3 style={{ margin: "0 0 6px", fontSize: 15 }}>{c.title}</h3>
              <p className="muted" style={{ margin: 0, lineHeight: 1.5 }}>{c.detail}</p>
            </article>
          ))}
        </section>
      )}

      {tab === "connectors" && (
        <section className="grid">
          <div className="card">
            <span className="badge badge-ok">RECOMMENDED · ZERO CREDENTIALS</span>
            <h3 style={{ margin: "8px 0 6px" }}>Scheduled CSV / Email Auto-Ingest</h3>
            <p className="muted">
              No Python, no terminal, no passwords. Client forwards scheduled reports from Flipkart, Blinkit, Zepto, Instamart, or Amazon to:
            </p>
            <div className="mono" style={{ padding: 10, background: "#f8fafc", borderRadius: 8, border: "1px solid var(--border)" }}>
              ingest-{workspace.slice(-4)}9f2a@ingest.adpulse.local
            </div>
          </div>
          <div className="card">
            <span className="badge badge-ok">ENTERPRISE · READ-ONLY SEAT</span>
            <h3 style={{ margin: "8px 0 6px" }}>Delegated Viewer Invite</h3>
            <p className="muted">
              Client adds this dedicated read-only service seat inside their Ads Business Account. Instant one-click revocation anytime:
            </p>
            <div className="mono" style={{ padding: 10, background: "#f8fafc", borderRadius: 8, border: "1px solid var(--border)" }}>
              readonly-{workspace.slice(-4)}9f2a@connectors.adpulse.local
            </div>
          </div>
        </section>
      )}

      {tab === "copilot" && (
        <section className="card">
          <h3 style={{ marginTop: 0 }}>PulseIQ — Tenant-Scoped Read-Only Agent</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 10, marginBottom: 12 }}>
            {messages.map((m, i) => (
              <div
                key={i}
                style={{
                  alignSelf: m.role === "user" ? "flex-end" : "flex-start",
                  maxWidth: "82%",
                  padding: "10px 14px",
                  borderRadius: 10,
                  background: m.role === "user" ? "#eff6ff" : "#f8fafc",
                  border: "1px solid var(--border)",
                }}
              >
                <div style={{ fontSize: 13 }}>{m.text}</div>
                {m.cite && (
                  <div className="mono muted" style={{ marginTop: 6, fontSize: 11 }}>
                    {m.cite}
                  </div>
                )}
              </div>
            ))}
          </div>
          <form onSubmit={askCopilot} style={{ display: "flex", gap: 8 }}>
            <input
              className="input"
              style={{ flex: 1 }}
              placeholder="Ask why ROAS dropped, which keywords wasted spend, or which campaigns exhausted..."
              value={question}
              onChange={(e) => setQuestion(e.target.value)}
            />
            <button type="submit" className="btn btn-primary">
              Ask PulseIQ
            </button>
          </form>
        </section>
      )}

      {tab === "security" && (
        <section className="grid">
          <div className="card">
            <h3 style={{ marginTop: 0 }}>Hard Multi-Tenant Isolation</h3>
            <p className="muted">
              Every PostgreSQL table enforces FORCE ROW LEVEL SECURITY scoped to the verified JWT tenant claim. Zero cross-tenant reads, exports, or AI leaks.
            </p>
          </div>
          <div className="card">
            <h3 style={{ marginTop: 0 }}>DPDP Act 2023 &amp; SOC 2 Controls</h3>
            <p className="muted">
              Hosted in Mumbai (ap-south-1) with append-only audit logs, PII scrubbing before optional ZDR LLM calls, OWNER-only data export, and cryptographic purge endpoints.
            </p>
          </div>
        </section>
      )}
    </main>
  );
}
