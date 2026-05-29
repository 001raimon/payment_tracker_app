import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

const MASTER_DATA = [
  { id: "C001", name: "Alice Martínez",  fee: 120, paid: false },
  { id: "C002", name: "Bruno Silva",     fee: 95,  paid: false },
  { id: "C003", name: "Clara Dupont",    fee: 110, paid: false },
  { id: "C004", name: "David Okafor",    fee: 85,  paid: false },
  { id: "C005", name: "Elena Rossi",     fee: 130, paid: false },
  { id: "C006", name: "Fernando García", fee: 100, paid: false },
  { id: "C007", name: "Grace Kim",       fee: 90,  paid: false },
  { id: "C008", name: "Hamid Rahimi",    fee: 115, paid: false },
  { id: "C009", name: "Ingrid Larsson",  fee: 75,  paid: false },
  { id: "C010", name: "João Ferreira",   fee: 105, paid: false },
  { id: "C011", name: "Katya Volkov",    fee: 95,  paid: false },
  { id: "C012", name: "Lucas Mendes",    fee: 80,  paid: false },
];

const BANK_DATA = [
  { date: "2025-04-03", description: "Alice Martinez",  reference: "C001", amount: 120 },
  { date: "2025-04-05", description: "B. Silva",        reference: "C002", amount: 95  },
  { date: "2025-04-07", description: "Clara Dupond",    reference: "C003", amount: 110 },
  { date: "2025-04-10", description: "David Okafor",    reference: "C004", amount: 85  },
  { date: "2025-04-11", description: "E Rossi",         reference: "REF-005", amount: 130 },
  { date: "2025-04-14", description: "F. Garcia",       reference: "C006", amount: 100 },
  { date: "2025-04-18", description: "Gracia Kim",      reference: "UNKNOWN", amount: 90 },
  { date: "2025-04-22", description: "Joao Ferreira",   reference: "C010", amount: 105 },
];

function levenshtein(a, b) {
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, (_, i) =>
    Array.from({ length: n + 1 }, (_, j) => i === 0 ? j : j === 0 ? i : 0)
  );
  for (let i = 1; i <= m; i++)
    for (let j = 1; j <= n; j++)
      dp[i][j] = a[i-1] === b[j-1] ? dp[i-1][j-1] : 1 + Math.min(dp[i-1][j], dp[i][j-1], dp[i-1][j-1]);
  return dp[m][n];
}

function fuzzyScore(a, b) {
  const s1 = a.toLowerCase().trim(), s2 = b.toLowerCase().trim();
  if (s1 === s2) return 1;
  return 1 - levenshtein(s1, s2) / Math.max(s1.length, s2.length);
}

function matchPayment(row, customers) {
  let best = null, bestScore = 0;
  for (const c of customers) {
    const refMatch = row.reference && row.reference === c.id;
    const score = refMatch ? 1 : fuzzyScore(row.description, c.name);
    if (score > bestScore) { bestScore = score; best = c; }
  }
  return bestScore >= 0.6 ? { customer: best, score: bestScore } : null;
}

function generateExcel(customers) {
  const ws = XLSX.utils.json_to_sheet(customers.map(c => ({
    ID: c.id, Name: c.name, Fee: c.fee,
    Status: c.paid ? "PAID" : "UNPAID",
    "Matched by": c.matchedBy || ""
  })));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Payment Status");
  return XLSX.write(wb, { bookType: "xlsx", type: "base64" });
}

const Badge = ({ children, variant = "neutral" }) => {
  const map = {
    paid:    { bg: "#EAF3DE", color: "#27500A", border: "#C0DD97" },
    unpaid:  { bg: "#FCEBEB", color: "#791F1F", border: "#F7C1C1" },
    fuzzy:   { bg: "#FAEEDA", color: "#633806", border: "#FAC775" },
    ref:     { bg: "#E6F1FB", color: "#0C447C", border: "#B5D4F4" },
    neutral: { bg: "var(--color-background-secondary)", color: "var(--color-text-secondary)", border: "var(--color-border-tertiary)" },
  };
  const s = map[variant] || map.neutral;
  return (
    <span style={{ display: "inline-block", fontSize: 11, fontWeight: 500, padding: "2px 8px", borderRadius: 99, background: s.bg, color: s.color, border: `0.5px solid ${s.border}` }}>
      {children}
    </span>
  );
};

const StatCard = ({ icon, label, value, sub, variant = "neutral" }) => {
  const accent = variant === "success" ? "#27500A" : variant === "danger" ? "#791F1F" : "var(--color-text-primary)";
  const bg     = variant === "success" ? "#EAF3DE" : variant === "danger" ? "#FCEBEB" : "var(--color-background-secondary)";
  const border = variant === "success" ? "#C0DD97" : variant === "danger" ? "#F7C1C1" : "var(--color-border-tertiary)";
  return (
    <div style={{ background: bg, border: `0.5px solid ${border}`, borderRadius: "var(--border-radius-lg)", padding: "1rem 1.25rem" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 4 }}>
        <i className={`ti ${icon}`} style={{ fontSize: 16, color: accent }} aria-hidden="true" />
        <span style={{ fontSize: 13, color: accent, fontWeight: 500 }}>{label}</span>
      </div>
      <div style={{ fontSize: 28, fontWeight: 500, color: accent, lineHeight: 1 }}>{value}</div>
      {sub && <div style={{ fontSize: 12, color: accent, opacity: 0.7, marginTop: 4 }}>{sub}</div>}
    </div>
  );
};

const StepIndicator = ({ current }) => {
  const steps = ["Upload", "Reconcile", "Send email"];
  const keys  = ["upload", "reconcile", "email"];
  const idx   = keys.indexOf(current);
  return (
    <div style={{ display: "flex", alignItems: "center", marginBottom: 28 }}>
      {steps.map((s, i) => {
        const done = i < idx, active = i === idx;
        return (
          <div key={s} style={{ display: "flex", alignItems: "center" }}>
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 4 }}>
              <div style={{
                width: 28, height: 28, borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center",
                fontSize: 12, fontWeight: 500,
                background: done ? "#639922" : active ? "var(--color-text-primary)" : "var(--color-background-secondary)",
                color: done ? "#fff" : active ? "var(--color-background-primary)" : "var(--color-text-tertiary)",
                border: `0.5px solid ${done ? "#639922" : active ? "var(--color-text-primary)" : "var(--color-border-secondary)"}`,
              }}>
                {done ? <i className="ti ti-check" style={{ fontSize: 13 }} /> : i + 1}
              </div>
              <span style={{ fontSize: 11, fontWeight: active ? 500 : 400, color: active ? "var(--color-text-primary)" : "var(--color-text-tertiary)", whiteSpace: "nowrap" }}>{s}</span>
            </div>
            {i < 2 && <div style={{ width: 48, height: 0.5, background: i < idx ? "#C0DD97" : "var(--color-border-tertiary)", margin: "0 4px", marginBottom: 16 }} />}
          </div>
        );
      })}
    </div>
  );
};

export default function App() {
  const [step, setStep]             = useState("upload");
  const [masterFile, setMasterFile] = useState(null);
  const [bankFile, setBankFile]     = useState(null);
  const [masterData, setMasterData] = useState(null);
  const [bankData, setBankData]     = useState(null);
  const [results, setResults]       = useState(null);
  const [emailStatus, setEmailStatus] = useState(null);
  const [sending, setSending]       = useState(false);
  const masterRef = useRef();
  const bankRef   = useRef();

  useEffect(() => {
    const s = document.createElement("script");
    s.src = "https://cdn.jsdelivr.net/npm/@emailjs/browser@4/dist/email.min.js";
    s.onload = () => window.emailjs.init({ publicKey: "qk8E1fZeHGSnYX_A6" });
    document.head.appendChild(s);
  }, []);

  function useSampleData() {
    setMasterData(MASTER_DATA.map(c => ({ ...c })));
    setBankData(BANK_DATA);
    setMasterFile("sample_customers.xlsx");
    setBankFile("sample_bank_statement.xlsx");
  }

  function parseFile(file, setter) {
    const r = new FileReader();
    r.onload = e => {
      const wb = XLSX.read(e.target.result, { type: "binary" });
      setter(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]));
    };
    r.readAsBinaryString(file);
  }

  function runReconciliation() {
    const customers = masterData.map(c => ({ ...c, paid: false, matchedBy: "" }));
    const log = [];
    for (const row of bankData) {
      const m = matchPayment(row, customers);
      if (m) {
        const c = customers.find(x => x.id === m.customer.id);
        if (c && !c.paid) {
          c.paid = true;
          c.matchedBy = m.score === 1 && row.reference === c.id ? "reference" : `name (${Math.round(m.score * 100)}%)`;
          log.push({ bank: row.description, ref: row.reference, customer: c.name, method: c.matchedBy, matched: true });
        }
      } else {
        log.push({ bank: row.description, ref: row.reference, customer: "No match found", method: "—", matched: false });
      }
    }
    setResults({ customers, log });
    setStep("reconcile");
  }

  async function sendEmail() {
    setSending(true);
    setEmailStatus(null);
    const unpaid = results.customers.filter(c => !c.paid);
    const unpaidList = unpaid.map(c => `- ${c.name} (${c.id}): EUR ${c.fee}`).join("\n");
    const message = `Hello,\n\nThe following customers have not paid their April 2025 invoice:\n\n${unpaidList}\n\nTotal outstanding: EUR ${unpaid.reduce((s, c) => s + c.fee, 0)}\n\nThis is an automated message.`;
    try {
      await window.emailjs.send("service_rAImon", "template_paymentdue", {
        to_email: "001raimon@gmail.com",
        subject: "[Payment Alert] Unpaid customers - April 2025",
        message,
      });
      setEmailStatus({ sent: true, message: "Email delivered via EmailJS." });
    } catch (err) {
      setEmailStatus({ sent: false, message: err?.text || err?.message || JSON.stringify(err) });
    }
    setSending(false);
    setStep("email");
  }

  const paid   = results?.customers.filter(c => c.paid)  || [];
  const unpaid = results?.customers.filter(c => !c.paid) || [];

  const btnPrimary = (disabled) => ({
    display: "flex", alignItems: "center", gap: 6, padding: "7px 18px",
    borderRadius: "var(--border-radius-md)", border: "none", fontSize: 13, fontWeight: 500,
    cursor: disabled ? "not-allowed" : "pointer",
    background: disabled ? "var(--color-background-secondary)" : "var(--color-text-primary)",
    color: disabled ? "var(--color-text-tertiary)" : "var(--color-background-primary)",
  });

  const btnSecondary = {
    display: "flex", alignItems: "center", gap: 6, padding: "7px 14px",
    borderRadius: "var(--border-radius-md)", border: "0.5px solid var(--color-border-secondary)",
    background: "transparent", color: "var(--color-text-secondary)", fontSize: 13, cursor: "pointer",
  };

  return (
    <div style={{ fontFamily: "var(--font-sans)", color: "var(--color-text-primary)", padding: "1.5rem 1.5rem 2rem", maxWidth: 680 }}>

      <div style={{ marginBottom: 24 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
          <div style={{ width: 32, height: 32, borderRadius: "var(--border-radius-md)", background: "#E6F1FB", display: "flex", alignItems: "center", justifyContent: "center" }}>
            <i className="ti ti-building-bank" style={{ fontSize: 17, color: "#185FA5" }} aria-hidden="true" />
          </div>
          <h1 style={{ fontSize: 18, fontWeight: 500, margin: 0 }}>Payment reconciliation</h1>
        </div>
        <p style={{ fontSize: 13, color: "var(--color-text-secondary)", margin: 0, paddingLeft: 42 }}>
          Upload your bank statement and customer list to reconcile payments and notify overdue accounts.
        </p>
      </div>

      <StepIndicator current={step} />

      {/* STEP 1: Upload */}
      {step === "upload" && (
        <div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 20 }}>
            {[
              { label: "Customer master list", ref: masterRef, setter: f => { setMasterFile(f.name); parseFile(f, setMasterData); }, icon: "ti-users",         file: masterFile, hint: "Columns: ID, Name, Fee" },
              { label: "Bank statement",       ref: bankRef,   setter: f => { setBankFile(f.name);   parseFile(f, setBankData);   }, icon: "ti-building-bank", file: bankFile,   hint: "Columns: Date, Description, Reference, Amount" },
            ].map(({ label, ref, setter, icon, file, hint }) => (
              <div key={label} onClick={() => ref.current?.click()} style={{
                border: `0.5px dashed ${file ? "#97C459" : "var(--color-border-secondary)"}`,
                borderRadius: "var(--border-radius-lg)", padding: "20px 16px", textAlign: "center", cursor: "pointer",
                background: file ? "#EAF3DE" : "var(--color-background-secondary)", transition: "border-color 0.15s",
              }}>
                <i className={`ti ${icon}`} style={{ fontSize: 24, color: file ? "#3B6D11" : "var(--color-text-tertiary)", display: "block", marginBottom: 8 }} aria-hidden="true" />
                <div style={{ fontSize: 13, fontWeight: 500, marginBottom: 3, color: file ? "#27500A" : "var(--color-text-primary)" }}>{label}</div>
                {file
                  ? <div style={{ fontSize: 12, color: "#3B6D11", display: "flex", alignItems: "center", justifyContent: "center", gap: 4 }}><i className="ti ti-check" style={{ fontSize: 13 }} />{file}</div>
                  : <div style={{ fontSize: 12, color: "var(--color-text-tertiary)" }}>{hint}</div>}
                <input ref={ref} type="file" accept=".xlsx,.csv" style={{ display: "none" }} onChange={e => e.target.files[0] && setter(e.target.files[0])} />
              </div>
            ))}
          </div>
          <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
            <button onClick={useSampleData} style={btnSecondary}>
              <i className="ti ti-database" style={{ fontSize: 15 }} aria-hidden="true" /> Use sample data
            </button>
            <button onClick={runReconciliation} disabled={!masterData || !bankData} style={btnPrimary(!masterData || !bankData)}>
              Run reconciliation <i className="ti ti-arrow-right" style={{ fontSize: 14 }} aria-hidden="true" />
            </button>
          </div>
        </div>
      )}

      {/* STEP 2: Reconcile */}
      {step === "reconcile" && results && (
        <div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 12, marginBottom: 24 }}>
            <StatCard icon="ti-users"        label="Total customers"    value={results.customers.length} />
            <StatCard icon="ti-circle-check" label="Payments matched"   value={paid.length}   sub={`EUR ${paid.reduce((s, c) => s + c.fee, 0)} collected`}    variant="success" />
            <StatCard icon="ti-alert-circle" label="Still unpaid"       value={unpaid.length} sub={`EUR ${unpaid.reduce((s, c) => s + c.fee, 0)} outstanding`} variant="danger" />
          </div>

          <div style={{ background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "var(--border-radius-lg)", overflow: "hidden", marginBottom: 20 }}>
            <div style={{ padding: "10px 16px", borderBottom: "0.5px solid var(--color-border-tertiary)", display: "flex", alignItems: "center", gap: 8 }}>
              <i className="ti ti-list-search" style={{ fontSize: 15, color: "var(--color-text-secondary)" }} aria-hidden="true" />
              <span style={{ fontSize: 13, fontWeight: 500 }}>Match log</span>
              <span style={{ marginLeft: "auto", fontSize: 12, color: "var(--color-text-tertiary)" }}>{bankData.length} bank rows processed</span>
            </div>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13, tableLayout: "fixed" }}>
              <colgroup><col style={{ width: "28%" }} /><col style={{ width: "18%" }} /><col style={{ width: "30%" }} /><col style={{ width: "24%" }} /></colgroup>
              <thead>
                <tr style={{ background: "var(--color-background-secondary)" }}>
                  {["Bank description", "Reference", "Matched to", "Method"].map(h => (
                    <th key={h} style={{ padding: "7px 12px", textAlign: "left", fontWeight: 500, fontSize: 12, color: "var(--color-text-secondary)", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {results.log.map((r, i) => (
                  <tr key={i} style={{ borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                    <td style={{ padding: "8px 12px", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.bank}</td>
                    <td style={{ padding: "8px 12px", color: "var(--color-text-secondary)", fontFamily: "var(--font-mono)", fontSize: 12 }}>{r.ref}</td>
                    <td style={{ padding: "8px 12px", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", color: r.matched ? "var(--color-text-primary)" : "#A32D2D" }}>{r.customer}</td>
                    <td style={{ padding: "8px 12px" }}>
                      {r.method === "reference" && <Badge variant="ref">reference</Badge>}
                      {r.method.includes("name") && <Badge variant="fuzzy">{r.method}</Badge>}
                      {r.method === "—" && <span style={{ color: "var(--color-text-tertiary)", fontSize: 12 }}>—</span>}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {unpaid.length > 0 && (
            <div style={{ background: "var(--color-background-primary)", border: "0.5px solid #F7C1C1", borderRadius: "var(--border-radius-lg)", overflow: "hidden", marginBottom: 24 }}>
              <div style={{ padding: "10px 16px", borderBottom: "0.5px solid #F7C1C1", background: "#FCEBEB", display: "flex", alignItems: "center", gap: 8 }}>
                <i className="ti ti-alert-circle" style={{ fontSize: 15, color: "#A32D2D" }} aria-hidden="true" />
                <span style={{ fontSize: 13, fontWeight: 500, color: "#791F1F" }}>Unpaid customers — will be included in email</span>
              </div>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                <thead>
                  <tr style={{ background: "var(--color-background-secondary)" }}>
                    {["ID", "Name", "Monthly fee"].map(h => (
                      <th key={h} style={{ padding: "7px 12px", textAlign: "left", fontWeight: 500, fontSize: 12, color: "var(--color-text-secondary)", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {unpaid.map(c => (
                    <tr key={c.id} style={{ borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                      <td style={{ padding: "8px 12px", fontFamily: "var(--font-mono)", fontSize: 12, color: "var(--color-text-secondary)" }}>{c.id}</td>
                      <td style={{ padding: "8px 12px" }}>{c.name}</td>
                      <td style={{ padding: "8px 12px", fontWeight: 500 }}>EUR {c.fee}</td>
                    </tr>
                  ))}
                  <tr style={{ background: "#FCEBEB" }}>
                    <td colSpan={2} style={{ padding: "8px 12px", fontWeight: 500, color: "#791F1F" }}>Total outstanding</td>
                    <td style={{ padding: "8px 12px", fontWeight: 500, color: "#791F1F" }}>EUR {unpaid.reduce((s, c) => s + c.fee, 0)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          )}

          <div style={{ display: "flex", gap: 10 }}>
            <button onClick={() => setStep("upload")} style={btnSecondary}>
              <i className="ti ti-arrow-left" style={{ fontSize: 14 }} aria-hidden="true" /> Back
            </button>
            <button onClick={sendEmail} disabled={sending} style={btnPrimary(sending)}>
              <i className="ti ti-mail" style={{ fontSize: 15 }} aria-hidden="true" />
              {sending ? "Sending…" : "Send email to 001raimon@gmail.com"}
            </button>
          </div>
        </div>
      )}

      {/* STEP 3: Email result */}
      {step === "email" && emailStatus && (
        <div>
          <div style={{
            borderRadius: "var(--border-radius-lg)", padding: "20px 24px", marginBottom: 24,
            background: emailStatus.sent ? "#EAF3DE" : "#FCEBEB",
            border: `0.5px solid ${emailStatus.sent ? "#C0DD97" : "#F7C1C1"}`,
          }}>
            <div style={{ display: "flex", gap: 10, alignItems: "center", marginBottom: 8 }}>
              <i className={`ti ${emailStatus.sent ? "ti-circle-check" : "ti-alert-circle"}`} style={{ fontSize: 22, color: emailStatus.sent ? "#27500A" : "#A32D2D" }} aria-hidden="true" />
              <span style={{ fontWeight: 500, fontSize: 15, color: emailStatus.sent ? "#27500A" : "#791F1F" }}>
                {emailStatus.sent ? "Email sent successfully" : "Email failed to send"}
              </span>
            </div>
            <p style={{ fontSize: 13, color: emailStatus.sent ? "#3B6D11" : "#A32D2D", margin: 0, lineHeight: 1.6 }}>{emailStatus.message}</p>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 12, marginBottom: 24 }}>
            <StatCard icon="ti-mail"         label="Sent to" value="001raimon" />
            <StatCard icon="ti-circle-check" label="Paid"    value={paid.length}   sub={`EUR ${paid.reduce((s, c) => s + c.fee, 0)}`}   variant="success" />
            <StatCard icon="ti-alert-circle" label="Unpaid"  value={unpaid.length} sub={`EUR ${unpaid.reduce((s, c) => s + c.fee, 0)}`} variant="danger" />
          </div>

          <button onClick={() => { setStep("upload"); setResults(null); setEmailStatus(null); setMasterData(null); setBankData(null); setMasterFile(null); setBankFile(null); }} style={btnSecondary}>
            <i className="ti ti-refresh" style={{ fontSize: 14 }} aria-hidden="true" /> Start over
          </button>
        </div>
      )}
    </div>
  );
}
