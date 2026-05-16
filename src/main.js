const { useEffect, useMemo, useRef, useState } = React;

const PASSWORD = "A";
const EMPTY_DB = { version: 1, updatedAt: null, transactions: [], tagRules: {} };
const STORAGE_KEY = "paytm-spend-dashboard-v1";
const AUTH_KEY = "paytm-spend-dashboard-auth";

const fmtMoney = new Intl.NumberFormat("en-IN", {
  style: "currency",
  currency: "INR",
  maximumFractionDigits: 0,
});
const fmtExactMoney = new Intl.NumberFormat("en-IN", {
  style: "currency",
  currency: "INR",
  maximumFractionDigits: 2,
});
const fmtDate = new Intl.DateTimeFormat("en-IN", { day: "2-digit", month: "short", year: "numeric" });

function cyrb53(str, seed = 0) {
  let h1 = 0xdeadbeef ^ seed;
  let h2 = 0x41c6ce57 ^ seed;
  for (let i = 0, ch; i < str.length; i += 1) {
    ch = str.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}

function stripTag(value) {
  const text = String(value || "").replace(/^#+\s*/, "").trim();
  return text || "Untagged";
}

function normalizeAmount(value) {
  if (value === null || value === undefined || value === "") return 0;
  return Number(String(value).replace(/,/g, "").trim()) || 0;
}

function excelSerialToDate(serial) {
  const utcDays = Math.floor(serial - 25569);
  const utcValue = utcDays * 86400;
  const dateInfo = new Date(utcValue * 1000);
  return dateInfo.toISOString().slice(0, 10);
}

function normalizeDate(value) {
  if (!value) return "";
  if (typeof value === "number") return excelSerialToDate(value);
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  const text = String(value).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(text)) return text.slice(0, 10);
  const match = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (match) {
    const [, dd, mm, yyyy] = match;
    return `${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}`;
  }
  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? "" : parsed.toISOString().slice(0, 10);
}

function normalizeTime(value) {
  if (!value) return "";
  if (typeof value === "number") {
    const seconds = Math.round(value * 86400);
    const hh = String(Math.floor(seconds / 3600)).padStart(2, "0");
    const mm = String(Math.floor((seconds % 3600) / 60)).padStart(2, "0");
    const ss = String(seconds % 60).padStart(2, "0");
    return `${hh}:${mm}:${ss}`;
  }
  return String(value).trim();
}

function makeTransactionId(txn) {
  if (txn.ref) return `ref_${txn.ref}`;
  if (txn.order) return `order_${txn.order}`;
  return `tx_${cyrb53([txn.d, txn.tm, txn.desc, txn.party, txn.acct, txn.amt].join("|").toLowerCase())}`;
}

function compactTxn(txn) {
  const clean = {
    id: txn.id,
    d: txn.d,
    tm: txn.tm || "",
    desc: txn.desc || "",
    party: txn.party || "",
    acct: txn.acct || "",
    amt: Math.round(Number(txn.amt || 0) * 100) / 100,
    tag: stripTag(txn.tag),
  };
  ["ref", "order", "remarks", "comment"].forEach((key) => {
    if (txn[key]) clean[key] = String(txn[key]).trim();
  });
  return clean;
}

function compactDb(db) {
  const seen = new Map();
  for (const raw of db.transactions || []) {
    const tx = compactTxn(raw);
    if (!tx.id) tx.id = makeTransactionId(tx);
    seen.set(tx.id, { ...seen.get(tx.id), ...tx });
  }
  return {
    version: 1,
    updatedAt: new Date().toISOString(),
    transactions: [...seen.values()].sort((a, b) => `${b.d} ${b.tm}`.localeCompare(`${a.d} ${a.tm}`)),
    tagRules: db.tagRules || {},
  };
}

function parsePaytmWorkbook(workbook) {
  const sheetName = workbook.Sheets["Passbook Payment History"]
    ? "Passbook Payment History"
    : workbook.SheetNames[1] || workbook.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });
  return rows
    .map((row) => {
      const tx = {
        d: normalizeDate(row.Date),
        tm: normalizeTime(row.Time),
        desc: String(row["Transaction Details"] || "").trim(),
        party: String(row["Other Transaction Details (UPI ID or A/c No)"] || "").trim(),
        acct: String(row["Your Account"] || "").trim(),
        amt: normalizeAmount(row.Amount),
        ref: String(row["UPI Ref No."] || "").trim(),
        order: String(row["Order ID"] || "").trim(),
        remarks: String(row.Remarks || "").trim(),
        tag: stripTag(row.Tags),
        comment: String(row.Comment || "").trim(),
      };
      tx.id = makeTransactionId(tx);
      return compactTxn(tx);
    })
    .filter((tx) => tx.d && tx.desc && tx.amt !== 0);
}

async function loadInitialDb() {
  try {
    const cloud = await fetch("/api/jsonbin");
    if (cloud.ok) {
      const payload = await cloud.json();
      if (payload?.transactions?.length) return { db: compactDb(payload), source: "JSONBin" };
    }
  } catch {}

  const cached = localStorage.getItem(STORAGE_KEY);
  if (cached) return { db: compactDb(JSON.parse(cached)), source: "This browser" };

  const seed = await fetch("/seed-transactions.json").then((res) => res.json());
  return { db: compactDb(seed), source: "Seed statement" };
}

async function saveDb(db) {
  const compact = compactDb(db);
  localStorage.setItem(STORAGE_KEY, JSON.stringify(compact));
  let cloudSaved = false;
  try {
    const res = await fetch("/api/jsonbin", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(compact),
    });
    cloudSaved = res.ok;
  } catch {}
  return { db: compact, cloudSaved };
}

function uniqueTags(transactions) {
  return [...new Set(transactions.map((tx) => tx.tag || "Untagged"))].sort((a, b) => a.localeCompare(b));
}

function getRange(transactions) {
  if (!transactions.length) return { start: "", end: "" };
  const sorted = transactions.map((tx) => tx.d).sort();
  return { start: sorted[0], end: sorted[sorted.length - 1] };
}

function groupSum(rows, keyFn) {
  const map = new Map();
  for (const tx of rows) {
    const key = keyFn(tx);
    const current = map.get(key) || { key, spent: 0, income: 0, count: 0 };
    if (tx.amt < 0) current.spent += Math.abs(tx.amt);
    else current.income += tx.amt;
    current.count += 1;
    map.set(key, current);
  }
  return [...map.values()];
}

function useFiltered(transactions, filters) {
  return useMemo(() => {
    const q = filters.q.trim().toLowerCase();
    return transactions.filter((tx) => {
      if (filters.from && tx.d < filters.from) return false;
      if (filters.to && tx.d > filters.to) return false;
      if (filters.tag !== "All" && tx.tag !== filters.tag) return false;
      if (filters.account !== "All" && tx.acct !== filters.account) return false;
      if (q && ![tx.desc, tx.party, tx.acct, tx.tag, tx.remarks, tx.comment].join(" ").toLowerCase().includes(q)) {
        return false;
      }
      return true;
    });
  }, [transactions, filters]);
}

function StatCard({ label, value, sub }) {
  return (
    <div className="stat-card">
      <span>{label}</span>
      <strong>{value}</strong>
      <small>{sub}</small>
    </div>
  );
}

function BarChart({ rows, labelKey = "key", valueKey = "spent", color = "var(--mint)" }) {
  const max = Math.max(...rows.map((row) => row[valueKey]), 1);
  return (
    <div className="bar-chart">
      {rows.slice(0, 10).map((row) => (
        <div className="bar-row" key={row[labelKey]}>
          <span title={row[labelKey]}>{row[labelKey]}</span>
          <div className="bar-track">
            <i style={{ width: `${Math.max(3, (row[valueKey] / max) * 100)}%`, background: color }} />
          </div>
          <b>{fmtMoney.format(row[valueKey])}</b>
        </div>
      ))}
    </div>
  );
}

function Donut({ rows }) {
  const total = rows.reduce((sum, row) => sum + row.spent, 0) || 1;
  let offset = 25;
  const palette = ["#5eead4", "#f59e0b", "#a78bfa", "#fb7185", "#60a5fa", "#84cc16", "#f472b6"];
  const circles = rows.slice(0, 7).map((row, index) => {
    const dash = (row.spent / total) * 75;
    const circle = <circle key={row.key} cx="50" cy="50" r="38" stroke={palette[index % palette.length]} strokeDasharray={`${dash} ${100 - dash}`} strokeDashoffset={offset} />;
    offset -= dash;
    return circle;
  });
  return (
    <div className="donut-wrap">
      <svg className="donut" viewBox="0 0 100 100">
        <circle cx="50" cy="50" r="38" className="donut-bg" />
        {circles}
      </svg>
      <div className="legend">
        {rows.slice(0, 7).map((row, index) => (
          <span key={row.key}>
            <i style={{ background: palette[index % palette.length] }} />
            {row.key}
          </span>
        ))}
      </div>
    </div>
  );
}

function UploadPanel({ onUpload }) {
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState("");

  async function handleFile(event) {
    const file = event.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setMessage("Reading workbook...");
    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array" });
      const incoming = parsePaytmWorkbook(workbook);
      const result = await onUpload(incoming);
      setMessage(`${result.added} added, ${result.updated} updated, ${result.skipped} duplicates skipped.`);
    } catch (error) {
      setMessage(`Import failed: ${error.message}`);
    } finally {
      setBusy(false);
      event.target.value = "";
    }
  }

  return (
    <section className="panel upload-panel">
      <div>
        <p className="eyebrow">Upload</p>
        <h2>Import a Paytm Excel statement</h2>
        <p>Overlapping files are safe. Each payment gets a stable ID from UPI ref, order ID, or transaction fingerprint.</p>
      </div>
      <label className={`upload-button ${busy ? "is-busy" : ""}`}>
        <input type="file" accept=".xlsx,.xls" onChange={handleFile} disabled={busy} />
        <span>{busy ? "Processing..." : "Choose Excel file"}</span>
      </label>
      {message && <p className="import-message">{message}</p>}
    </section>
  );
}

function TransactionEditor({ rows, tags, onTag, onComment }) {
  const [newTag, setNewTag] = useState("");
  const recent = rows.slice(0, 80);
  return (
    <section className="panel editor-panel">
      <div className="panel-head">
        <div>
          <p className="eyebrow">Clean up</p>
          <h2>Transactions and tags</h2>
        </div>
        <div className="new-tag">
          <input value={newTag} onChange={(e) => setNewTag(e.target.value)} placeholder="Create tag" />
          <button onClick={() => setNewTag("")}>Clear</button>
        </div>
      </div>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Date</th>
              <th>Payment</th>
              <th>Amount</th>
              <th>Tag</th>
              <th>Comment</th>
            </tr>
          </thead>
          <tbody>
            {recent.map((tx) => (
              <tr key={tx.id}>
                <td>{fmtDate.format(new Date(`${tx.d}T00:00:00`))}</td>
                <td>
                  <strong>{tx.desc}</strong>
                  <small>{tx.party || tx.acct}</small>
                </td>
                <td className={tx.amt < 0 ? "negative" : "positive"}>{fmtExactMoney.format(tx.amt)}</td>
                <td>
                  <select value={tx.tag} onChange={(e) => onTag(tx.id, e.target.value)}>
                    {[...new Set([tx.tag, ...tags, newTag.trim()].filter(Boolean))].map((tag) => (
                      <option key={tag} value={tag}>{tag}</option>
                    ))}
                  </select>
                </td>
                <td>
                  <input value={tx.comment || ""} onChange={(e) => onComment(tx.id, e.target.value)} placeholder="Note" />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function PasswordGate({ onUnlock }) {
  const [value, setValue] = useState("");
  const [bad, setBad] = useState(false);
  return (
    <main className="login-shell">
      <form
        className="login-card"
        onSubmit={(e) => {
          e.preventDefault();
          if (value === PASSWORD) {
            localStorage.setItem(AUTH_KEY, "1");
            onUnlock();
          } else {
            setBad(true);
          }
        }}
      >
        <p className="eyebrow">Private dashboard</p>
        <h1>Spend intelligence</h1>
        <p>Enter the dashboard password.</p>
        <input autoFocus type="password" value={value} onChange={(e) => setValue(e.target.value)} placeholder="Password" />
        {bad && <small className="error">Wrong password.</small>}
        <button>Unlock</button>
      </form>
    </main>
  );
}

function App() {
  const [unlocked, setUnlocked] = useState(localStorage.getItem(AUTH_KEY) === "1");
  const [db, setDb] = useState(EMPTY_DB);
  const [source, setSource] = useState("Loading");
  const [saveState, setSaveState] = useState("Ready");
  const saveTimer = useRef(null);
  const range = getRange(db.transactions);
  const [filters, setFilters] = useState({ from: "", to: "", tag: "All", account: "All", q: "" });

  useEffect(() => {
    if (!unlocked) return;
    loadInitialDb()
      .then(({ db: loaded, source: loadedSource }) => {
        setDb(loaded);
        setSource(loadedSource);
        setFilters((current) => ({ ...current, from: getRange(loaded.transactions).start, to: getRange(loaded.transactions).end }));
      })
      .catch((error) => setSource(`Load failed: ${error.message}`));
  }, [unlocked]);

  const filtered = useFiltered(db.transactions, filters);
  const tags = uniqueTags(db.transactions);
  const accounts = [...new Set(db.transactions.map((tx) => tx.acct).filter(Boolean))].sort();
  const expenses = filtered.filter((tx) => tx.amt < 0);
  const income = filtered.filter((tx) => tx.amt > 0);
  const totalSpent = expenses.reduce((sum, tx) => sum + Math.abs(tx.amt), 0);
  const totalIncome = income.reduce((sum, tx) => sum + tx.amt, 0);
  const categoryRows = groupSum(expenses, (tx) => tx.tag).sort((a, b) => b.spent - a.spent);
  const accountRows = groupSum(expenses, (tx) => tx.acct || "Unknown account").sort((a, b) => b.spent - a.spent);
  const monthRows = groupSum(expenses, (tx) => tx.d.slice(0, 7)).sort((a, b) => a.key.localeCompare(b.key));
  const avgPayment = expenses.length ? totalSpent / expenses.length : 0;
  const jsonSize = new Blob([JSON.stringify(compactDb(db))]).size;

  async function persist(next) {
    setSaveState("Saving...");
    const result = await saveDb(next);
    setDb(result.db);
    setSaveState(result.cloudSaved ? "Saved to JSONBin" : "Saved in browser");
  }

  async function handleUpload(incoming) {
    const current = new Map(db.transactions.map((tx) => [tx.id, tx]));
    let added = 0;
    let updated = 0;
    let skipped = 0;
    for (const tx of incoming) {
      const existing = current.get(tx.id);
      if (!existing) {
        current.set(tx.id, tx);
        added += 1;
      } else {
        const merged = { ...tx, tag: existing.tag || tx.tag, comment: existing.comment || tx.comment };
        if (JSON.stringify(merged) !== JSON.stringify(existing)) updated += 1;
        else skipped += 1;
        current.set(tx.id, merged);
      }
    }
    await persist({ ...db, transactions: [...current.values()] });
    return { added, updated, skipped };
  }

  function updateTxn(id, patch) {
    const next = { ...db, transactions: db.transactions.map((tx) => (tx.id === id ? { ...tx, ...patch } : tx)) };
    setDb(next);
    window.clearTimeout(saveTimer.current);
    saveTimer.current = window.setTimeout(() => persist(next), 450);
  }

  if (!unlocked) return <PasswordGate onUnlock={() => setUnlocked(true)} />;

  return (
    <main className="app-shell">
      <header className="hero">
        <nav>
          <strong>Paytm Spend Analytics</strong>
          <span>{saveState}</span>
        </nav>
        <div className="hero-grid">
          <div>
            <p className="eyebrow">Dark finance cockpit</p>
            <h1>Your payments, decoded.</h1>
            <p>Import Paytm UPI statements, fix tags, and watch spend patterns without storing bulky raw workbook data.</p>
          </div>
          <div className="sync-card">
            <span>Data source</span>
            <strong>{source}</strong>
            <small>{db.transactions.length.toLocaleString("en-IN")} transactions · {(jsonSize / 1024).toFixed(1)} KB compact JSON</small>
          </div>
        </div>
      </header>

      <section className="filters">
        <label>From<input type="date" value={filters.from} min={range.start} max={range.end} onChange={(e) => setFilters({ ...filters, from: e.target.value })} /></label>
        <label>To<input type="date" value={filters.to} min={range.start} max={range.end} onChange={(e) => setFilters({ ...filters, to: e.target.value })} /></label>
        <label>Tag<select value={filters.tag} onChange={(e) => setFilters({ ...filters, tag: e.target.value })}><option>All</option>{tags.map((tag) => <option key={tag}>{tag}</option>)}</select></label>
        <label>Account<select value={filters.account} onChange={(e) => setFilters({ ...filters, account: e.target.value })}><option>All</option>{accounts.map((acct) => <option key={acct}>{acct}</option>)}</select></label>
        <label className="search">Search<input value={filters.q} onChange={(e) => setFilters({ ...filters, q: e.target.value })} placeholder="Payee, UPI, note" /></label>
      </section>

      <section className="stats-grid">
        <StatCard label="Spent" value={fmtMoney.format(totalSpent)} sub={`${expenses.length} outgoing payments`} />
        <StatCard label="Received" value={fmtMoney.format(totalIncome)} sub={`${income.length} incoming payments`} />
        <StatCard label="Average payment" value={fmtMoney.format(avgPayment)} sub="For selected outgoing spends" />
        <StatCard label="Top tag" value={categoryRows[0]?.key || "None"} sub={categoryRows[0] ? fmtMoney.format(categoryRows[0].spent) : "No spends"} />
      </section>

      <section className="analytics-grid">
        <div className="panel wide">
          <div className="panel-head">
            <div>
              <p className="eyebrow">Trend</p>
              <h2>Monthly spend</h2>
            </div>
          </div>
          <BarChart rows={monthRows} color="linear-gradient(90deg, #5eead4, #38bdf8)" />
        </div>
        <div className="panel">
          <p className="eyebrow">Mix</p>
          <h2>Category split</h2>
          <Donut rows={categoryRows} />
        </div>
        <div className="panel">
          <p className="eyebrow">Where</p>
          <h2>Top tags</h2>
          <BarChart rows={categoryRows} color="#a78bfa" />
        </div>
        <div className="panel">
          <p className="eyebrow">Accounts</p>
          <h2>Payment sources</h2>
          <BarChart rows={accountRows} color="#f59e0b" />
        </div>
      </section>

      <UploadPanel onUpload={handleUpload} />
      <TransactionEditor
        rows={filtered}
        tags={tags}
        onTag={(id, tag) => updateTxn(id, { tag })}
        onComment={(id, comment) => updateTxn(id, { comment })}
      />
    </main>
  );
}

ReactDOM.createRoot(document.getElementById("root")).render(<App />);
