import { useState, useMemo, useCallback } from "react";
import * as XLSX from "sheetjs";

const SHEET_NAME = "Sales by Product Service Detail";

function parseScheduler(wb) {
  const ws = wb.Sheets[SHEET_NAME];
  if (!ws) return { error: `Sheet "${SHEET_NAME}" not found. Sheets: ${wb.SheetNames.join(", ")}` };
  const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: false });
  if (raw.length < 2) return { error: "Sheet appears empty" };

  const customers = {};
  const parseDate = (v) => {
    if (!v) return null;
    if (v instanceof Date) return v;
    const s = String(v).trim().replace(/\/$/, "");
    if (s.length < 8) return null;
    for (const fmt of [/^(\d{4})-(\d{2})-(\d{2})/, /^(\d{2})\/(\d{2})\/(\d{4})/]) {
      const m = s.match(fmt);
      if (m) {
        const [_, a, b, c] = m;
        const d = a.length === 4 ? new Date(+a, +b - 1, +c) : new Date(+c, +a - 1, +b);
        if (!isNaN(d)) return d;
      }
    }
    const d = new Date(s);
    return isNaN(d) ? null : d;
  };
  const toNum = (v) => { const n = parseFloat(v); return isNaN(n) ? null : n; };

  for (let i = 1; i < raw.length; i++) {
    const row = raw[i];
    if (!row) continue;
    const custName = row[3] ? String(row[3]).trim() : null;
    if (!custName || custName === "Customer" || custName === " ") continue;

    if (!customers[custName]) {
      customers[custName] = { name: custName, zone: null, product: null, tank: null, deliveries: [], nextDels: [] };
    }
    const c = customers[custName];
    const zone = row[10] ? String(row[10]).trim() : null;
    if (zone && zone !== "ZONE" && zone !== "nan") c.zone = zone;
    const tank = toNum(row[5]);
    if (tank) c.tank = tank;
    const prod = row[4] ? String(row[4]).trim().toUpperCase() : "";
    if (prod.includes("CHOICE") || prod.includes("FRYER")) c.product = "Fryers Choice";
    else if (prod.includes("CANOLA")) c.product = "Canola Oil";
    const qty = toNum(row[6]);
    const lpd = toNum(row[8]);
    const fillPct = toNum(row[12]);
    const date = parseDate(row[1]);
    const nextDel = parseDate(row[9]);
    if (qty && qty > 0 && date) c.deliveries.push({ date, qty, lpd, fillPct });
    if (nextDel && nextDel > new Date()) c.nextDels.push(nextDel);
  }

  const today = new Date(); today.setHours(0, 0, 0, 0);
  const summary = Object.values(customers).map(c => {
    const dels = c.deliveries.sort((a, b) => a.date - b.date);
    const lastDel = dels.length ? dels[dels.length - 1] : null;
    const lpdVals = dels.map(d => d.lpd).filter(v => v && v > 0);
    const avgLpd = lpdVals.length ? lpdVals.slice(-3).reduce((a, b) => a + b, 0) / Math.min(lpdVals.length, 3) : null;
    const fillVals = dels.map(d => d.fillPct).filter(v => v && v > 0);
    const avgFill = fillVals.length ? fillVals.reduce((a, b) => a + b, 0) / fillVals.length : null;
    const nextDel = c.nextDels.length ? new Date(Math.min(...c.nextDels.map(d => d.getTime()))) : null;
    let status = "No Data", daysUntil = null;
    if (nextDel) {
      daysUntil = Math.round((nextDel - today) / 86400000);
      if (daysUntil < 0) status = "OVERDUE";
      else if (daysUntil <= 7) status = "This Week";
      else if (daysUntil <= 14) status = "Next Week";
      else status = "Upcoming";
    }
    const shortName = c.name.split(" - ").length >= 3 ? c.name.split(" - ").slice(2).join(" - ") : c.name;
    return {
      name: c.name, shortName, zone: c.zone || "", product: c.product || "",
      tank: c.tank, nextDel, daysUntil, status,
      lastDate: lastDel?.date, lastQty: lastDel?.qty,
      avgLpd: avgLpd ? Math.round(avgLpd * 10) / 10 : null,
      avgFill: avgFill ? Math.round(avgFill * 10) / 10 : null,
      numDels: dels.length,
      needsDelivery: status === "OVERDUE" || status === "This Week",
    };
  });
  summary.sort((a, b) => {
    const ord = { OVERDUE: 0, "This Week": 1, "Next Week": 2, Upcoming: 3, "No Data": 4 };
    if (ord[a.status] !== ord[b.status]) return ord[a.status] - ord[b.status];
    return (a.daysUntil ?? 999) - (b.daysUntil ?? 999);
  });
  return { data: summary };
}

const SC = {
  OVERDUE: { bg: "#DC2626", text: "#fff" },
  "This Week": { bg: "#F59E0B", text: "#fff" },
  "Next Week": { bg: "#2563EB", text: "#fff" },
  Upcoming: { bg: "#16A34A", text: "#fff" },
  "No Data": { bg: "#D1D5DB", text: "#555" },
};

const fmtDate = d => d ? d.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" }) : "—";
const fmtNum = n => n != null ? n.toLocaleString() : "—";

export default function App() {
  const [data, setData] = useState(null);
  const [error, setError] = useState(null);
  const [loading, setLoading] = useState(false);
  const [fileName, setFileName] = useState("");
  const [statusFilter, setStatusFilter] = useState("ALL");
  const [zoneFilter, setZoneFilter] = useState("ALL");
  const [productFilter, setProductFilter] = useState("ALL");
  const [search, setSearch] = useState("");
  const [needsOnly, setNeedsOnly] = useState(false);
  const [sortCol, setSortCol] = useState("status");
  const [sortDir, setSortDir] = useState(1);

  const handleFile = useCallback((e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setError(null);
    setFileName(file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "array", cellDates: true });
        const result = parseScheduler(wb);
        if (result.error) {
          setError(result.error);
          setData(null);
        } else {
          setData(result.data);
          setError(null);
        }
      } catch (err) {
        setError("Failed to parse file: " + err.message);
        setData(null);
      }
      setLoading(false);
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const zones = useMemo(() => data ? [...new Set(data.map(d => d.zone).filter(Boolean))].sort() : [], [data]);
  const products = useMemo(() => data ? [...new Set(data.map(d => d.product).filter(Boolean))].sort() : [], [data]);

  const filtered = useMemo(() => {
    if (!data) return [];
    let d = data.filter(r => {
      if (statusFilter !== "ALL" && r.status !== statusFilter) return false;
      if (zoneFilter !== "ALL" && r.zone !== zoneFilter) return false;
      if (productFilter !== "ALL" && r.product !== productFilter) return false;
      if (needsOnly && !r.needsDelivery) return false;
      if (search && !r.name.toLowerCase().includes(search.toLowerCase())) return false;
      return true;
    });
    const sortKey = {
      status: r => ({ OVERDUE: 0, "This Week": 1, "Next Week": 2, Upcoming: 3, "No Data": 4 }[r.status] ?? 5),
      name: r => r.shortName.toLowerCase(),
      zone: r => r.zone || "zzz",
      product: r => r.product || "zzz",
      tank: r => r.tank ?? -1,
      nextDel: r => r.nextDel?.getTime() ?? 9e12,
      daysUntil: r => r.daysUntil ?? 9999,
      avgLpd: r => r.avgLpd ?? -1,
      avgFill: r => r.avgFill ?? -1,
      numDels: r => r.numDels,
    };
    const fn = sortKey[sortCol] || sortKey.status;
    d.sort((a, b) => {
      const av = fn(a), bv = fn(b);
      return (typeof av === "string" ? av.localeCompare(bv) : av - bv) * sortDir;
    });
    return d;
  }, [data, statusFilter, zoneFilter, productFilter, needsOnly, search, sortCol, sortDir]);

  const statusCounts = useMemo(() => {
    if (!data) return {};
    const c = { OVERDUE: 0, "This Week": 0, "Next Week": 0, Upcoming: 0, "No Data": 0 };
    data.forEach(r => c[r.status]++);
    return c;
  }, [data]);

  const toggleSort = (col) => {
    if (sortCol === col) setSortDir(d => d * -1);
    else {
      setSortCol(col);
      setSortDir(1);
    }
  };

  const S = {
    wrap: { fontFamily: "'Outfit', system-ui, sans-serif", background: "#F8F9FB", minHeight: "100vh" },
    hdr: { background: "#fff", borderBottom: "1px solid #E2E8F0", padding: "14px 24px", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 },
    logo: { width: 36, height: 36, borderRadius: 8, background: "#1E3A5F", display: "flex", alignItems: "center", justifyContent: "center", color: "#F59E0B", fontWeight: 700, fontSize: 12, fontFamily: "'JetBrains Mono'" },
    upload: { display: "inline-flex", alignItems: "center", gap: 8, background: "#1E3A5F", color: "#fff", padding: "8px 16px", borderRadius: 8, cursor: "pointer", fontSize: 13, fontWeight: 600 },
    sel: { background: "#fff", border: "1px solid #E2E8F0", borderRadius: 7, padding: "7px 10px", fontSize: 13, color: "#1E293B", cursor: "pointer" },
    input: { flex: "1 1 180px", maxWidth: 260, background: "#fff", border: "1px solid #E2E8F0", borderRadius: 7, padding: "7px 10px", fontSize: 13, outline: "none", color: "#1E293B" },
    th: { padding: "9px 10px", textAlign: "left", fontWeight: 600, fontSize: 11, color: "#64748B", textTransform: "uppercase", letterSpacing: "0.04em", borderBottom: "2px solid #E2E8F0", cursor: "pointer", userSelect: "none", whiteSpace: "nowrap", background: "#FAFBFC" },
    td: { padding: "7px 10px", borderBottom: "1px solid #F1F5F9" },
  };

  return (
    <div style={S.wrap}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        button, select, input { font-family: inherit; }
        table { border-collapse: collapse; }
        tbody tr:hover td { background: #EEF2FF !important; }
      `}</style>

      <div style={S.hdr}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={S.logo}>S&amp;K</div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 700, color: "#1E293B" }}>S&amp;K Oil Sales</div>
            <div style={{ fontSize: 11, color: "#94A3B8", fontWeight: 500 }}>Delivery Dashboard</div>
          </div>
        </div>
        <label style={S.upload}>
          <span>{fileName ? `✓ ${fileName}` : "Upload Scheduler"}</span>
          <input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
        </label>
      </div>

      {!data && !loading && !error && (
        <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "100px 20px", textAlign: "center" }}>
          <div style={{ fontSize: 44, marginBottom: 14 }}>📋</div>
          <div style={{ fontSize: 18, fontWeight: 600, color: "#1E293B", marginBottom: 6 }}>Upload the scheduler Excel file to start</div>
          <div style={{ fontSize: 13, color: "#94A3B8", maxWidth: 380 }}>
            The dashboard parses all delivery data and shows which clients need a delivery.
          </div>
        </div>
      )}

      {loading && <div style={{ padding: "100px 20px", textAlign: "center", color: "#64748B" }}>Parsing...</div>}
      {error && <div style={{ margin: "32px 24px", padding: "14px 18px", background: "#FEF2F2", border: "1px solid #FECACA", borderRadius: 8, color: "#DC2626", fontSize: 13 }}>{error}</div>}

      {data && (
        <div style={{ padding: "16px 24px" }}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 8, marginBottom: 14 }}>
            {["OVERDUE", "This Week", "Next Week", "Upcoming", "No Data"].map(s => {
              const active = statusFilter === s;
              return (
                <button
                  key={s}
                  onClick={() => setStatusFilter(statusFilter === s ? "ALL" : s)}
                  style={{ background: active ? SC[s].bg : "#fff", border: `2px solid ${active ? SC[s].bg : "#E2E8F0"}`, borderRadius: 9, padding: "10px 12px", cursor: "pointer", textAlign: "left", transition: "all 0.15s" }}
                >
                  <div style={{ fontSize: 10, fontWeight: 600, color: active ? "rgba(255,255,255,0.8)" : SC[s].bg, textTransform: "uppercase", letterSpacing: "0.04em", marginBottom: 1 }}>{s}</div>
                  <div style={{ fontSize: 26, fontWeight: 700, color: active ? "#fff" : "#1E293B", fontFamily: "'JetBrains Mono'" }}>{statusCounts[s] || 0}</div>
                </button>
              );
            })}
          </div>

          <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap", alignItems: "center" }}>
            <input value={search} onChange={e => setSearch(e.target.value)} placeholder="Search clients..." style={S.input} />
            <select value={zoneFilter} onChange={e => setZoneFilter(e.target.value)} style={S.sel}>
              <option value="ALL">All Zones</option>
              {zones.map(z => <option key={z} value={z}>Zone {z}</option>)}
            </select>
            <select value={productFilter} onChange={e => setProductFilter(e.target.value)} style={S.sel}>
              <option value="ALL">All Products</option>
              {products.map(p => <option key={p} value={p}>{p}</option>)}
            </select>
            <button
              onClick={() => setNeedsOnly(!needsOnly)}
              style={{ background: needsOnly ? "#DC2626" : "#fff", border: `1px solid ${needsOnly ? "#DC2626" : "#E2E8F0"}`, borderRadius: 7, padding: "7px 12px", fontSize: 13, fontWeight: 600, color: needsOnly ? "#fff" : "#DC2626", cursor: "pointer" }}
            >
              {needsOnly ? "✓ Needs Delivery" : "Needs Delivery"}
            </button>
            {(statusFilter !== "ALL" || zoneFilter !== "ALL" || productFilter !== "ALL" || search || needsOnly) && (
              <button
                onClick={() => {
                  setStatusFilter("ALL");
                  setZoneFilter("ALL");
                  setProductFilter("ALL");
                  setSearch("");
                  setNeedsOnly(false);
                }}
                style={{ background: "transparent", border: "none", color: "#64748B", fontSize: 12, cursor: "pointer", textDecoration: "underline" }}
              >
                Clear all
              </button>
            )}
            <div style={{ marginLeft: "auto", fontSize: 12, color: "#94A3B8" }}>{filtered.length} of {data.length} clients</div>
          </div>

          <div style={{ background: "#fff", borderRadius: 10, border: "1px solid #E2E8F0", overflow: "hidden" }}>
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", fontSize: 13 }}>
                <thead>
                  <tr>
                    {[
                      { key: "status", label: "Status", w: 95 },
                      { key: "name", label: "Client", w: 190 },
                      { key: "zone", label: "Zone", w: 55 },
                      { key: "product", label: "Product", w: 105 },
                      { key: "tank", label: "Tank", w: 75 },
                      { key: "nextDel", label: "Next Delivery", w: 115 },
                      { key: "daysUntil", label: "Days", w: 50 },
                      { key: "avgLpd", label: "Lbs/Day", w: 70 },
                      { key: "avgFill", label: "Fill %", w: 80 },
                      { key: "numDels", label: "#", w: 40 },
                    ].map(col => (
                      <th key={col.key} onClick={() => toggleSort(col.key)} style={{ ...S.th, minWidth: col.w }}>
                        {col.label} {sortCol === col.key ? (sortDir === 1 ? "↑" : "↓") : ""}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((r, i) => (
                    <tr key={i}>
                      <td style={S.td}>
                        <span style={{ display: "inline-block", padding: "2px 9px", borderRadius: 20, fontSize: 10, fontWeight: 700, background: SC[r.status].bg, color: SC[r.status].text }}>{r.status}</span>
                      </td>
                      <td style={{ ...S.td, fontWeight: 600, color: "#1E293B", maxWidth: 220, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={r.name}>{r.shortName}</td>
                      <td style={{ ...S.td, textAlign: "center" }}>
                        {r.zone ? <span style={{ background: "#F1F5F9", padding: "2px 6px", borderRadius: 4, fontFamily: "'JetBrains Mono'", fontSize: 11, fontWeight: 500 }}>{r.zone}</span> : "—"}
                      </td>
                      <td style={{ ...S.td, color: r.product === "Fryers Choice" ? "#D97706" : r.product === "Canola Oil" ? "#2563EB" : "#94A3B8", fontWeight: 500, fontSize: 12 }}>{r.product || "—"}</td>
                      <td style={{ ...S.td, fontFamily: "'JetBrains Mono'", fontSize: 12, textAlign: "right" }}>{r.tank ? fmtNum(r.tank) : "—"}</td>
                      <td style={{ ...S.td, fontWeight: 600, color: r.status === "OVERDUE" ? "#DC2626" : "#1E293B" }}>{fmtDate(r.nextDel)}</td>
                      <td style={{ ...S.td, textAlign: "center", fontFamily: "'JetBrains Mono'", fontSize: 12, fontWeight: 600, color: r.daysUntil != null ? (r.daysUntil < 0 ? "#DC2626" : r.daysUntil <= 7 ? "#D97706" : "#1E293B") : "#94A3B8" }}>
                        {r.daysUntil != null ? r.daysUntil : "—"}
                      </td>
                      <td style={{ ...S.td, fontFamily: "'JetBrains Mono'", fontSize: 12, textAlign: "right" }}>{r.avgLpd ?? "—"}</td>
                      <td style={S.td}>
                        {r.avgFill != null ? (
                          <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                            <div style={{ width: 36, height: 5, background: "#F1F5F9", borderRadius: 3, overflow: "hidden" }}>
                              <div style={{ width: `${Math.min(r.avgFill, 100)}%`, height: "100%", borderRadius: 3, background: r.avgFill >= 90 ? "#16A34A" : r.avgFill >= 70 ? "#F59E0B" : "#DC2626" }} />
                            </div>
                            <span style={{ fontFamily: "'JetBrains Mono'", fontSize: 11, color: "#64748B" }}>{r.avgFill}%</span>
                          </div>
                        ) : "—"}
                      </td>
                      <td style={{ ...S.td, fontFamily: "'JetBrains Mono'", fontSize: 12, textAlign: "center", color: "#64748B" }}>{r.numDels}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          <div style={{ marginTop: 14, fontSize: 11, color: "#94A3B8", display: "flex", justifyContent: "space-between" }}>
            <span>Upload a new file anytime to refresh</span>
            <span>Built by Del Llano Farms</span>
          </div>
        </div>
      )}
    </div>
  );
}
