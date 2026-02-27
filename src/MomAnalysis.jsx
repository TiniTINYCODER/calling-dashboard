import { useState, useCallback, useMemo, useEffect } from "react";
import { useNavigate } from "react-router-dom";
import * as XLSX from "xlsx";

const fmt = (v, type) => {
    if (v === null || v === undefined || v === "") return "—";
    const n = Number(v);
    if (isNaN(n)) return typeof v === "string" ? v : "—";
    if (type === "%") return n.toFixed(1) + "%";
    if (type === "₹") {
        if (n >= 1e7) return "₹" + (n / 1e7).toFixed(2) + "Cr";
        if (n >= 1e5) return "₹" + (n / 1e5).toFixed(1) + "L";
        return "₹" + n.toLocaleString("en-IN");
    }
    if (n >= 1e5) return (n / 1e5).toFixed(1) + "L";
    return n.toLocaleString("en-IN");
};

const MONTH_ORDER = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const METRICS = [
    { key: "totalData", label: "Data Count", icon: "🗂️", color: "#6366F1", type: "" },
    { key: "connected", label: "Connected", icon: "📲", color: "#0EA5E9", type: "" },
    { key: "connectPct", label: "Connect %", icon: "🔗", color: "#10B981", type: "%" },
    { key: "orders", label: "Orders", icon: "🛒", color: "#F59E0B", type: "" },
    { key: "convPct", label: "Conv %", icon: "📈", color: "#EF4444", type: "%" },
    { key: "revenue", label: "Revenue", icon: "💰", color: "#8B5CF6", type: "₹" },
];

function MiniBar({ value, max, color, height = 6 }) {
    const pct = max > 0 ? Math.min((value / max) * 100, 100) : 0;
    return (
        <div style={{ height, background: "#1E293B", borderRadius: height, overflow: "hidden", width: "100%" }}>
            <div style={{ height: "100%", width: `${pct}%`, background: color, borderRadius: height, transition: "width 0.8s cubic-bezier(.4,0,.2,1)" }} />
        </div>
    );
}

function TrendArrow({ current, previous }) {
    if (previous === 0 || previous === undefined || previous === null) return null;
    const change = ((current - previous) / previous) * 100;
    const up = change >= 0;
    return (
        <span style={{
            fontSize: 11, fontWeight: 700,
            color: up ? "#22C55E" : "#EF4444",
            display: "inline-flex", alignItems: "center", gap: 2,
            padding: "2px 8px", borderRadius: 6,
            background: up ? "rgba(34,197,94,0.12)" : "rgba(239,68,68,0.12)",
        }}>
            {up ? "↑" : "↓"} {Math.abs(change).toFixed(1)}%
        </span>
    );
}

export default function MomAnalysis() {
    const navigate = useNavigate();
    const [data, setData] = useState(null);
    const [dragging, setDragging] = useState(false);
    const [activeMetric, setActiveMetric] = useState("connectPct");
    const [selectedMonths, setSelectedMonths] = useState([]);

    const processFile = useCallback((file) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const wb = XLSX.read(e.target.result, { type: "binary" });
                const ws = wb.Sheets[wb.SheetNames[0]];
                const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
                let headerIdx = -1;
                for (let i = 0; i < raw.length; i++) {
                    const row = raw[i].map(c => String(c).trim());
                    if (row.includes("Month") || row.includes("Segment") || row.includes("Data count")) {
                        headerIdx = i; break;
                    }
                }
                if (headerIdx === -1) { alert("Could not find data headers."); return; }
                const headers = raw[headerIdx].map(c => String(c).trim());
                const rows = [];
                for (let i = headerIdx + 1; i < raw.length; i++) {
                    const row = raw[i];
                    if (!row || row.every(c => c === "")) continue;
                    const obj = {};
                    headers.forEach((h, j) => { obj[h] = row[j]; });
                    if (String(obj["Month"] || "").trim()) rows.push(obj);
                }
                if (rows.length === 0) { alert("No rows found with a 'Month' column value."); return; }
                setData({ headers, rows });
            } catch (err) { alert("Error: " + err.message); }
        };
        reader.readAsBinaryString(file);
    }, []);

    const handleDrop = useCallback((e) => {
        e.preventDefault(); setDragging(false);
        const f = e.dataTransfer.files[0]; if (f) processFile(f);
    }, [processFile]);

    const handleFile = useCallback((e) => {
        const f = e.target.files[0]; if (f) processFile(f);
    }, [processFile]);

    const monthData = useMemo(() => {
        if (!data) return [];
        const map = {};
        data.rows.forEach(r => {
            const month = String(r["Month"] || "").trim();
            if (!month) return;
            if (!map[month]) map[month] = [];
            map[month].push(r);
        });
        const result = Object.entries(map).map(([month, rows]) => {
            const sum = k => rows.reduce((a, r) => a + (Number(r[k]) || 0), 0);
            const totalData = sum("Data count");
            const connected = sum("Connected");
            const orders = sum("Order count");
            const revenue = sum("Order value");
            return {
                month,
                totalData,
                connected,
                connectPct: totalData ? (connected / totalData) * 100 : 0,
                orders,
                convPct: connected ? (orders / connected) * 100 : 0,
                revenue,
                aov: orders ? revenue / orders : 0,
            };
        });
        return result;
    }, [data]);

    // Auto-select last 2 months when data loads
    useEffect(() => {
        if (monthData.length >= 2) {
            setSelectedMonths(monthData.slice(-2).map(m => m.month));
        } else if (monthData.length > 0) {
            setSelectedMonths(monthData.map(m => m.month));
        }
    }, [monthData]);

    const toggleMonth = (month) => {
        setSelectedMonths(prev =>
            prev.includes(month)
                ? prev.filter(m => m !== month)
                : [...prev, month]
        );
    };

    const selectAll = () => setSelectedMonths(monthData.map(m => m.month));
    const selectNone = () => setSelectedMonths([]);

    // Filtered data preserving original order
    const filteredData = useMemo(() =>
        monthData.filter(m => selectedMonths.includes(m.month)),
        [monthData, selectedMonths]);

    const metricInfo = METRICS.find(m => m.key === activeMetric) || METRICS[0];
    const chartMax = Math.max(...filteredData.map(m => m[activeMetric] || 0), 1);

    return (
        <div style={{ minHeight: "100vh", background: "#0F172A", fontFamily: "'Inter','Segoe UI',sans-serif", color: "#F1F5F9" }}>
            <style>{`
                @keyframes fadeUp { from{opacity:0;transform:translateY(14px)} to{opacity:1;transform:translateY(0)} }
                @keyframes scaleIn { from{opacity:0;transform:scale(0.97)} to{opacity:1;transform:scale(1)} }
                .mom-card { transition: all 0.25s; }
                .mom-card:hover { transform: translateY(-3px); box-shadow: 0 12px 40px rgba(0,0,0,0.3) !important; }
                .mtab { transition: all 0.15s; cursor: pointer; border: none; font-family: inherit; }
                .mtab:hover { background: rgba(99,102,241,0.15) !important; color: #A5B4FC !important; }
                .uhover:hover { border-color: #6366F1 !important; background: rgba(99,102,241,0.08) !important; }
                ::-webkit-scrollbar{width:5px;height:5px}
                ::-webkit-scrollbar-track{background:#1E293B}
                ::-webkit-scrollbar-thumb{background:#475569;border-radius:4px}
            `}</style>

            {/* HEADER */}
            <div style={{ background: "rgba(15,23,42,0.95)", borderBottom: "1px solid #1E293B", padding: "14px 32px", display: "flex", alignItems: "center", justifyContent: "space-between", backdropFilter: "blur(12px)" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
                    <button onClick={() => navigate("/")} style={{ padding: "7px 16px", borderRadius: 8, border: "1px solid #334155", background: "transparent", color: "#94A3B8", fontSize: 12, fontFamily: "inherit", cursor: "pointer", fontWeight: 500, transition: "all 0.2s" }}>← Home</button>
                    <div style={{ width: 42, height: 42, borderRadius: 11, background: "linear-gradient(135deg,#0EA5E9,#06B6D4)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, boxShadow: "0 4px 14px rgba(14,165,233,0.3)" }}>📅</div>
                    <div>
                        <div style={{ fontWeight: 800, fontSize: 17, color: "#F1F5F9", letterSpacing: "-0.02em" }}>Month on Month Analysis</div>
                        <div style={{ fontSize: 12, color: "#64748B", marginTop: 1 }}>{data ? `${data.rows.length} records · ${monthData.length} months` : "Upload your Excel file to begin"}</div>
                    </div>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                    {data && <button onClick={() => setData(null)} style={{ padding: "7px 16px", borderRadius: 8, border: "1px solid #334155", background: "transparent", color: "#94A3B8", fontSize: 12, fontFamily: "inherit", cursor: "pointer", fontWeight: 500 }}>↑ New File</button>}
                    <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "6px 14px", background: "rgba(34,197,94,0.1)", border: "1px solid rgba(34,197,94,0.3)", borderRadius: 20 }}>
                        <div style={{ width: 7, height: 7, borderRadius: "50%", background: "#22C55E", boxShadow: "0 0 6px #22C55E" }} />
                        <span style={{ fontSize: 11, color: "#22C55E", fontWeight: 600 }}>LIVE</span>
                    </div>
                </div>
            </div>

            <div style={{ padding: "28px 32px" }}>
                {!data ? (
                    /* UPLOAD ZONE */
                    <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", minHeight: "65vh", animation: "fadeUp 0.5s ease" }}>
                        <div className="uhover"
                            onDragOver={e => { e.preventDefault(); setDragging(true); }}
                            onDragLeave={() => setDragging(false)}
                            onDrop={handleDrop}
                            onClick={() => document.getElementById("mom-fi").click()}
                            style={{ border: `2px dashed ${dragging ? "#6366F1" : "#334155"}`, borderRadius: 20, padding: "60px 80px", textAlign: "center", cursor: "pointer", background: dragging ? "rgba(99,102,241,0.08)" : "rgba(30,41,59,0.5)", boxShadow: "0 4px 24px rgba(0,0,0,0.2)", transition: "all 0.25s", maxWidth: 460, backdropFilter: "blur(12px)" }}>
                            <div style={{ fontSize: 54, marginBottom: 16 }}>📅</div>
                            <div style={{ fontWeight: 700, fontSize: 20, color: "#F1F5F9", marginBottom: 8 }}>Drop your Excel file here</div>
                            <div style={{ fontSize: 13, color: "#64748B", lineHeight: 1.7, marginBottom: 26 }}>Supports .xls and .xlsx<br />Must contain a <strong style={{ color: "#A5B4FC" }}>Month</strong> column</div>
                            <div style={{ display: "inline-flex", alignItems: "center", gap: 8, padding: "11px 30px", background: "linear-gradient(135deg,#0EA5E9,#06B6D4)", borderRadius: 10, fontSize: 13, fontWeight: 600, color: "#fff", boxShadow: "0 4px 14px rgba(14,165,233,0.3)" }}>📂 Browse Files</div>
                            <input id="mom-fi" type="file" accept=".xls,.xlsx" onChange={handleFile} style={{ display: "none" }} />
                        </div>
                        <div style={{ marginTop: 36, fontSize: 12, textAlign: "center" }}>
                            <div style={{ marginBottom: 10, fontWeight: 600, color: "#64748B" }}>Expected columns</div>
                            {["Month", "Segment", "Data count", "Connected", "Order count", "Order value"].map(c => (
                                <span key={c} style={{ display: "inline-block", margin: "3px", padding: "4px 10px", background: "#1E293B", borderRadius: 6, fontSize: 11, color: "#94A3B8", border: "1px solid #334155" }}>{c}</span>
                            ))}
                        </div>
                    </div>
                ) : (
                    <div style={{ animation: "scaleIn 0.4s ease" }}>

                        {/* MONTH SELECTION */}
                        <div style={{ background: "rgba(30,41,59,0.6)", border: "1px solid #1E293B", borderRadius: 16, padding: "18px 24px", marginBottom: 22, backdropFilter: "blur(8px)" }}>
                            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
                                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                    <span style={{ fontSize: 14, fontWeight: 700, color: "#F1F5F9" }}>Select Months to Compare</span>
                                    <span style={{ fontSize: 11, color: "#64748B", fontWeight: 500 }}>{selectedMonths.length} of {monthData.length} selected</span>
                                </div>
                                <div style={{ display: "flex", gap: 6 }}>
                                    <button onClick={selectAll} className="mtab" style={{ padding: "5px 14px", borderRadius: 6, background: selectedMonths.length === monthData.length ? "rgba(14,165,233,0.2)" : "#1E293B", color: selectedMonths.length === monthData.length ? "#38BDF8" : "#64748B", fontSize: 11, fontWeight: 600 }}>All</button>
                                    <button onClick={selectNone} className="mtab" style={{ padding: "5px 14px", borderRadius: 6, background: selectedMonths.length === 0 ? "rgba(239,68,68,0.15)" : "#1E293B", color: selectedMonths.length === 0 ? "#F87171" : "#64748B", fontSize: 11, fontWeight: 600 }}>None</button>
                                </div>
                            </div>
                            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                                {monthData.map(m => {
                                    const active = selectedMonths.includes(m.month);
                                    return (
                                        <button key={m.month} onClick={() => toggleMonth(m.month)} className="mtab" style={{
                                            padding: "8px 18px", borderRadius: 10,
                                            background: active ? "linear-gradient(135deg,#0EA5E9,#06B6D4)" : "#1E293B",
                                            color: active ? "#fff" : "#64748B",
                                            fontSize: 12, fontWeight: active ? 700 : 500,
                                            boxShadow: active ? "0 4px 14px rgba(14,165,233,0.25)" : "none",
                                            border: active ? "1px solid rgba(14,165,233,0.5)" : "1px solid #334155",
                                            transition: "all 0.2s",
                                        }}>{m.month}</button>
                                    );
                                })}
                            </div>
                        </div>

                        {/* SUMMARY CARDS */}
                        {filteredData.length > 0 && (
                            <div style={{ display: "grid", gridTemplateColumns: `repeat(${Math.min(filteredData.length, 4)}, 1fr)`, gap: 14, marginBottom: 28 }}>
                                {filteredData.map((m, i) => {
                                    const prevIdx = filteredData.indexOf(m) - 1;
                                    const prev = prevIdx >= 0 ? filteredData[prevIdx] : null;
                                    return (
                                        <div key={m.month} className="mom-card" style={{ background: "rgba(30,41,59,0.6)", border: "1px solid #1E293B", borderRadius: 16, padding: "20px", boxShadow: "0 2px 12px rgba(0,0,0,0.2)", position: "relative", overflow: "hidden", backdropFilter: "blur(8px)", animation: `fadeUp 0.4s ease ${i * 0.08}s both` }}>
                                            <div style={{ position: "absolute", top: 0, left: 0, right: 0, height: 3, background: `linear-gradient(90deg,${METRICS[2].color},${METRICS[0].color})`, borderRadius: "16px 16px 0 0" }} />
                                            <div style={{ fontSize: 18, fontWeight: 800, color: "#F1F5F9", marginBottom: 14, letterSpacing: "-0.02em" }}>{m.month}</div>
                                            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                                                {METRICS.slice(0, 4).map(metric => (
                                                    <div key={metric.key}>
                                                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
                                                            <span style={{ fontSize: 10, color: "#64748B", fontWeight: 600 }}>{metric.icon} {metric.label}</span>
                                                            <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                                                                <span style={{ fontSize: 13, fontWeight: 700, color: metric.color }}>{fmt(m[metric.key], metric.type)}</span>
                                                                {prev && <TrendArrow current={m[metric.key]} previous={prev[metric.key]} />}
                                                            </div>
                                                        </div>
                                                        <MiniBar value={m[metric.key]} max={Math.max(...filteredData.map(d => d[metric.key] || 0))} color={metric.color} />
                                                    </div>
                                                ))}
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>
                        )}

                        {/* BAR CHART COMPARISON */}
                        <div style={{ background: "rgba(30,41,59,0.6)", border: "1px solid #1E293B", borderRadius: 16, padding: "24px 28px", marginBottom: 24, boxShadow: "0 2px 12px rgba(0,0,0,0.15)", backdropFilter: "blur(8px)" }}>
                            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 22 }}>
                                <div style={{ fontWeight: 700, fontSize: 16, color: "#F1F5F9" }}>Month Comparison</div>
                                <div style={{ display: "flex", gap: 4, background: "#1E293B", borderRadius: 8, padding: 3 }}>
                                    {METRICS.map(m => (
                                        <button key={m.key} className="mtab" onClick={() => setActiveMetric(m.key)} style={{
                                            padding: "5px 12px", borderRadius: 6,
                                            background: activeMetric === m.key ? "rgba(99,102,241,0.2)" : "transparent",
                                            color: activeMetric === m.key ? "#A5B4FC" : "#64748B",
                                            fontSize: 11, fontWeight: activeMetric === m.key ? 700 : 500,
                                        }}>{m.label}</button>
                                    ))}
                                </div>
                            </div>

                            {/* Vertical bar chart */}
                            {filteredData.length > 0 ? (
                                <div style={{ display: "flex", alignItems: "flex-end", gap: 12, height: 220, padding: "0 20px" }}>
                                    {filteredData.map((m, i) => {
                                        const val = m[activeMetric] || 0;
                                        const barH = Math.max((val / chartMax) * 180, 4);
                                        return (
                                            <div key={m.month} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 6, animation: `fadeUp 0.4s ease ${i * 0.06}s both` }}>
                                                <div style={{ fontSize: 11, fontWeight: 700, color: metricInfo.color }}>{fmt(val, metricInfo.type)}</div>
                                                <div style={{ width: "100%", height: barH, background: `linear-gradient(180deg, ${metricInfo.color}, ${metricInfo.color}88)`, borderRadius: "6px 6px 0 0", transition: "height 0.8s cubic-bezier(.4,0,.2,1)", position: "relative", overflow: "hidden" }}>
                                                    <div style={{ position: "absolute", inset: 0, background: "linear-gradient(90deg, rgba(255,255,255,0.1), transparent)", borderRadius: "6px 6px 0 0" }} />
                                                </div>
                                                <div style={{ fontSize: 11, color: "#94A3B8", fontWeight: 600, marginTop: 4 }}>{m.month}</div>
                                            </div>
                                        );
                                    })}
                                </div>
                            ) : (
                                <div style={{ height: 220, display: "flex", alignItems: "center", justifyContent: "center", color: "#475569", fontSize: 14 }}>Select at least one month to compare</div>
                            )}
                        </div>

                        {/* DATA TABLE */}
                        <div style={{ background: "rgba(30,41,59,0.6)", border: "1px solid #1E293B", borderRadius: 16, overflow: "hidden", boxShadow: "0 2px 12px rgba(0,0,0,0.15)", backdropFilter: "blur(8px)" }}>
                            <div style={{ padding: "18px 24px", borderBottom: "1px solid #1E293B", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                                <div style={{ fontWeight: 700, fontSize: 15, color: "#F1F5F9" }}>Monthly Performance Table</div>
                                <div style={{ fontSize: 11, color: "#64748B" }}>{filteredData.length} of {monthData.length} month{monthData.length !== 1 ? "s" : ""}</div>
                            </div>
                            <div style={{ overflowX: "auto" }}>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                                    <thead>
                                        <tr style={{ background: "rgba(15,23,42,0.5)" }}>
                                            {["Month", "Data Count", "Connected", "Connect %", "Orders", "Conv %", "Revenue", "AOV"].map((h, i) => (
                                                <th key={h} style={{ padding: "12px 16px", textAlign: i === 0 ? "left" : "right", color: "#64748B", fontWeight: 600, fontSize: 11, borderBottom: "1px solid #1E293B", whiteSpace: "nowrap", letterSpacing: "0.03em" }}>{h}</th>
                                            ))}
                                        </tr>
                                    </thead>
                                    <tbody>
                                        {filteredData.map((m, i) => {
                                            const prev = i > 0 ? filteredData[i - 1] : null;
                                            return (
                                                <tr key={m.month} style={{ borderBottom: "1px solid rgba(30,41,59,0.8)", transition: "background 0.15s" }} onMouseEnter={e => e.currentTarget.style.background = "rgba(30,41,59,0.5)"} onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                                                    <td style={{ padding: "13px 16px" }}>
                                                        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                                            <div style={{ width: 10, height: 10, borderRadius: 3, background: "linear-gradient(135deg,#0EA5E9,#06B6D4)", flexShrink: 0 }} />
                                                            <span style={{ fontWeight: 700, color: "#F1F5F9", fontSize: 12 }}>{m.month}</span>
                                                        </div>
                                                    </td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right", color: "#94A3B8" }}>{fmt(m.totalData)}</td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#0EA5E9" }}>{fmt(m.connected)}</td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right" }}>
                                                        <div style={{ display: "flex", alignItems: "center", justifyContent: "flex-end", gap: 6 }}>
                                                            <span style={{ fontWeight: 700, color: m.connectPct >= 70 ? "#22C55E" : m.connectPct >= 50 ? "#F59E0B" : "#EF4444", background: m.connectPct >= 70 ? "rgba(34,197,94,0.12)" : m.connectPct >= 50 ? "rgba(245,158,11,0.12)" : "rgba(239,68,68,0.12)", padding: "2px 8px", borderRadius: 6, fontSize: 12 }}>
                                                                {fmt(m.connectPct, "%")}
                                                            </span>
                                                            {prev && <TrendArrow current={m.connectPct} previous={prev.connectPct} />}
                                                        </div>
                                                    </td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#F59E0B" }}>{fmt(m.orders)}</td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right" }}>
                                                        <span style={{ fontWeight: 700, color: m.convPct >= 20 ? "#22C55E" : m.convPct >= 10 ? "#F59E0B" : "#EF4444", background: m.convPct >= 20 ? "rgba(34,197,94,0.12)" : m.convPct >= 10 ? "rgba(245,158,11,0.12)" : "rgba(239,68,68,0.12)", padding: "2px 8px", borderRadius: 6, fontSize: 12 }}>
                                                            {fmt(m.convPct, "%")}
                                                        </span>
                                                    </td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#A78BFA" }}>{fmt(m.revenue, "₹")}</td>
                                                    <td style={{ padding: "13px 16px", textAlign: "right", color: "#64748B" }}>{fmt(m.aov, "₹")}</td>
                                                </tr>
                                            );
                                        })}
                                        {/* Totals row */}
                                        {filteredData.length > 1 && (() => {
                                            const totalData = filteredData.reduce((a, m) => a + m.totalData, 0);
                                            const connected = filteredData.reduce((a, m) => a + m.connected, 0);
                                            const orders = filteredData.reduce((a, m) => a + m.orders, 0);
                                            const revenue = filteredData.reduce((a, m) => a + m.revenue, 0);
                                            return (
                                                <tr style={{ background: "rgba(99,102,241,0.08)", borderTop: "2px solid #4338CA" }}>
                                                    <td style={{ padding: "14px 16px" }}>
                                                        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                                            <div style={{ width: 10, height: 10, borderRadius: 3, background: "#6366F1" }} />
                                                            <span style={{ fontWeight: 800, color: "#A5B4FC", fontSize: 12 }}>∑ Total</span>
                                                        </div>
                                                    </td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(totalData)}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(connected)}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(totalData ? (connected / totalData) * 100 : 0, "%")}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(orders)}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(connected ? (orders / connected) * 100 : 0, "%")}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(revenue, "₹")}</td>
                                                    <td style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#A5B4FC" }}>{fmt(orders ? revenue / orders : 0, "₹")}</td>
                                                </tr>
                                            );
                                        })()}
                                    </tbody>
                                </table>
                            </div>
                        </div>

                    </div>
                )}
            </div>
        </div>
    );
}
