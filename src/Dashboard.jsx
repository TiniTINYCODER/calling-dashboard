import { useState, useCallback, useMemo } from "react";
import { useNavigate } from "react-router-dom";
import * as XLSX from "xlsx";

const SEG_PALETTE = [
    { bg: "#4F46E5", light: "#EEF2FF", text: "#3730A3" },
    { bg: "#0EA5E9", light: "#E0F2FE", text: "#0369A1" },
    { bg: "#10B981", light: "#ECFDF5", text: "#065F46" },
    { bg: "#F59E0B", light: "#FFFBEB", text: "#92400E" },
    { bg: "#EF4444", light: "#FEF2F2", text: "#991B1B" },
    { bg: "#8B5CF6", light: "#F5F3FF", text: "#5B21B6" },
    { bg: "#EC4899", light: "#FDF2F8", text: "#9D174D" },
    { bg: "#14B8A6", light: "#F0FDFA", text: "#0F766E" },
];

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
    if (type === "aov") return n > 0 ? "₹" + Math.round(n).toLocaleString("en-IN") : "—";
    if (n >= 1e5) return (n / 1e5).toFixed(1) + "L";
    return n.toLocaleString("en-IN");
};

function Donut({ pct, color, size = 56, stroke = 7 }) {
    const r = (size - stroke) / 2;
    const circ = 2 * Math.PI * r;
    const dash = (Math.min(pct, 100) / 100) * circ;
    return (
        <svg width={size} height={size} style={{ transform: "rotate(-90deg)" }}>
            <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke="#E5E7EB" strokeWidth={stroke} />
            <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={color} strokeWidth={stroke}
                strokeDasharray={`${dash} ${circ}`} strokeLinecap="round"
                style={{ transition: "stroke-dasharray 1s ease" }} />
        </svg>
    );
}

function HBar({ value, max, color, height = 8 }) {
    const pct = max > 0 ? Math.min((value / max) * 100, 100) : 0;
    return (
        <div style={{ height, background: "#F1F5F9", borderRadius: height, overflow: "hidden", width: "100%" }}>
            <div style={{ height: "100%", width: `${pct}%`, background: color, borderRadius: height, transition: "width 0.9s cubic-bezier(.4,0,.2,1)" }} />
        </div>
    );
}

function MiniBarChart({ rows, metricKey, height = 90 }) {
    const vals = rows.map(r => r[metricKey] || 0);
    const max = Math.max(...vals, 1);
    return (
        <div style={{ display: "flex", alignItems: "flex-end", gap: 5, height, paddingTop: 16 }}>
            {rows.map((row, i) => {
                const h = Math.max(((row[metricKey] || 0) / max) * (height - 24), 3);
                const color = row.palette ? row.palette.bg : SEG_PALETTE[i % SEG_PALETTE.length].bg;
                return (
                    <div key={row.label || i} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 3 }}>
                        <div style={{ fontSize: 8, color: "#94A3B8", fontWeight: 600, whiteSpace: "nowrap" }}>{fmt(row[metricKey] || 0, "₹")}</div>
                        <div style={{ width: "100%", height: h, background: color, borderRadius: "4px 4px 0 0", opacity: 0.85, transition: "height 0.8s ease" }} />
                    </div>
                );
            })}
        </div>
    );
}

const CHART_METRICS = [
    { key: "connectPct", label: "Connect %", type: "%" },
    { key: "disconnectPct", label: "Disconnect %", type: "%" },
    { key: "convPct", label: "Conv %", type: "%" },
    { key: "orders", label: "Orders", type: "" },
    { key: "revenue", label: "Revenue", type: "₹" },
    { key: "aov", label: "AOV", type: "aov" },
    { key: "totalData", label: "Data Count", type: "" },
];

export default function Dashboard() {
    const navigate = useNavigate();
    const [data, setData] = useState(null);
    const [selectedSegment, setSelectedSegment] = useState("All");
    const [dragging, setDragging] = useState(false);
    const [activeChart, setActiveChart] = useState("connectPct");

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
                    if (row.includes("Segment") || row.includes("Data count") || row.includes("Connected")) {
                        headerIdx = i; break;
                    }
                }
                if (headerIdx === -1) { alert("Could not find data headers in the file."); return; }
                const headers = raw[headerIdx].map(c => String(c).trim());
                const rows = [];
                for (let i = headerIdx + 1; i < raw.length; i++) {
                    const row = raw[i];
                    if (!row || row.every(c => c === "")) continue;
                    const obj = {};
                    headers.forEach((h, j) => { obj[h] = row[j]; });
                    if (String(obj["Segment"] || "").trim()) rows.push(obj);
                }
                setData({ headers, rows });
                setSelectedSegment("All");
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

    const segmentData = useMemo(() => {
        if (!data) return [];
        const map = {};
        data.rows.forEach(r => {
            const seg = String(r["Segment"] || "").trim();
            if (!seg) return;
            if (!map[seg]) map[seg] = [];
            map[seg].push(r);
        });
        return Object.entries(map).sort((a, b) => a[0].localeCompare(b[0])).map(([seg, rows], i) => {
            const sum = k => rows.reduce((a, r) => a + (Number(r[k]) || 0), 0);
            const totalData = sum("Data count");
            const connected = sum("Connected");
            const orders = sum("Order count");
            const revenue = sum("Order value");
            const disconnected = totalData - connected;
            return {
                label: seg, palette: SEG_PALETTE[i % SEG_PALETTE.length],
                totalData, connected, disconnected,
                connectPct: totalData ? (connected / totalData) * 100 : 0,
                disconnectPct: totalData ? (disconnected / totalData) * 100 : 0,
                orders,
                convPct: connected ? (orders / connected) * 100 : 0,
                revenue,
                aov: orders ? revenue / orders : 0,
            };
        });
    }, [data]);

    const grandTotals = useMemo(() => {
        if (!segmentData.length) return null;
        const sum = k => segmentData.reduce((a, r) => a + (r[k] || 0), 0);
        const totalData = sum("totalData");
        const connected = sum("connected");
        const orders = sum("orders");
        const revenue = sum("revenue");
        const disconnected = totalData - connected;
        return {
            totalData, connected, disconnected,
            connectPct: totalData ? (connected / totalData) * 100 : 0,
            disconnectPct: totalData ? (disconnected / totalData) * 100 : 0,
            orders, convPct: connected ? (orders / connected) * 100 : 0,
            revenue, aov: orders ? revenue / orders : 0,
        };
    }, [segmentData]);

    const viewData = selectedSegment === "All" ? segmentData : segmentData.filter(s => s.label === selectedSegment);
    const selectedData = selectedSegment !== "All" ? segmentData.find(s => s.label === selectedSegment) : null;
    const activeMetric = CHART_METRICS.find(m => m.key === activeChart);
    const chartMax = Math.max(...viewData.map(s => s[activeChart] || 0), 1);

    return (
        <div style={{ minHeight: "100vh", background: "#F1F5F9", fontFamily: "'Inter','Segoe UI',sans-serif", color: "#1E293B" }}>
            <style>{`
        @keyframes fadeUp { from{opacity:0;transform:translateY(14px)} to{opacity:1;transform:translateY(0)} }
        @keyframes scaleIn { from{opacity:0;transform:scale(0.97)} to{opacity:1;transform:scale(1)} }
        .seg-card { transition: all 0.2s; }
        .seg-card:hover { box-shadow: 0 8px 32px rgba(0,0,0,0.10) !important; transform: translateY(-2px); }
        .pill:hover { opacity: 0.8; }
        .ctab:hover { background: #EEF2FF !important; color: #4338CA !important; }
        .uhover:hover { border-color: #6366F1 !important; background: #F5F3FF !important; }
        .trow:hover td { background: #F8FAFC; }
        ::-webkit-scrollbar{width:5px;height:5px}
        ::-webkit-scrollbar-track{background:#F1F5F9}
        ::-webkit-scrollbar-thumb{background:#CBD5E1;border-radius:4px}
      `}</style>

            {/* HEADER */}
            <div style={{ background: "#fff", borderBottom: "1px solid #E2E8F0", padding: "14px 32px", display: "flex", alignItems: "center", justifyContent: "space-between", boxShadow: "0 1px 4px rgba(0,0,0,0.06)" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
                    <div style={{ width: 42, height: 42, borderRadius: 11, background: "linear-gradient(135deg,#6366F1,#8B5CF6)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, boxShadow: "0 4px 14px #6366F133" }}>📞</div>
                    <div>
                        <div style={{ fontWeight: 800, fontSize: 17, color: "#0F172A", letterSpacing: "-0.02em" }}>Customer Care Calling Dashboard</div>
                        <div style={{ fontSize: 12, color: "#94A3B8", marginTop: 1 }}>{data ? `${data.rows.length} records · ${segmentData.length} segments` : "Upload your Excel file to begin"}</div>
                    </div>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <button onClick={() => navigate("/")} style={{ padding: "7px 16px", borderRadius: 8, border: "1px solid #E2E8F0", background: "#fff", color: "#64748B", fontSize: 12, fontFamily: "inherit", cursor: "pointer", fontWeight: 600, transition: "all 0.15s" }} onMouseEnter={e => { e.currentTarget.style.background = "#EEF2FF"; e.currentTarget.style.color = "#4338CA"; e.currentTarget.style.borderColor = "#C7D2FE"; }} onMouseLeave={e => { e.currentTarget.style.background = "#fff"; e.currentTarget.style.color = "#64748B"; e.currentTarget.style.borderColor = "#E2E8F0"; }}>🏠 Home</button>
                    <button onClick={() => navigate("/mom-analysis")} style={{ padding: "7px 16px", borderRadius: 8, border: "1px solid #E2E8F0", background: "#fff", color: "#64748B", fontSize: 12, fontFamily: "inherit", cursor: "pointer", fontWeight: 600, transition: "all 0.15s" }} onMouseEnter={e => { e.currentTarget.style.background = "#E0F2FE"; e.currentTarget.style.color = "#0369A1"; e.currentTarget.style.borderColor = "#7DD3FC"; }} onMouseLeave={e => { e.currentTarget.style.background = "#fff"; e.currentTarget.style.color = "#64748B"; e.currentTarget.style.borderColor = "#E2E8F0"; }}>📅 MoM Analysis</button>
                    {data && <button onClick={() => { setData(null); setSelectedSegment("All"); }} style={{ padding: "7px 16px", borderRadius: 8, border: "1px solid #E2E8F0", background: "#fff", color: "#64748B", fontSize: 12, fontFamily: "inherit", cursor: "pointer", fontWeight: 500 }}>↑ New File</button>}
                    <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "6px 14px", background: "#F0FDF4", border: "1px solid #BBF7D0", borderRadius: 20 }}>
                        <div style={{ width: 7, height: 7, borderRadius: "50%", background: "#22C55E" }} />
                        <span style={{ fontSize: 11, color: "#16A34A", fontWeight: 600 }}>LIVE</span>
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
                            onClick={() => document.getElementById("fi").click()}
                            style={{ border: `2px dashed ${dragging ? "#6366F1" : "#CBD5E1"}`, borderRadius: 20, padding: "60px 80px", textAlign: "center", cursor: "pointer", background: dragging ? "#F5F3FF" : "#fff", boxShadow: "0 4px 24px rgba(0,0,0,0.06)", transition: "all 0.25s", maxWidth: 460 }}>
                            <div style={{ fontSize: 54, marginBottom: 16 }}>📊</div>
                            <div style={{ fontWeight: 700, fontSize: 20, color: "#0F172A", marginBottom: 8 }}>Drop your Excel file here</div>
                            <div style={{ fontSize: 13, color: "#94A3B8", lineHeight: 1.7, marginBottom: 26 }}>Supports .xls and .xlsx · Auto-detects segments<br />and all calling metrics</div>
                            <div style={{ display: "inline-flex", alignItems: "center", gap: 8, padding: "11px 30px", background: "linear-gradient(135deg,#6366F1,#8B5CF6)", borderRadius: 10, fontSize: 13, fontWeight: 600, color: "#fff", boxShadow: "0 4px 14px #6366F133" }}>📂 Browse Files</div>
                            <input id="fi" type="file" accept=".xls,.xlsx" onChange={handleFile} style={{ display: "none" }} />
                        </div>
                        <div style={{ marginTop: 36, fontSize: 12, textAlign: "center" }}>
                            <div style={{ marginBottom: 10, fontWeight: 600, color: "#64748B" }}>Expected columns in your file</div>
                            {["Segment", "Data count", "Connected", "Call Connect %", "Order count", "Order Conversion %", "Order value"].map(c => (
                                <span key={c} style={{ display: "inline-block", margin: "3px", padding: "4px 10px", background: "#F1F5F9", borderRadius: 6, fontSize: 11, color: "#475569", border: "1px solid #E2E8F0" }}>{c}</span>
                            ))}
                        </div>
                    </div>
                ) : (
                    <div style={{ animation: "scaleIn 0.4s ease" }}>

                        {/* GRAND TOTAL CARDS */}
                        {grandTotals && (
                            <div style={{ marginBottom: 30 }}>
                                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 14 }}>
                                    <div style={{ fontWeight: 700, fontSize: 13, color: "#0F172A" }}>Grand Totals</div>
                                    <div style={{ flex: 1, height: 1, background: "#E2E8F0" }} />
                                    <div style={{ fontSize: 11, color: "#94A3B8" }}>All Segments · All Time</div>
                                </div>
                                <div style={{ display: "grid", gridTemplateColumns: "repeat(7,1fr)", gap: 14 }}>
                                    {[
                                        { label: "Total Data", val: grandTotals.totalData, type: "", icon: "🗂️", accent: "#6366F1", bg: "#EEF2FF" },
                                        { label: "Connected", val: grandTotals.connected, type: "", icon: "📲", accent: "#0EA5E9", bg: "#E0F2FE" },
                                        { label: "Connect %", val: grandTotals.connectPct, type: "%", icon: "🔗", accent: "#10B981", bg: "#ECFDF5" },
                                        { label: "Orders", val: grandTotals.orders, type: "", icon: "🛒", accent: "#F59E0B", bg: "#FFFBEB" },
                                        { label: "Order Conv %", val: grandTotals.convPct, type: "%", icon: "📈", accent: "#EF4444", bg: "#FEF2F2" },
                                        { label: "Revenue", val: grandTotals.revenue, type: "₹", icon: "💰", accent: "#8B5CF6", bg: "#F5F3FF" },
                                        { label: "Avg Order Value", val: grandTotals.aov, type: "aov", icon: "🎯", accent: "#14B8A6", bg: "#F0FDFA" },
                                    ].map(({ label, val, type, icon, accent, bg }) => (
                                        <div key={label} className="seg-card" style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 14, padding: "18px 20px", boxShadow: "0 2px 8px rgba(0,0,0,0.04)", position: "relative", overflow: "hidden" }}>
                                            <div style={{ position: "absolute", top: 0, left: 0, right: 0, height: 3, background: accent, borderRadius: "14px 14px 0 0" }} />
                                            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
                                                <div style={{ fontSize: 11, color: "#64748B", fontWeight: 600 }}>{label}</div>
                                                <div style={{ width: 30, height: 30, borderRadius: 8, background: bg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14 }}>{icon}</div>
                                            </div>
                                            <div style={{ fontSize: 26, fontWeight: 800, color: "#0F172A", letterSpacing: "-0.03em", lineHeight: 1 }}>{fmt(val, type)}</div>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        )}

                        {/* SEGMENT FILTER PILLS */}
                        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 26, alignItems: "center" }}>
                            <span style={{ fontSize: 12, color: "#64748B", fontWeight: 600, marginRight: 2 }}>Segment:</span>
                            {["All", ...segmentData.map(s => s.label)].map((seg, i) => {
                                const active = selectedSegment === seg;
                                const pal = seg === "All" ? null : SEG_PALETTE[(i - 1) % SEG_PALETTE.length];
                                return (
                                    <button key={seg} className="pill" onClick={() => setSelectedSegment(seg)} style={{
                                        padding: "6px 16px", borderRadius: 20,
                                        border: active ? `2px solid ${pal ? pal.bg : "#6366F1"}` : "2px solid #E2E8F0",
                                        background: active ? (pal ? pal.light : "#EEF2FF") : "#fff",
                                        color: active ? (pal ? pal.text : "#4338CA") : "#64748B",
                                        fontSize: 12, fontFamily: "inherit", cursor: "pointer",
                                        fontWeight: active ? 700 : 500, transition: "all 0.18s"
                                    }}>{seg === "All" ? "All Segments" : seg}</button>
                                );
                            })}
                        </div>

                        {/* SELECTED SEGMENT DEEP DIVE */}
                        {selectedData && (
                            <div style={{ background: "#fff", border: `2px solid ${selectedData.palette.bg}44`, borderRadius: 16, padding: "22px 28px", marginBottom: 24, boxShadow: "0 4px 20px rgba(99,102,241,0.07)" }}>
                                <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 20 }}>
                                    <div style={{ width: 10, height: 36, borderRadius: 4, background: selectedData.palette.bg }} />
                                    <div>
                                        <div style={{ fontWeight: 800, fontSize: 18, color: "#0F172A" }}>{selectedData.label}</div>
                                        <div style={{ fontSize: 12, color: "#94A3B8", marginTop: 2 }}>Segment Deep Dive</div>
                                    </div>
                                </div>
                                <div style={{ display: "grid", gridTemplateColumns: "repeat(5,1fr)", gap: 16 }}>
                                    {[
                                        { label: "Total Data", val: selectedData.totalData, type: "", donut: null, icon: "📋" },
                                        { label: "Connected", val: selectedData.connected, type: "", donut: selectedData.connectPct, donutLabel: "Connect Rate" },
                                        { label: "Orders", val: selectedData.orders, type: "", donut: selectedData.convPct, donutLabel: "Conv Rate" },
                                        { label: "Revenue", val: selectedData.revenue, type: "₹", donut: null, icon: "💰" },
                                        { label: "Avg Order Value", val: selectedData.aov, type: "aov", donut: null, icon: "🎯" },
                                    ].map(({ label, val, type, donut, donutLabel, icon }) => (
                                        <div key={label} style={{ background: selectedData.palette.light, borderRadius: 12, padding: "16px 20px", border: `1px solid ${selectedData.palette.bg}33`, display: "flex", alignItems: "center", gap: 14 }}>
                                            {donut !== null && donut !== undefined ? (
                                                <div style={{ position: "relative", flexShrink: 0 }}>
                                                    <Donut pct={donut} color={selectedData.palette.bg} size={58} stroke={7} />
                                                    <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 9, fontWeight: 800, color: selectedData.palette.text }}>{donut.toFixed(0)}%</div>
                                                </div>
                                            ) : (
                                                <div style={{ width: 58, height: 58, borderRadius: 12, background: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, flexShrink: 0, boxShadow: "0 2px 8px rgba(0,0,0,0.06)" }}>{icon}</div>
                                            )}
                                            <div>
                                                <div style={{ fontSize: 11, color: "#64748B", fontWeight: 600 }}>{label}</div>
                                                <div style={{ fontSize: 22, fontWeight: 800, color: "#0F172A", letterSpacing: "-0.02em" }}>{fmt(val, type)}</div>
                                                {donutLabel && <div style={{ fontSize: 10, color: selectedData.palette.text, fontWeight: 600, marginTop: 2 }}>{donutLabel}: {donut.toFixed(1)}%</div>}
                                            </div>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        )}

                        {/* CHARTS ROW 1 */}
                        <div style={{ display: "grid", gridTemplateColumns: "1.2fr 1fr", gap: 18, marginBottom: 18 }}>

                            {/* Horizontal bar chart with metric tabs */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 18 }}>
                                    <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A" }}>Segment Comparison</div>
                                    <div style={{ display: "flex", gap: 4, background: "#F8FAFC", borderRadius: 8, padding: 3 }}>
                                        {CHART_METRICS.map(m => (
                                            <button key={m.key} className="ctab" onClick={() => setActiveChart(m.key)} style={{
                                                padding: "4px 10px", borderRadius: 6, border: "none",
                                                background: activeChart === m.key ? "#fff" : "transparent",
                                                color: activeChart === m.key ? "#4338CA" : "#94A3B8",
                                                fontSize: 11, fontFamily: "inherit", cursor: "pointer",
                                                fontWeight: activeChart === m.key ? 700 : 500,
                                                boxShadow: activeChart === m.key ? "0 1px 4px rgba(0,0,0,0.08)" : "none",
                                                transition: "all 0.15s"
                                            }}>{m.label}</button>
                                        ))}
                                    </div>
                                </div>
                                <div style={{ display: "flex", flexDirection: "column", gap: 11 }}>
                                    {viewData.map((seg) => {
                                        const val = seg[activeChart] || 0;
                                        const pct = chartMax > 0 ? (val / chartMax) * 100 : 0;
                                        return (
                                            <div key={seg.label} style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                                <div style={{ width: 3, height: 20, borderRadius: 2, background: seg.palette.bg, flexShrink: 0 }} />
                                                <div style={{ width: 140, fontSize: 11, color: "#475569", fontWeight: 500, flexShrink: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={seg.label}>{seg.label}</div>
                                                <div style={{ flex: 1, height: 24, background: "#F8FAFC", borderRadius: 6, overflow: "hidden", position: "relative" }}>
                                                    <div style={{ height: "100%", width: `${pct}%`, background: `linear-gradient(90deg,${seg.palette.bg}BB,${seg.palette.bg})`, borderRadius: 6, transition: "width 0.8s cubic-bezier(.4,0,.2,1)", display: "flex", alignItems: "center", justifyContent: "flex-end", paddingRight: 8, minWidth: 4 }} />
                                                    <div style={{ position: "absolute", top: 0, bottom: 0, left: `${Math.min(pct + 1, 95)}%`, display: "flex", alignItems: "center" }}>
                                                        <span style={{ fontSize: 10, color: pct > 60 ? "#fff" : "#475569", fontWeight: 700, transform: pct > 60 ? "translateX(-100%) translateX(-10px)" : "none", whiteSpace: "nowrap" }}>{fmt(val, activeMetric?.type)}</span>
                                                    </div>
                                                </div>
                                            </div>
                                        );
                                    })}
                                </div>
                            </div>

                            {/* Connect % Donut grid */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>Call Connect Rate</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 16 }}>Connected ÷ Total Data per segment</div>
                                <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 10 }}>
                                    {viewData.map(seg => (
                                        <div key={seg.label} style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, padding: "12px 6px", borderRadius: 10, background: seg.palette.light, border: `1px solid ${seg.palette.bg}33` }}>
                                            <div style={{ position: "relative" }}>
                                                <Donut pct={seg.connectPct} color={seg.palette.bg} size={50} stroke={6} />
                                                <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 9, fontWeight: 800, color: seg.palette.text }}>{seg.connectPct.toFixed(0)}%</div>
                                            </div>
                                            <div style={{ fontSize: 9, color: seg.palette.text, fontWeight: 600, textAlign: "center", lineHeight: 1.3, maxWidth: 56, wordBreak: "break-word" }}>{seg.label}</div>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        </div>

                        {/* DISCONNECT % ROW */}
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18 }}>

                            {/* Disconnect % Donut grid */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 4 }}>
                                    <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A" }}>Disconnected Call Rate</div>
                                    <div style={{ padding: "2px 8px", borderRadius: 6, background: "#FEF2F2", fontSize: 10, fontWeight: 700, color: "#EF4444" }}>⚠ Drop-off</div>
                                </div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 16 }}>Not Connected ÷ Total Data per segment</div>
                                <div style={{ display: "grid", gridTemplateColumns: "repeat(4,1fr)", gap: 10 }}>
                                    {viewData.map(seg => {
                                        const dcColor = seg.disconnectPct >= 50 ? "#EF4444" : seg.disconnectPct >= 30 ? "#F59E0B" : "#10B981";
                                        return (
                                            <div key={seg.label} style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, padding: "12px 6px", borderRadius: 10, background: seg.disconnectPct >= 50 ? "#FEF2F2" : seg.disconnectPct >= 30 ? "#FFFBEB" : "#ECFDF5", border: `1px solid ${dcColor}33` }}>
                                                <div style={{ position: "relative" }}>
                                                    <Donut pct={seg.disconnectPct} color={dcColor} size={50} stroke={6} />
                                                    <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 9, fontWeight: 800, color: dcColor }}>{seg.disconnectPct.toFixed(0)}%</div>
                                                </div>
                                                <div style={{ fontSize: 9, color: "#475569", fontWeight: 600, textAlign: "center", lineHeight: 1.3, maxWidth: 56, wordBreak: "break-word" }}>{seg.label}</div>
                                            </div>
                                        );
                                    })}
                                </div>
                            </div>

                            {/* Disconnect % horizontal bars ranked */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>Disconnect % by Segment</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 16 }}>Higher = more calls not getting through</div>
                                <div style={{ display: "flex", flexDirection: "column", gap: 13 }}>
                                    {[...viewData].sort((a, b) => b.disconnectPct - a.disconnectPct).map((seg) => {
                                        const dcColor = seg.disconnectPct >= 50 ? "#EF4444" : seg.disconnectPct >= 30 ? "#F59E0B" : "#10B981";
                                        const dcMax = Math.max(...viewData.map(s => s.disconnectPct), 1);
                                        return (
                                            <div key={seg.label}>
                                                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                                                    <span style={{ fontSize: 11, color: "#475569", fontWeight: 500 }}>{seg.label}</span>
                                                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                                                        <span style={{ fontSize: 10, color: "#94A3B8" }}>{fmt(seg.disconnected)} calls</span>
                                                        <span style={{ fontSize: 12, fontWeight: 700, color: dcColor, background: seg.disconnectPct >= 50 ? "#FEF2F2" : seg.disconnectPct >= 30 ? "#FFFBEB" : "#ECFDF5", padding: "1px 6px", borderRadius: 4 }}>{seg.disconnectPct.toFixed(1)}%</span>
                                                    </div>
                                                </div>
                                                <HBar value={seg.disconnectPct} max={dcMax} color={dcColor} height={8} />
                                            </div>
                                        );
                                    })}
                                </div>
                                <div style={{ display: "flex", gap: 16, marginTop: 16, paddingTop: 12, borderTop: "1px solid #F1F5F9" }}>
                                    {[["#EF4444", "≥50% Critical"], ["#F59E0B", "30–50% Warning"], ["#10B981", "<30% Good"]].map(([c, l]) => (
                                        <div key={l} style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                            <div style={{ width: 10, height: 10, borderRadius: 2, background: c }} />
                                            <span style={{ fontSize: 10, color: "#94A3B8" }}>{l}</span>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        </div>

                        {/* CHARTS ROW 2 */}
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18 }}>

                            {/* Revenue mini bars */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>Revenue by Segment</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 4 }}>Total order value generated</div>
                                <MiniBarChart rows={viewData} metricKey="revenue" height={90} />
                                <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 14, paddingTop: 12, borderTop: "1px solid #F1F5F9" }}>
                                    {viewData.map(s => (
                                        <div key={s.label} style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                            <div style={{ width: 8, height: 8, borderRadius: 2, background: s.palette.bg }} />
                                            <span style={{ fontSize: 10, color: "#64748B" }}>{s.label}</span>
                                        </div>
                                    ))}
                                </div>
                            </div>

                            {/* Order Conv % horizontal bars */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>Order Conversion Rate</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 16 }}>Orders ÷ Connected calls</div>
                                <div style={{ display: "flex", flexDirection: "column", gap: 13 }}>
                                    {viewData.map(seg => {
                                        const convColor = seg.convPct >= 20 ? "#10B981" : seg.convPct >= 10 ? "#F59E0B" : "#EF4444";
                                        const convMax = Math.max(...viewData.map(s => s.convPct), 1);
                                        return (
                                            <div key={seg.label}>
                                                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                                                    <span style={{ fontSize: 11, color: "#475569", fontWeight: 500 }}>{seg.label}</span>
                                                    <span style={{ fontSize: 12, fontWeight: 700, color: convColor }}>{fmt(seg.convPct, "%")}</span>
                                                </div>
                                                <HBar value={seg.convPct} max={convMax} color={convColor} height={8} />
                                            </div>
                                        );
                                    })}
                                </div>
                                <div style={{ display: "flex", gap: 16, marginTop: 16, paddingTop: 12, borderTop: "1px solid #F1F5F9" }}>
                                    {[["#10B981", "≥20% Great"], ["#F59E0B", "10–20% OK"], ["#EF4444", "<10% Low"]].map(([c, l]) => (
                                        <div key={l} style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                            <div style={{ width: 10, height: 10, borderRadius: 2, background: c }} />
                                            <span style={{ fontSize: 10, color: "#94A3B8" }}>{l}</span>
                                        </div>
                                    ))}
                                </div>
                            </div>
                        </div>

                        {/* CHARTS ROW 3 — AOV */}
                        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18 }}>

                            {/* AOV mini bars */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>AOV by Segment</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 4 }}>Average Order Value (Revenue ÷ Orders)</div>
                                <MiniBarChart rows={viewData} metricKey="aov" height={90} />
                                <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 14, paddingTop: 12, borderTop: "1px solid #F1F5F9" }}>
                                    {viewData.map(s => (
                                        <div key={s.label} style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                            <div style={{ width: 8, height: 8, borderRadius: 2, background: s.palette.bg }} />
                                            <span style={{ fontSize: 10, color: "#64748B" }}>{s.label}</span>
                                        </div>
                                    ))}
                                </div>
                            </div>

                            {/* AOV horizontal bars with ranking */}
                            <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, padding: "22px 24px", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A", marginBottom: 4 }}>AOV Ranking</div>
                                <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 16 }}>Segments ranked by average order value</div>
                                <div style={{ display: "flex", flexDirection: "column", gap: 13 }}>
                                    {[...viewData].sort((a, b) => b.aov - a.aov).map((seg, i) => {
                                        const aovMax = Math.max(...viewData.map(s => s.aov), 1);
                                        return (
                                            <div key={seg.label}>
                                                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                                                    <span style={{ fontSize: 11, color: "#475569", fontWeight: 500 }}>
                                                        <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 18, height: 18, borderRadius: "50%", background: i === 0 ? "#F0FDFA" : "#F8FAFC", border: `1px solid ${i === 0 ? "#14B8A6" : "#E2E8F0"}`, fontSize: 9, fontWeight: 700, color: i === 0 ? "#14B8A6" : "#94A3B8", marginRight: 6 }}>{i + 1}</span>
                                                        {seg.label}
                                                    </span>
                                                    <span style={{ fontSize: 12, fontWeight: 700, color: seg.palette.text }}>{fmt(seg.aov, "aov")}</span>
                                                </div>
                                                <HBar value={seg.aov} max={aovMax} color={seg.palette.bg} height={8} />
                                            </div>
                                        );
                                    })}
                                </div>
                            </div>
                        </div>

                        {/* DATA TABLE */}
                        <div style={{ background: "#fff", border: "1px solid #E2E8F0", borderRadius: 16, overflow: "hidden", boxShadow: "0 2px 10px rgba(0,0,0,0.04)" }}>
                            <div style={{ padding: "18px 24px", borderBottom: "1px solid #F1F5F9", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                                <div style={{ fontWeight: 700, fontSize: 14, color: "#0F172A" }}>Segment Performance Table</div>
                                <div style={{ fontSize: 11, color: "#94A3B8" }}>{viewData.length} segment{viewData.length !== 1 ? "s" : ""}</div>
                            </div>
                            <div style={{ overflowX: "auto" }}>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                                    <thead>
                                        <tr style={{ background: "#F8FAFC" }}>
                                            {["Segment", "Data Count", "Connected", "Connect %", "Orders", "Conv %", "Revenue", "AOV"].map((h, i) => (
                                                <th key={h} style={{ padding: "12px 16px", textAlign: i === 0 ? "left" : "right", color: "#64748B", fontWeight: 600, fontSize: 11, borderBottom: "2px solid #E2E8F0", whiteSpace: "nowrap", letterSpacing: "0.03em" }}>{h}</th>
                                            ))}
                                        </tr>
                                    </thead>
                                    <tbody>
                                        {viewData.map((seg) => (
                                            <tr key={seg.label} className="trow" style={{ borderBottom: "1px solid #F1F5F9" }}>
                                                <td style={{ padding: "13px 16px" }}>
                                                    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                                        <div style={{ width: 10, height: 10, borderRadius: 3, background: seg.palette.bg, flexShrink: 0 }} />
                                                        <span style={{ fontWeight: 600, color: "#1E293B", fontSize: 12 }}>{seg.label}</span>
                                                    </div>
                                                </td>
                                                <td style={{ padding: "13px 16px", textAlign: "right", color: "#475569" }}>{fmt(seg.totalData)}</td>
                                                <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#0EA5E9" }}>{fmt(seg.connected)}</td>
                                                <td style={{ padding: "13px 16px", textAlign: "right" }}>
                                                    <span style={{ fontWeight: 700, color: seg.connectPct >= 70 ? "#10B981" : seg.connectPct >= 50 ? "#F59E0B" : "#EF4444", background: seg.connectPct >= 70 ? "#ECFDF5" : seg.connectPct >= 50 ? "#FFFBEB" : "#FEF2F2", padding: "2px 8px", borderRadius: 6, fontSize: 12 }}>
                                                        {fmt(seg.connectPct, "%")}
                                                    </span>
                                                </td>
                                                <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#F59E0B" }}>{fmt(seg.orders)}</td>
                                                <td style={{ padding: "13px 16px", textAlign: "right" }}>
                                                    <span style={{ fontWeight: 700, color: seg.convPct >= 20 ? "#10B981" : seg.convPct >= 10 ? "#F59E0B" : "#EF4444", background: seg.convPct >= 20 ? "#ECFDF5" : seg.convPct >= 10 ? "#FFFBEB" : "#FEF2F2", padding: "2px 8px", borderRadius: 6, fontSize: 12 }}>
                                                        {fmt(seg.convPct, "%")}
                                                    </span>
                                                </td>
                                                <td style={{ padding: "13px 16px", textAlign: "right", fontWeight: 600, color: "#8B5CF6" }}>{fmt(seg.revenue, "₹")}</td>
                                                <td style={{ padding: "13px 16px", textAlign: "right", color: "#64748B" }}>{fmt(seg.aov, "aov")}</td>
                                            </tr>
                                        ))}
                                        {grandTotals && (
                                            <tr style={{ background: "linear-gradient(135deg,#F8FAFF,#EEF2FF)", borderTop: "2px solid #C7D2FE" }}>
                                                <td style={{ padding: "14px 16px" }}>
                                                    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                                                        <div style={{ width: 10, height: 10, borderRadius: 3, background: "#6366F1" }} />
                                                        <span style={{ fontWeight: 800, color: "#4338CA", fontSize: 12 }}>∑ Grand Total</span>
                                                    </div>
                                                </td>
                                                {[
                                                    [grandTotals.totalData, ""],
                                                    [grandTotals.connected, ""],
                                                    [grandTotals.connectPct, "%"],
                                                    [grandTotals.orders, ""],
                                                    [grandTotals.convPct, "%"],
                                                    [grandTotals.revenue, "₹"],
                                                    [grandTotals.aov, "aov"],
                                                ].map(([val, type], i) => (
                                                    <td key={i} style={{ padding: "14px 16px", textAlign: "right", fontWeight: 800, color: "#4338CA", fontSize: 13 }}>{fmt(val, type)}</td>
                                                ))}
                                            </tr>
                                        )}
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