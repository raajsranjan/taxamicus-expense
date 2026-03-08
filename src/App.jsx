import { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";
import storage from "./storage.js";

const STORAGE_KEY = "taxamicus_expenses";
const SETTINGS_KEY = "taxamicus_settings";

const SYSTEM_PROMPT = `You are an expert expense extractor for a transportation logistics company in India.
Your job is to analyze WhatsApp group chat messages and extract ONLY actual expense/payment records.

CONTEXT:
- Transport logistics company with vehicles (trucks, pickups) running between Indian cities
- Key sites/depots: K4, K5, K6
- Expense types: TOLL (fastag recharge), OIL (diesel/petrol), MAINTENANCE (puncher/repair/tyre), POLICE FINE, BORDER (state border tax), HOLDING, SALARY ADV, ENTERTAINMENT
- People who pay: "Vishal Das Guha Road" = VISHAL, "Taxamicus" = RAAJ SIR
- People who request: Surajit Da New = SURAJIT SIR, Bittu Shaw = BITTU, ~Abhiijeet Dey = ABHIJEET, ~Subho = SUBHO, Rupali Singha Roy = RUPALI, Anurag Singh = ANURAG

EXTRACTION RULES:
1. Extract ONLY expense/payment events — skip all general conversation
2. Vehicle numbers in Indian format: WB31A3178, WB25H8876, WB11F6211 etc.
3. Bank/FASTag types: IDFC, ICICI, KOTAK, AXIS, AIRTEL, BAJAJ, HDFC, SBI, YES BANK
4. SHORT REASON must be one of: TOLL / OIL / MAINTENANCE / POLICE FINE / BORDER / HOLDING / SALARY ADV / ENTERTAINMENT / OTHER
5. Route info like "K4 to JSR", "Hazaribagh to K4", "SLG to KOL" goes in expense_reason
6. If boss corrected the amount (e.g., "pay 600 not 1400"), use corrected amount as want_amt
7. SITES: which depot this relates to — K4, K5, K6, or blank
8. VENDOR: truck owner/vendor name if mentioned (Lalchand, Satyajit Mitra, Sonu Da, etc.)
9. If payment is to be deducted from vendor, mention in remarks
10. SKIP: "image omitted", "video omitted", "Done", "Ok", general chat, system messages

Return ONLY a valid JSON array. No markdown, no explanation. Each object:
{
  "date": "DD.MM.YY",
  "time": "HH:MM AM/PM",
  "expense_by": "VISHAL or RAAJ SIR or OTHER",
  "requested_by": "requester name",
  "vehicle_no": "vehicle number or blank",
  "bank": "bank name or blank",
  "want_amt": number or null,
  "paid_amt": number or null,
  "short_reason": "TOLL/OIL/MAINTENANCE/POLICE FINE/BORDER/HOLDING/SALARY ADV/ENTERTAINMENT/OTHER",
  "expense_reason": "full description with route",
  "sites": "K4/K5/K6 or blank",
  "vendor": "vendor name or blank",
  "remarks": "notes or blank"
}`;

const COLUMNS = [
  { key: "sl",             label: "SL",            w: 40  },
  { key: "date",           label: "DATE",          w: 80  },
  { key: "time",           label: "TIME",          w: 80  },
  { key: "expense_by",     label: "PAID BY",       w: 90  },
  { key: "requested_by",   label: "REQ. BY",       w: 100 },
  { key: "vehicle_no",     label: "VEHICLE",       w: 110 },
  { key: "bank",           label: "BANK",          w: 70  },
  { key: "want_amt",       label: "WANT ₹",        w: 80  },
  { key: "paid_amt",       label: "PAID ₹",        w: 80  },
  { key: "short_reason",   label: "TYPE",          w: 110 },
  { key: "expense_reason", label: "REASON/ROUTE",  w: 220 },
  { key: "sites",          label: "SITE",          w: 55  },
  { key: "vendor",         label: "VENDOR",        w: 110 },
  { key: "remarks",        label: "REMARKS",       w: 130 },
];

const TYPE_COLORS = {
  "TOLL":          { bg: "#f59e0b22", text: "#f59e0b" },
  "OIL":           { bg: "#3b82f622", text: "#60a5fa" },
  "MAINTENANCE":   { bg: "#8b5cf622", text: "#a78bfa" },
  "POLICE FINE":   { bg: "#ef444422", text: "#f87171" },
  "BORDER":        { bg: "#ec489922", text: "#f472b6" },
  "HOLDING":       { bg: "#f9731622", text: "#fb923c" },
  "SALARY ADV":    { bg: "#10b98122", text: "#34d399" },
  "ENTERTAINMENT": { bg: "#06b6d422", text: "#22d3ee" },
  "OTHER":         { bg: "#6b728022", text: "#9ca3af" },
};

function makeId(r) {
  return `${r.date}_${r.time}_${(r.vehicle_no||"").replace(/\s/g,"")}_${r.paid_amt||0}`
    .replace(/[^a-zA-Z0-9_.~-]/g, "_");
}

function chunkLines(text, size = 250) {
  const lines = text.split("\n").filter(l => l.trim());
  const out = [];
  for (let i = 0; i < lines.length; i += size)
    out.push(lines.slice(i, i + size).join("\n"));
  return out;
}

function parseDate(str) {
  const [d, m, y] = (str || "").split(".");
  if (!d || !m || !y) return null;
  return new Date(`20${y}-${m.padStart(2,"0")}-${d.padStart(2,"0")}`);
}

export default function App() {
  const [tab, setTab]               = useState("dashboard");
  const [records, setRecords]       = useState([]);
  const [loading, setLoading]       = useState(false);
  const [progress, setProgress]     = useState({ done: 0, total: 0, added: 0, skipped: 0 });
  const [chatText, setChatText]     = useState("");
  const [fromDate, setFromDate]     = useState("");
  const [apiKey, setApiKey]         = useState("");
  const [apiKeySaved, setApiKeySaved] = useState(false);
  const [filter, setFilter]         = useState("");
  const [typeFilter, setTypeFilter] = useState("ALL");
  const [dateFrom, setDateFrom]     = useState("");
  const [dateTo, setDateTo]         = useState("");
  const [editingCell, setEditingCell] = useState(null);
  const [editValue, setEditValue]   = useState("");
  const [toast, setToast]           = useState(null);
  const fileRef = useRef();

  useEffect(() => {
    (async () => {
      try {
        const res = await storage.get(STORAGE_KEY);
        if (res?.value) setRecords(JSON.parse(res.value));
      } catch {}
      try {
        const s = await storage.get(SETTINGS_KEY);
        if (s?.value) {
          const sj = JSON.parse(s.value);
          if (sj.apiKey)   { setApiKey(sj.apiKey); setApiKeySaved(true); }
          if (sj.fromDate)   setFromDate(sj.fromDate);
        }
      } catch {}
    })();
  }, []);

  const saveRecords = async (recs) => {
    try { await storage.set(STORAGE_KEY, JSON.stringify(recs)); } catch {}
  };

  const showToast = (msg, type = "success") => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 4500);
  };

  const handleSaveSettings = async () => {
    try {
      await storage.set(SETTINGS_KEY, JSON.stringify({ apiKey, fromDate }));
      setApiKeySaved(true);
      showToast("Settings saved ✓");
    } catch { showToast("Failed to save", "error"); }
  };

  const handleClearAll = async () => {
    if (!window.confirm(`Delete ALL ${records.length} expense records? This cannot be undone.`)) return;
    setRecords([]);
    try { await storage.delete(STORAGE_KEY); } catch {}
    showToast("All records cleared");
  };

  const handleParse = useCallback(async () => {
    if (!chatText.trim()) return showToast("Please upload or paste a chat file first", "error");
    if (!apiKey.trim())   return showToast("Add your Anthropic API key in Settings first", "error");
    setLoading(true);
    setTab("upload");

    let text = chatText;
    if (fromDate) {
      const cutoff = new Date(fromDate);
      text = chatText.split("\n").filter(line => {
        const m = line.match(/\[(\d+)\/(\d+)\/(\d+),/);
        if (!m) return true;
        const [, mo, d, y] = m;
        return new Date(`20${y}-${mo.padStart(2,"0")}-${d.padStart(2,"0")}`) >= cutoff;
      }).join("\n");
    }

    const chunks = chunkLines(text, 250);
    setProgress({ done: 0, total: chunks.length, added: 0, skipped: 0 });
    const existingIds = new Set(records.map(r => r._id));
    let allNew = [], skipped = 0;

    for (let i = 0; i < chunks.length; i++) {
      try {
        const resp = await fetch("https://api.anthropic.com/v1/messages", {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "x-api-key": apiKey,
            "anthropic-version": "2023-06-01",
          },
          body: JSON.stringify({
            model: "claude-sonnet-4-20250514",
            max_tokens: 4000,
            system: SYSTEM_PROMPT,
            messages: [{ role: "user", content: `Extract expense records from this WhatsApp chat:\n\n${chunks[i]}` }],
          }),
        });
        const data = await resp.json();
        const raw = (data.content?.[0]?.text || "[]").replace(/```json|```/g,"").trim();
        const parsed = JSON.parse(raw);
        for (const r of parsed) {
          const id = makeId(r);
          if (existingIds.has(id)) { skipped++; continue; }
          existingIds.add(id);
          allNew.push({ ...r, _id: id });
        }
      } catch {}
      setProgress(p => ({ ...p, done: i + 1, added: allNew.length, skipped }));
    }

    const merged = [...records, ...allNew];
    setRecords(merged);
    await saveRecords(merged);
    setLoading(false);
    showToast(`✓ ${allNew.length} new records added, ${skipped} duplicates skipped`);
    if (allNew.length > 0) setTimeout(() => setTab("records"), 1500);
  }, [chatText, apiKey, fromDate, records]);

  const startEdit = (id, key, val) => { setEditingCell({ id, key }); setEditValue(String(val ?? "")); };
  const commitEdit = async () => {
    if (!editingCell) return;
    const updated = records.map(r =>
      r._id === editingCell.id ? { ...r, [editingCell.key]: editValue } : r
    );
    setRecords(updated);
    await saveRecords(updated);
    setEditingCell(null);
  };

  const handleDelete = async (id) => {
    const updated = records.filter(r => r._id !== id);
    setRecords(updated);
    await saveRecords(updated);
    showToast("Record deleted");
  };

  const handleAddRow = async () => {
    const newRec = {
      _id: `manual_${Date.now()}`,
      date: "", time: "", expense_by: "", requested_by: "",
      vehicle_no: "", bank: "", want_amt: null, paid_amt: null,
      short_reason: "OTHER", expense_reason: "", sites: "", vendor: "", remarks: ""
    };
    const updated = [...records, newRec];
    setRecords(updated);
    await saveRecords(updated);
  };

  const filtered = records.filter(r => {
    if (typeFilter !== "ALL" && r.short_reason !== typeFilter) return false;
    if (dateFrom) { const d = parseDate(r.date); if (d && d < new Date(dateFrom)) return false; }
    if (dateTo)   { const d = parseDate(r.date); if (d && d > new Date(dateTo))   return false; }
    if (filter) {
      const q = filter.toLowerCase();
      if (!Object.values(r).some(v => String(v ?? "").toLowerCase().includes(q))) return false;
    }
    return true;
  });

  const totals = filtered.reduce((a, r) => ({
    want: a.want + (Number(r.want_amt) || 0),
    paid: a.paid + (Number(r.paid_amt) || 0),
  }), { want: 0, paid: 0 });

  const now = new Date();
  const thisMonth = records.filter(r => {
    const d = parseDate(r.date);
    return d && d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
  });
  const stats = {
    totalPaid:  thisMonth.reduce((a, r) => a + (Number(r.paid_amt)||0), 0),
    totalToll:  thisMonth.filter(r=>r.short_reason==="TOLL").reduce((a,r)=>a+(Number(r.paid_amt)||0),0),
    totalOil:   thisMonth.filter(r=>r.short_reason==="OIL").reduce((a,r)=>a+(Number(r.paid_amt)||0),0),
    totalMaint: thisMonth.filter(r=>r.short_reason==="MAINTENANCE").reduce((a,r)=>a+(Number(r.paid_amt)||0),0),
    totalFine:  thisMonth.filter(r=>r.short_reason==="POLICE FINE").reduce((a,r)=>a+(Number(r.paid_amt)||0),0),
    count: thisMonth.length, allCount: records.length,
  };

  const typeBreakdown = Object.entries(
    records.reduce((a, r) => { const t=r.short_reason||"OTHER"; a[t]=(a[t]||0)+(Number(r.paid_amt)||0); return a; }, {})
  ).sort((a,b) => b[1]-a[1]);
  const maxBreakdown = Math.max(...typeBreakdown.map(x=>x[1]), 1);

  const exportExcel = () => {
    const wsData = [
      ["SL NO.","DATE","EXPENSE DONE BY WHOM","TELLING BY WHOM FOR EXPENSE",
       "VEHICLE NO.","BANK","TIME","EXPENSE REASON (FULL BRIEF)",
       "WANT AMT.","PAID AMT.","SHORT REASON","SITES","VENDOR","REMARKS"],
      ...filtered.map((r,i) => [i+1,r.date,r.expense_by,r.requested_by,
        r.vehicle_no,r.bank,r.time,r.expense_reason,
        r.want_amt,r.paid_amt,r.short_reason,r.sites,r.vendor,r.remarks])
    ];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    ws["!cols"] = [6,10,14,18,12,8,8,35,10,10,12,6,14,18].map(w=>({wch:w}));
    const wb = XLSX.utils.book_new();
    const monthName = now.toLocaleString("en-IN",{month:"short",year:"2-digit"}).replace(" ","'").toUpperCase();
    XLSX.utils.book_append_sheet(wb, ws, monthName);
    XLSX.writeFile(wb, `Taxamicus_${monthName}.xlsx`);
    showToast("Excel downloaded ✓");
  };

  const uniqueTypes = ["ALL", ...Object.keys(TYPE_COLORS).filter(t => records.some(r=>r.short_reason===t))];

  const S = {
    app: { minHeight:"100vh", background:"#080b11", color:"#e2e8f0",
           fontFamily:"'DM Mono','JetBrains Mono','Courier New',monospace", fontSize:12 },
    nav: { background:"#0d1117", borderBottom:"1px solid #161b22",
           display:"flex", alignItems:"center", padding:"0 20px", height:52, gap:0 },
    tabBtn: (a) => ({ padding:"0 16px", height:52, background:"none", border:"none",
      borderBottom: a?"2px solid #f59e0b":"2px solid transparent",
      color: a?"#f59e0b":"#6b7280", cursor:"pointer", fontSize:11,
      letterSpacing:1, fontFamily:"inherit", fontWeight: a?700:400 }),
    page: { padding:"20px 22px", maxWidth:1400, margin:"0 auto" },
    card: { background:"#0d1117", border:"1px solid #161b22", borderRadius:10, padding:16 },
    input: { background:"#161b22", border:"1px solid #21262d", borderRadius:6,
             padding:"7px 12px", color:"#e2e8f0", fontSize:11, fontFamily:"inherit" },
    btn: (bg="#f59e0b",fg="#000") => ({ background:bg, color:fg, border:"none",
      borderRadius:6, padding:"8px 16px", fontSize:11, cursor:"pointer",
      fontWeight:700, letterSpacing:1, fontFamily:"inherit" }),
    btnOut: { background:"none", color:"#6b7280", border:"1px solid #21262d",
              borderRadius:6, padding:"7px 14px", fontSize:11,
              cursor:"pointer", fontFamily:"inherit" },
  };

  return (
    <div style={S.app}>
      {toast && (
        <div style={{
          position:"fixed", top:16, right:16, zIndex:9999,
          background: toast.type==="error"?"#450a0a":"#052e16",
          border:`1px solid ${toast.type==="error"?"#ef4444":"#16a34a"}`,
          borderRadius:8, padding:"10px 18px", fontSize:12, color:"#e2e8f0",
          boxShadow:"0 4px 24px #000a", maxWidth:380, lineHeight:1.5,
        }}>{toast.msg}</div>
      )}

      <nav style={S.nav}>
        <div style={{ display:"flex", alignItems:"center", gap:10, marginRight:28 }}>
          <div style={{ width:32, height:32, background:"#f59e0b", borderRadius:6,
                        display:"flex", alignItems:"center", justifyContent:"center", fontSize:16 }}>🚚</div>
          <div>
            <div style={{ fontSize:13, fontWeight:700, color:"#f59e0b", letterSpacing:2 }}>TAXAMICUS</div>
            <div style={{ fontSize:8, color:"#374151", letterSpacing:2 }}>EXPENSE AGENT</div>
          </div>
        </div>
        {[["dashboard","📊 DASHBOARD"],["records","📋 RECORDS"],["upload","⚡ PROCESS"],["settings","⚙ SETTINGS"]].map(([id,label])=>(
          <button key={id} style={S.tabBtn(tab===id)} onClick={()=>setTab(id)}>{label}</button>
        ))}
        <div style={{ marginLeft:"auto", display:"flex", gap:8, alignItems:"center" }}>
          {records.length > 0 && <>
            <span style={{ fontSize:10, color:"#374151" }}>{records.length} RECORDS</span>
            <button onClick={exportExcel} style={S.btn("#16a34a","#fff")}>⬇ EXCEL</button>
          </>}
        </div>
      </nav>

      {/* DASHBOARD */}
      {tab==="dashboard" && (
        <div style={S.page}>
          <p style={{ fontSize:10, color:"#374151", letterSpacing:2, marginBottom:16 }}>
            THIS MONTH — {now.toLocaleString("en-IN",{month:"long",year:"numeric"}).toUpperCase()}
          </p>
          <div style={{ display:"flex", gap:12, flexWrap:"wrap", marginBottom:20 }}>
            {[
              ["TOTAL SPENT",  `₹${stats.totalPaid.toLocaleString("en-IN")}`,  "#f59e0b", `${stats.count} transactions`],
              ["TOLL",         `₹${stats.totalToll.toLocaleString("en-IN")}`,  "#60a5fa", "FASTag recharges"],
              ["OIL",          `₹${stats.totalOil.toLocaleString("en-IN")}`,   "#a78bfa", "Fuel expenses"],
              ["MAINTENANCE",  `₹${stats.totalMaint.toLocaleString("en-IN")}`, "#34d399", "Repair & service"],
              ["POLICE FINES", `₹${stats.totalFine.toLocaleString("en-IN")}`,  "#f87171", "Fines & challan"],
            ].map(([label,val,color,sub])=>(
              <div key={label} style={{ background:"#0d1117", border:`1px solid ${color}33`,
                borderRadius:10, padding:"14px 18px", flex:1, minWidth:140 }}>
                <div style={{ fontSize:9, letterSpacing:2, color:"#6b7280", marginBottom:6 }}>{label}</div>
                <div style={{ fontSize:22, fontWeight:700, color }}>{val}</div>
                <div style={{ fontSize:10, color:"#374151", marginTop:4 }}>{sub}</div>
              </div>
            ))}
          </div>
          <div style={{ display:"flex", gap:16, flexWrap:"wrap" }}>
            <div style={{ ...S.card, flex:2, minWidth:280 }}>
              <p style={{ fontSize:9, letterSpacing:2, color:"#6b7280", margin:"0 0 14px" }}>ALL-TIME BREAKDOWN</p>
              {typeBreakdown.length===0
                ? <p style={{ color:"#374151", fontSize:11 }}>Process a chat to see data.</p>
                : typeBreakdown.map(([type,amt])=>(
                  <div key={type} style={{ marginBottom:10 }}>
                    <div style={{ display:"flex", justifyContent:"space-between", marginBottom:3 }}>
                      <span style={{ color:TYPE_COLORS[type]?.text||"#9ca3af", fontSize:10, letterSpacing:1 }}>{type}</span>
                      <span style={{ color:"#e2e8f0", fontSize:10 }}>₹{amt.toLocaleString("en-IN")}</span>
                    </div>
                    <div style={{ height:4, background:"#161b22", borderRadius:2 }}>
                      <div style={{ height:"100%", borderRadius:2, background:TYPE_COLORS[type]?.text||"#9ca3af",
                                    width:`${(amt/maxBreakdown)*100}%` }} />
                    </div>
                  </div>
                ))
              }
            </div>
            <div style={{ ...S.card, flex:1, minWidth:180 }}>
              <p style={{ fontSize:9, letterSpacing:2, color:"#6b7280", margin:"0 0 14px" }}>QUICK STATS</p>
              {[
                ["All-time records", stats.allCount],
                ["This month",       stats.count],
                ["Avg/day this month", stats.count>0?`₹${Math.round(stats.totalPaid/now.getDate()).toLocaleString("en-IN")}`:"—"],
                ["Top expense type", typeBreakdown[0]?.[0]||"—"],
              ].map(([k,v])=>(
                <div key={k} style={{ display:"flex", justifyContent:"space-between",
                  padding:"8px 0", borderBottom:"1px solid #161b22" }}>
                  <span style={{ color:"#6b7280", fontSize:11 }}>{k}</span>
                  <span style={{ color:"#e2e8f0", fontWeight:700, fontSize:11 }}>{v}</span>
                </div>
              ))}
              <button onClick={()=>setTab("upload")} style={{ ...S.btn(), width:"100%", marginTop:16 }}>
                ⚡ PROCESS CHAT
              </button>
            </div>
          </div>
        </div>
      )}

      {/* RECORDS */}
      {tab==="records" && (
        <div style={S.page}>
          <div style={{ display:"flex", gap:8, marginBottom:12, flexWrap:"wrap", alignItems:"center" }}>
            <input value={filter} onChange={e=>setFilter(e.target.value)}
              placeholder="🔍 Search vehicle, vendor, reason..."
              style={{ ...S.input, width:240 }} />
            <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)}
              style={{ ...S.input, width:130 }} title="From date" />
            <span style={{ color:"#374151", fontSize:10 }}>TO</span>
            <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)}
              style={{ ...S.input, width:130 }} title="To date" />
            <div style={{ display:"flex", gap:5, flexWrap:"wrap" }}>
              {uniqueTypes.map(t=>(
                <button key={t} onClick={()=>setTypeFilter(t)} style={{
                  background: typeFilter===t?(TYPE_COLORS[t]?.bg||"#f59e0b22"):"none",
                  color: typeFilter===t?(TYPE_COLORS[t]?.text||"#f59e0b"):"#4b5563",
                  border:`1px solid ${typeFilter===t?(TYPE_COLORS[t]?.text||"#f59e0b"):"#21262d"}`,
                  borderRadius:5, padding:"5px 10px", fontSize:10,
                  cursor:"pointer", fontFamily:"inherit", fontWeight:600, letterSpacing:1,
                }}>{t}</button>
              ))}
            </div>
            <button onClick={handleAddRow} style={{ ...S.btnOut, marginLeft:"auto" }}>+ ADD ROW</button>
            <button onClick={exportExcel} style={S.btn("#16a34a","#fff")}>⬇ EXCEL</button>
          </div>

          <div style={{ overflowX:"auto", border:"1px solid #161b22", borderRadius:8 }}>
            <table style={{ width:"100%", borderCollapse:"collapse" }}>
              <thead>
                <tr style={{ background:"#0d1117", borderBottom:"2px solid #21262d" }}>
                  {COLUMNS.map(c=>(
                    <th key={c.key} style={{ padding:"9px 10px", textAlign:"left", fontSize:9,
                      color:"#f59e0b", letterSpacing:1.5, whiteSpace:"nowrap",
                      minWidth:c.w, fontWeight:700 }}>{c.label}</th>
                  ))}
                  <th style={{ padding:"9px 10px", fontSize:9, color:"#f59e0b" }}>✕</th>
                </tr>
              </thead>
              <tbody>
                {filtered.length===0
                  ? <tr><td colSpan={COLUMNS.length+1} style={{ textAlign:"center", padding:40, color:"#374151" }}>
                      No records match your filters
                    </td></tr>
                  : filtered.map((row,idx)=>(
                    <tr key={row._id} style={{ background:idx%2===0?"#0a0e15":"#080b11",
                      borderBottom:"1px solid #0d1117" }}>
                      <td style={{ padding:"7px 10px", color:"#374151" }}>{idx+1}</td>
                      {COLUMNS.slice(1).map(col=>{
                        const isEditing = editingCell?.id===row._id && editingCell?.key===col.key;
                        const val = row[col.key];
                        const isAmt  = col.key==="want_amt"||col.key==="paid_amt";
                        const isType = col.key==="short_reason";
                        return (
                          <td key={col.key} onDoubleClick={()=>startEdit(row._id,col.key,val)}
                            style={{ padding:"5px 10px", maxWidth:col.w, overflow:"hidden",
                              whiteSpace:col.key==="expense_reason"?"normal":"nowrap",
                              textOverflow:"ellipsis", cursor:"text" }}>
                            {isEditing
                              ? <input autoFocus value={editValue}
                                  onChange={e=>setEditValue(e.target.value)}
                                  onBlur={commitEdit}
                                  onKeyDown={e=>e.key==="Enter"&&commitEdit()}
                                  style={{ ...S.input, width:"100%", padding:"2px 6px" }} />
                              : isType
                              ? <span style={{ background:TYPE_COLORS[val]?.bg||"#6b728022",
                                  color:TYPE_COLORS[val]?.text||"#9ca3af",
                                  padding:"2px 8px", borderRadius:4, fontSize:10,
                                  fontWeight:700, letterSpacing:0.5, whiteSpace:"nowrap" }}>{val||"—"}</span>
                              : <span style={{ color:isAmt?(col.key==="paid_amt"?"#34d399":"#94a3b8"):"#e2e8f0",
                                  fontWeight:isAmt?700:400 }} title={String(val??"")}>
                                  {isAmt?(val?`₹${Number(val).toLocaleString("en-IN")}`:"—"):(val||"—")}
                                </span>
                            }
                          </td>
                        );
                      })}
                      <td style={{ padding:"5px 10px" }}>
                        <button onClick={()=>handleDelete(row._id)}
                          style={{ background:"none", border:"none", color:"#374151",
                                   cursor:"pointer", fontSize:13, padding:2 }}>✕</button>
                      </td>
                    </tr>
                  ))
                }
              </tbody>
              <tfoot>
                <tr style={{ background:"#0d1117", borderTop:"2px solid #21262d" }}>
                  {COLUMNS.map(c=>(
                    <td key={c.key} style={{ padding:"9px 10px", fontSize:11, fontWeight:700 }}>
                      {c.key==="sl"       ? <span style={{ color:"#6b7280" }}>{filtered.length} rows</span>
                     : c.key==="want_amt" ? <span style={{ color:"#94a3b8" }}>₹{totals.want.toLocaleString("en-IN")}</span>
                     : c.key==="paid_amt" ? <span style={{ color:"#34d399" }}>₹{totals.paid.toLocaleString("en-IN")}</span>
                     : ""}
                    </td>
                  ))}
                  <td />
                </tr>
              </tfoot>
            </table>
          </div>
          <p style={{ fontSize:10, color:"#21262d", marginTop:6 }}>💡 Double-click any cell to edit inline</p>
        </div>
      )}

      {/* UPLOAD */}
      {tab==="upload" && (
        <div style={{ ...S.page, maxWidth:740 }}>
          <div style={S.card}>
            <p style={{ fontSize:10, letterSpacing:2, color:"#6b7280", margin:"0 0 16px" }}>
              PROCESS WHATSAPP CHAT EXPORT
            </p>

            {!apiKeySaved && (
              <div style={{ background:"#450a0a", border:"1px solid #ef4444",
                borderRadius:6, padding:"10px 14px", marginBottom:14, fontSize:11, color:"#f87171" }}>
                ⚠ No API key set.{" "}
                <button onClick={()=>setTab("settings")}
                  style={{ background:"none", border:"none", color:"#f59e0b",
                           cursor:"pointer", fontSize:11, padding:0, fontFamily:"inherit" }}>
                  Go to Settings →
                </button>
              </div>
            )}

            <label style={{ fontSize:10, letterSpacing:1, color:"#6b7280", display:"block", marginBottom:6 }}>
              SKIP MESSAGES BEFORE DATE (saves API cost — set once, reuse daily)
            </label>
            <div style={{ display:"flex", gap:10, alignItems:"center", marginBottom:16 }}>
              <input type="date" value={fromDate} onChange={e=>setFromDate(e.target.value)}
                style={{ ...S.input, width:180 }} />
              {fromDate && <span style={{ fontSize:10, color:"#34d399" }}>
                Only from {new Date(fromDate).toLocaleDateString("en-IN")}
              </span>}
            </div>

            <label style={{ fontSize:10, letterSpacing:1, color:"#6b7280", display:"block", marginBottom:6 }}>
              UPLOAD _chat.txt
            </label>
            <label style={{ display:"inline-flex", alignItems:"center", gap:8,
              background:"#161b22", border:"1px dashed #21262d",
              borderRadius:6, padding:"8px 16px", cursor:"pointer",
              color:"#6b7280", fontSize:11, marginBottom:4 }}>
              📂 Choose File
              <input ref={fileRef} type="file" accept=".txt"
                onChange={e=>{
                  const f=e.target.files[0]; if(!f) return;
                  const r=new FileReader();
                  r.onload=ev=>setChatText(ev.target.result);
                  r.readAsText(f,"utf-8");
                }} style={{ display:"none" }} />
            </label>
            {chatText && <span style={{ fontSize:10, color:"#34d399", marginLeft:8 }}>
              ✓ {chatText.split("\n").length.toLocaleString()} lines loaded
            </span>}

            <label style={{ fontSize:10, letterSpacing:1, color:"#6b7280", display:"block", margin:"14px 0 6px" }}>
              OR PASTE CHAT TEXT
            </label>
            <textarea value={chatText} onChange={e=>setChatText(e.target.value)}
              placeholder="Paste WhatsApp exported chat here..."
              style={{ ...S.input, width:"100%", height:120, resize:"vertical",
                       boxSizing:"border-box", display:"block" }} />

            {loading && (
              <div style={{ marginTop:14 }}>
                <div style={{ display:"flex", justifyContent:"space-between", marginBottom:5,
                               fontSize:10, color:"#6b7280" }}>
                  <span>Chunk {progress.done} / {progress.total}</span>
                  <span style={{ color:"#34d399" }}>+{progress.added} new · {progress.skipped} dupes skipped</span>
                </div>
                <div style={{ height:6, background:"#161b22", borderRadius:3 }}>
                  <div style={{ height:"100%", background:"#f59e0b", borderRadius:3,
                    width:`${progress.total>0?(progress.done/progress.total)*100:0}%`,
                    transition:"width 0.4s" }} />
                </div>
              </div>
            )}

            <div style={{ marginTop:16, display:"flex", gap:10 }}>
              <button onClick={handleParse} disabled={loading||!chatText.trim()} style={{
                ...S.btn(loading?"#1f2937":"#f59e0b", loading?"#4b5563":"#000"),
                cursor:loading?"not-allowed":"pointer", padding:"10px 28px", fontSize:12,
              }}>
                {loading?"⚙ PROCESSING...":"⚡ EXTRACT EXPENSES"}
              </button>
              {chatText && !loading &&
                <button onClick={()=>setChatText("")} style={S.btnOut}>✕ CLEAR</button>}
            </div>

            <div style={{ marginTop:20, padding:"12px 14px", background:"#080b11",
              borderRadius:6, border:"1px solid #161b22", fontSize:10, color:"#374151", lineHeight:1.9 }}>
              <strong style={{ color:"#6b7280" }}>DAILY WORKFLOW:</strong><br/>
              1. Export WhatsApp group (tap ··· → More → Export Chat → Without Media)<br/>
              2. Upload the _chat.txt file here every day<br/>
              3. Set "skip before date" = your group start date — duplicates auto-skipped<br/>
              4. Review extracted records in the Records tab<br/>
              5. Export to Excel anytime with one click
            </div>
          </div>
        </div>
      )}

      {/* SETTINGS */}
      {tab==="settings" && (
        <div style={{ ...S.page, maxWidth:560 }}>
          <div style={S.card}>
            <p style={{ fontSize:10, letterSpacing:2, color:"#6b7280", margin:"0 0 20px" }}>SETTINGS</p>

            <label style={{ fontSize:10, letterSpacing:1, color:"#6b7280", display:"block", marginBottom:6 }}>
              ANTHROPIC API KEY
            </label>
            <input type="password" value={apiKey}
              onChange={e=>{setApiKey(e.target.value);setApiKeySaved(false);}}
              placeholder="sk-ant-api03-..."
              style={{ ...S.input, width:"100%", boxSizing:"border-box", marginBottom:6 }} />
            <p style={{ fontSize:10, color:"#374151", margin:"0 0 18px" }}>
              Get at console.anthropic.com → API Keys. Stored in this browser only.
              ~₹1-3 per full chat export.
            </p>

            <label style={{ fontSize:10, letterSpacing:1, color:"#6b7280", display:"block", marginBottom:6 }}>
              DEFAULT "SKIP BEFORE" DATE
            </label>
            <input type="date" value={fromDate} onChange={e=>setFromDate(e.target.value)}
              style={{ ...S.input, marginBottom:6 }} />
            <p style={{ fontSize:10, color:"#374151", margin:"0 0 20px" }}>
              Set to your group creation date. Daily uploads will only process newer messages.
            </p>

            <div style={{ display:"flex", gap:10, alignItems:"center", marginBottom:32 }}>
              <button onClick={handleSaveSettings} style={S.btn()}>💾 SAVE SETTINGS</button>
              {apiKeySaved && <span style={{ fontSize:10, color:"#34d399" }}>✓ Saved</span>}
            </div>

            <div style={{ borderTop:"1px solid #161b22", paddingTop:20 }}>
              <p style={{ fontSize:9, letterSpacing:2, color:"#ef4444", marginBottom:10 }}>DANGER ZONE</p>
              <button onClick={handleClearAll}
                style={{ ...S.btn("#450a0a","#f87171"), border:"1px solid #ef444466" }}>
                🗑 DELETE ALL {records.length} RECORDS
              </button>
              <p style={{ fontSize:10, color:"#374151", marginTop:6 }}>
                Permanently deletes all stored expense records from this browser.
              </p>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
