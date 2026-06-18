import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

const C = {
  bg: "#0B0F1A",
  surface: "#131929",
  card: "#1A2236",
  border: "#242E45",
  accent: "#3B82F6",
  accentDim: "#1D3461",
  warn: "#F59E0B",
  warnDim: "#2D2008",
  success: "#10B981",
  successDim: "#052E1C",
  danger: "#EF4444",
  dangerDim: "#2A0A0A",
  text: "#E8EDF5",
  textMuted: "#6B7A99",
  textDim: "#3D4E6B",
};

function excelDateToString(val) {
  if (!val || val === "Marked NA" || val === "NA" || val === "na") return "";
  if (typeof val === "number" && val > 40000 && val < 60000) {
    const date = new Date(Math.round((val - 25569) * 86400 * 1000));
    return date.toLocaleDateString("en-IN", { day: "2-digit", month: "short", year: "numeric" });
  }
  return String(val);
}

function cleanVal(val) {
  if (val === null || val === undefined) return "";
  const s = String(val).trim();
  if (["marked na", "na", "n/a", "nq", "0", "none"].includes(s.toLowerCase())) return "";
  return s;
}

function parseFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });
        let sheetName = wb.SheetNames.find(n => n.toLowerCase().includes("marketing")) || wb.SheetNames[0];
        const ws = wb.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        resolve(rows);
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

async function callClaude(systemPrompt, userContent) {
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: "claude-sonnet-4-6",
      max_tokens: 8000,
      system: systemPrompt,
      messages: [{ role: "user", content: userContent }],
    }),
  });
  const data = await res.json();
  if (data.error) throw new Error(data.error.message);
  return data.content.map(b => b.text || "").join("");
}

async function processData(rawRows, onStep) {
  onStep("Reading file structure...");

  const slim = rawRows.map((r, i) => {
    const keys = Object.keys(r);
    const schemeKeys = keys.filter(k => k.includes("Name of the Scheme"));
    const compKeys = keys.filter(k => k.includes("Name of the Competitor"));
    const detailKeys = keys.filter(k => k.includes("Details of the Scheme"));

    const colMap = (...search) => {
      for (const s of search) {
        const found = keys.find(k => k.toLowerCase().includes(s.toLowerCase()));
        if (found) return cleanVal(r[found]);
      }
      return "";
    };

    return {
      idx: i,
      store: colMap("Assigned To"),
      storeCode: colMap("Assigned Details"),
      city: colMap("CITY"),
      state: colMap("STATE"),
      region: colMap("REGION"),
      grade: colMap("Store Classification"),
      comp1: cleanVal(r[compKeys[0]] || ""),
      scheme1: cleanVal(r[schemeKeys[0]] || ""),
      details1: cleanVal(r[detailKeys[0]] || ""),
      comp2: cleanVal(r[compKeys[1]] || ""),
      scheme2: cleanVal(r[schemeKeys[1]] || ""),
      details2: cleanVal(r[detailKeys[1]] || ""),
      comp3: cleanVal(r[compKeys[2]] || ""),
      scheme3: cleanVal(r[schemeKeys[2]] || ""),
      details3: cleanVal(r[detailKeys[2]] || ""),
      promoAct: colMap("New Promotional Activities"),
      promoMed: colMap("Promotional Mediums"),
      newStore: colMap("Any new store coming up"),
      newStoreName: colMap("Share new store coming up Name"),
      floors: colMap("No of Floors"),
      parking: colMap("Is parking available"),
      location: colMap("Please mention the location"),
      distance: colMap("Approximate distance"),
      size: colMap("Approximate size"),
      openingDate: excelDateToString(
        r[Object.keys(r).find(k => k.includes("Approximate opening date")) || ""] || ""
      ),
      storeType: colMap("Type of Store"),
      promoNewStore: colMap("Any promotional activity started by the new store"),
      branding: colMap("Branding collaterals"),
      hoardings: colMap("No. of hoardings"),
      catName: colMap("Name of the New Category"),
      convenience: colMap("How convenient"),
      completion: colMap("Completion Percentage"),
    };
  });

  onStep("Sending to AI for cleaning & analysis...");

  const SYSTEM = `You are a retail market intelligence data processor for Baazar Retail (Indian fashion/value retail). You receive raw competitor survey data from store managers.

Clean each row: standardize competitor names (e.g. "M baazar"→"M Baazar", "style baazar"→"Style Baazar", "Reliance trends"→"Reliance Trends"), remove filler like "ok","done","attached","same", make scheme names concise and properly capitalized.

Flag suspicious rows with a reason if: all 3 competitors are blank/NA/Others; opening date looks like raw Excel serial; completion is 0; same competitor listed 2-3 times.

Also identify top 3 competitors and most common scheme type.

Return ONLY valid JSON:
{
  "rows": [...cleaned rows with same fields],
  "flags": [{"idx": number, "store": string, "reason": string}],
  "topCompetitors": ["Name1","Name2","Name3"],
  "topSchemeType": "string"
}`;

  const chunkSize = 60;
  let allRows = [];
  let allFlags = [];
  let topCompetitors = [];
  let topSchemeType = "";

  for (let i = 0; i < slim.length; i += chunkSize) {
    const chunk = slim.slice(i, i + chunkSize);
    onStep(`AI processing rows ${i + 1}–${Math.min(i + chunkSize, slim.length)} of ${slim.length}...`);
    try {
      const result = await callClaude(SYSTEM, JSON.stringify(chunk));
      const clean = result.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      allRows = allRows.concat(parsed.rows || chunk);
      allFlags = allFlags.concat((parsed.flags || []).map(f => ({ ...f, idx: f.idx + i })));
      if (parsed.topCompetitors?.length && parsed.topCompetitors.length > topCompetitors.length) {
       topCompetitors = parsed.topCompetitors;
}
if (parsed.topSchemeType && !topSchemeType) topSchemeType = parsed.topSchemeType;
    } catch {
      allRows = allRows.concat(chunk);
    }
  }

  onStep("Building preview...");
  return { rows: allRows, flags: allFlags, topCompetitors, topSchemeType };
}

function buildSheets(rows) {
  const newStoreRows = rows.filter(r => r.newStore && r.newStore.toLowerCase() === "yes");

  // Sheet 2 — Transposed new store alerts
  const s2Template = {
    "State": r => r.state,
    "Store Name": r => r.store,
    "Store Code": r => r.storeCode,
    "Competitor Store Name": r => r.newStoreName,
    "No. of Floors": r => r.floors,
    "Parking Available": r => r.parking,
    "Location": r => r.location,
    "Distance from Our Store": r => r.distance,
    "Size (Sq. Ft.)": r => r.size,
    "Approx. Opening Date": r => r.openingDate,
    "Store Type": r => r.storeType,
    "Promo by New Store": r => r.promoNewStore,
    "Location Convenience": r => r.convenience,
  };

  const sheet2 = Object.keys(s2Template).map(field => {
    const obj = { "Field": field };
    newStoreRows.forEach((r, i) => {
      obj[`Store ${i + 1}: ${r.store}`] = s2Template[field](r) || "";
    });
    return obj;
  });

  // Sheet 3 — Full marketing data
  const sheet3 = rows.map(r => ({
    "Store Name": r.store,
    "Store Code": r.storeCode,
    "City": r.city,
    "State": r.state,
    "Region": r.region,
    "Classification": r.grade,
    "Competitor 1": r.comp1,
    "Scheme 1": r.scheme1,
    "Scheme 1 Details": r.details1,
    "Competitor 2": r.comp2,
    "Scheme 2": r.scheme2,
    "Scheme 2 Details": r.details2,
    "Competitor 3": r.comp3,
    "Scheme 3": r.scheme3,
    "Scheme 3 Details": r.details3,
    "Promo Activities": r.promoAct,
    "Promo Mediums": r.promoMed,
    "New Store Nearby": r.newStore,
    "New Store Name": r.newStoreName,
    "Branding/Collaterals": r.branding,
    "Hoardings Nearby": r.hoardings,
    "New Category": r.catName,
  }));

  return { sheet2, sheet3 };
}

function downloadExcel(sheet2, sheet3) {
  const wb = XLSX.utils.book_new();

  const addSheet = (data, name) => {
    const ws = XLSX.utils.json_to_sheet(
      data.length ? data : [{ "Note": "No data available" }]
    );
    ws["!cols"] = Object.keys(data[0] || {}).map(() => ({ wch: 24 }));
    XLSX.utils.book_append_sheet(wb, ws, name);
  };

  addSheet(sheet2, "New Store Alerts (Transposed)");
  addSheet(sheet3, "Marketing Data");
  XLSX.writeFile(wb, "MarketLens_Report.xlsx");
}

function SummaryCard({ label, value, sub, color }) {
  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 10, padding: "16px 20px", flex: 1, minWidth: 140 }}>
      <div style={{ fontSize: 11, color: C.textMuted, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>{label}</div>
      <div style={{ fontSize: 26, fontWeight: 700, color: color || C.accent, lineHeight: 1 }}>{value}</div>
      {sub && <div style={{ fontSize: 12, color: C.textMuted, marginTop: 6 }}>{sub}</div>}
    </div>
  );
}

function SheetPreview({ data, flaggedIdxs, onEdit }) {
  if (!data || data.length === 0) {
    return <div style={{ padding: 40, textAlign: "center", color: C.textMuted }}>No data for this sheet.</div>;
  }
  const cols = Object.keys(data[0]);
  return (
    <div style={{ overflowX: "auto", overflowY: "auto", maxHeight: 420, borderRadius: 8, border: `1px solid ${C.border}` }}>
      <table style={{ borderCollapse: "collapse", width: "100%", fontSize: 12, fontFamily: "monospace" }}>
        <thead>
          <tr style={{ position: "sticky", top: 0, zIndex: 2 }}>
            {cols.map(col => (
              <th key={col} style={{
                background: C.accentDim, color: C.accent, padding: "8px 12px",
                whiteSpace: "nowrap", fontWeight: 600, textAlign: "left",
                borderBottom: `2px solid ${C.accent}`, borderRight: `1px solid ${C.border}`,
                fontSize: 11, letterSpacing: "0.04em"
              }}>{col}</th>
            ))}
          </tr>
          
        </thead>
        <tbody>
          {data.map((row, ri) => {
            const isFlagged = flaggedIdxs && flaggedIdxs.has(ri);
            return (
              <tr key={ri} style={{ background: isFlagged ? C.warnDim : (ri % 2 === 0 ? C.surface : C.card) }}>
                {cols.map(col => (
                  <td key={col} style={{
                    padding: "6px 10px", borderRight: `1px solid ${C.border}`,
                    borderBottom: `1px solid ${C.border}`,
                    color: isFlagged ? C.warn : C.text,
                    whiteSpace: "nowrap", minWidth: 120, overflow: "hidden"
                  }}>
                    <input
                      defaultValue={row[col] || ""}
                      onChange={e => onEdit(ri, col, e.target.value)}
                      style={{
                        background: "transparent", border: "none", outline: "none",
                        color: "inherit", width: "100%", fontFamily: "monospace", fontSize: 12
                      }}
                      title={String(row[col] || "")}
                    />
                  </td>
                ))}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

export default function MarketLens() {
  const [stage, setStage] = useState("idle");
  const [steps, setSteps] = useState([]);
  const [sheets, setSheets] = useState(null);
  const [editedSheets, setEditedSheets] = useState(null);
  const [flags, setFlags] = useState([]);
  const [summary, setSummary] = useState(null);
  const [activeTab, setActiveTab] = useState(0);
  const [dragging, setDragging] = useState(false);
  const [errorMsg, setErrorMsg] = useState("");
  const fileRef = useRef();

  const addStep = useCallback((msg) => setSteps(s => [...s, msg]), []);

  const handleFile = useCallback(async (file) => {
    if (!file) return;
    setStage("processing");
    setSteps([]);
    setSheets(null);
    setFlags([]);
    setSummary(null);
    setErrorMsg("");

    try {
      addStep("Parsing file...");
      const rawRows = await parseFile(file);
      addStep(`Found ${rawRows.length} store records.`);
      const result = await processData(rawRows, addStep);
      const built = buildSheets(result.rows);
      setSheets(built);
      setEditedSheets({ sheet2: [...built.sheet2], sheet3: [...built.sheet3] });
      setFlags(result.flags || []);
      setSummary({
        total: result.rows.length,
        newStores: built.sheet2.length > 0 ? built.sheet2[0] ? Object.keys(built.sheet2[0]).length - 1 : 0 : 0,
        topCompetitors: result.topCompetitors || [],
        topScheme: result.topSchemeType || "—",
        flagged: (result.flags || []).length,
      });
      addStep("✅ Done! Preview ready below.");
      setStage("done");
    } catch (err) {
      setErrorMsg(err.message || "Something went wrong.");
      setStage("error");
    }
  }, [addStep]);

  const onDrop = useCallback((e) => {
    e.preventDefault();
    setDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  }, [handleFile]);

  const handleEdit = useCallback((sheetKey, ri, col, val) => {
    setEditedSheets(prev => {
      const updated = { ...prev };
      updated[sheetKey] = [...prev[sheetKey]];
      updated[sheetKey][ri] = { ...updated[sheetKey][ri], [col]: val };
      return updated;
    });
  }, []);

  const flaggedInSheet3 = new Set(flags.map(f => f.idx));

  const tabDefs = [
    { label: "↔ New Store Alerts (Transposed)", key: "sheet2", flagged: new Set() },
    { label: "📊 Marketing Data", key: "sheet3", flagged: flaggedInSheet3 },
  ];

  return (
    <div style={{ minHeight: "100vh", background: C.bg, color: C.text, fontFamily: "'Inter', system-ui, sans-serif", paddingBottom: 60 }}>

      {/* Header */}
      <div style={{ background: C.surface, borderBottom: `1px solid ${C.border}`, padding: "18px 32px", display: "flex", alignItems: "center", gap: 14 }}>
        <div style={{ width: 36, height: 36, borderRadius: 8, background: C.accent, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>⬡</div>
        <div>
          <div style={{ fontSize: 18, fontWeight: 700, letterSpacing: "-0.02em" }}>MarketLens</div>
          <div style={{ fontSize: 12, color: C.textMuted }}>Competitor Survey → Instant Intel Report</div>
        </div>
        {stage === "done" && (
          <div style={{ marginLeft: "auto", fontSize: 12, color: C.success, background: C.successDim, padding: "4px 12px", borderRadius: 20, border: `1px solid ${C.success}` }}>
            ✓ Report Ready
          </div>
        )}
      </div>

      <div style={{ maxWidth: 1100, margin: "0 auto", padding: "32px 24px" }}>

        {/* Upload Zone */}
        {stage === "idle" && (
          <div
            onDragOver={e => { e.preventDefault(); setDragging(true); }}
            onDragLeave={() => setDragging(false)}
            onDrop={onDrop}
            onClick={() => fileRef.current?.click()}
            style={{
              border: `2px dashed ${dragging ? C.accent : C.border}`,
              borderRadius: 16, padding: "64px 40px", textAlign: "center",
              cursor: "pointer", transition: "all 0.2s",
              background: dragging ? C.accentDim : C.surface,
            }}
          >
            <div style={{ fontSize: 48, marginBottom: 16 }}>📂</div>
            <div style={{ fontSize: 20, fontWeight: 600, marginBottom: 8 }}>Drop your survey file here</div>
            <div style={{ fontSize: 14, color: C.textMuted }}>Accepts <strong style={{ color: C.text }}>.xlsx</strong> or <strong style={{ color: C.text }}>.csv</strong></div>
            <div style={{ marginTop: 24, display: "inline-block", background: C.accent, color: "#fff", padding: "10px 28px", borderRadius: 8, fontSize: 14, fontWeight: 600 }}>Browse File</div>
            <input ref={fileRef} type="file" accept=".xlsx,.csv" style={{ display: "none" }} onChange={e => handleFile(e.target.files[0])} />
          </div>
        )}

        {/* Processing */}
        {stage === "processing" && (
          <div style={{ background: C.surface, border: `1px solid ${C.border}`, borderRadius: 16, padding: 32 }}>
            <div style={{ fontSize: 16, fontWeight: 600, marginBottom: 20, color: C.accent }}>⚙ Processing your file...</div>
            {steps.map((s, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 10, color: i === steps.length - 1 ? C.text : C.textMuted }}>
                <div style={{ width: 8, height: 8, borderRadius: "50%", background: i === steps.length - 1 ? C.accent : C.textDim, flexShrink: 0 }} />
                <span style={{ fontSize: 14 }}>{s}</span>
              </div>
            ))}
            <div style={{ marginTop: 20, height: 4, background: C.border, borderRadius: 4, overflow: "hidden" }}>
              <div style={{ height: "100%", background: C.accent, borderRadius: 4, animation: "progress 2s ease-in-out infinite" }} />
            </div>
          </div>
        )}

        {/* Error */}
        {stage === "error" && (
          <div style={{ background: C.dangerDim, border: `1px solid ${C.danger}`, borderRadius: 16, padding: 32 }}>
            <div style={{ fontSize: 16, fontWeight: 600, color: C.danger, marginBottom: 8 }}>⚠ Processing failed</div>
            <div style={{ color: C.textMuted, fontSize: 14, marginBottom: 16 }}>{errorMsg}</div>
            <button onClick={() => setStage("idle")} style={{ background: C.danger, color: "#fff", border: "none", padding: "8px 20px", borderRadius: 8, cursor: "pointer", fontWeight: 600 }}>Try Again</button>
          </div>
        )}

        {/* Done */}
        {stage === "done" && editedSheets && (
          <>
            <div style={{ background: C.surface, border: `1px solid ${C.border}`, borderRadius: 10, padding: "12px 20px", marginBottom: 24, fontSize: 12, color: C.textMuted, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
              <span>{steps[steps.length - 1]}</span>
              <button onClick={() => setStage("idle")} style={{ background: "none", border: `1px solid ${C.border}`, color: C.textMuted, padding: "4px 12px", borderRadius: 6, cursor: "pointer", fontSize: 11 }}>Upload new file</button>
            </div>

            {/* Summary Cards */}
            <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 28 }}>
              <SummaryCard label="Stores Processed" value={summary.total} color={C.accent} />
              <SummaryCard label="New Store Alerts" value={summary.newStores} color={summary.newStores > 0 ? C.warn : C.textMuted} sub="competitor stores nearby" />
              <SummaryCard label="Top Competitor" value={summary.topCompetitors[0] || "—"} sub={summary.topCompetitors.slice(1).join(", ")} color={C.success} />
              <SummaryCard label="Top Scheme Type" value={summary.topScheme} color="#A78BFA" />
              <SummaryCard label="Flagged Rows" value={summary.flagged} color={summary.flagged > 0 ? C.danger : C.textMuted} sub="review below" />
            </div>

            {/* Preview Tabs */}
            <div style={{ background: C.surface, border: `1px solid ${C.border}`, borderRadius: 14, overflow: "hidden", marginBottom: 24 }}>
              <div style={{ display: "flex", borderBottom: `1px solid ${C.border}`, alignItems: "center" }}>
                {tabDefs.map((t, i) => (
                  <button key={i} onClick={() => setActiveTab(i)} style={{
                    padding: "12px 20px", border: "none", cursor: "pointer", fontSize: 13, fontWeight: 500,
                    background: activeTab === i ? C.card : "transparent",
                    color: activeTab === i ? C.accent : C.textMuted,
                    borderBottom: activeTab === i ? `2px solid ${C.accent}` : "2px solid transparent",
                    transition: "all 0.15s"
                  }}>{t.label}</button>
                ))}
                <div style={{ marginLeft: "auto", padding: "0 16px", fontSize: 11, color: C.textMuted }}>Click any cell to edit</div>
              </div>
              <div style={{ padding: 16 }}>
                <SheetPreview
                  data={editedSheets[tabDefs[activeTab].key]}
                  flaggedIdxs={tabDefs[activeTab].flagged}
                  onEdit={(ri, col, val) => handleEdit(tabDefs[activeTab].key, ri, col, val)}
                />
              </div>
            </div>

            {/* Flagged Rows */}
            {flags.length > 0 && (
              <div style={{ background: C.warnDim, border: `1px solid ${C.warn}`, borderRadius: 14, padding: 20, marginBottom: 24 }}>
                <div style={{ fontSize: 14, fontWeight: 700, color: C.warn, marginBottom: 14 }}>
                  ⚠ {flags.length} Flagged Row{flags.length !== 1 ? "s" : ""} — review before downloading
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  {flags.map((f, i) => (
                    <div key={i} style={{ display: "flex", alignItems: "center", gap: 12, background: C.card, borderRadius: 8, padding: "10px 16px", border: `1px solid ${C.border}` }}>
                      <div style={{ width: 6, height: 6, borderRadius: "50%", background: C.warn, flexShrink: 0 }} />
                      <div style={{ flex: 1 }}>
                        <span style={{ fontWeight: 600, color: C.text, fontSize: 13 }}>{f.store}</span>
                        <span style={{ color: C.textMuted, fontSize: 12, marginLeft: 10 }}>{f.reason}</span>
                      </div>
                      <button onClick={() => setActiveTab(1)} style={{ background: "none", border: `1px solid ${C.warn}`, color: C.warn, padding: "4px 12px", borderRadius: 6, cursor: "pointer", fontSize: 11 }}>
                        View in Sheet ↑
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* Download */}
            <div style={{ textAlign: "center" }}>
              <button
                onClick={() => downloadExcel(editedSheets.sheet2, editedSheets.sheet3)}
                style={{
                  background: C.accent, color: "#fff", border: "none",
                  padding: "14px 40px", borderRadius: 10, fontSize: 15, fontWeight: 700,
                  cursor: "pointer", boxShadow: `0 0 24px ${C.accent}55`
                }}
              >
                ⬇ Download MarketLens_Report.xlsx
              </button>
              <div style={{ fontSize: 12, color: C.textMuted, marginTop: 8 }}>Your edits are included in the download</div>
            </div>
          </>
        )}
      </div>

      <style>{`
        @keyframes progress { 0% { width: 5% } 50% { width: 80% } 100% { width: 95% } }
        * { box-sizing: border-box; }
        input:focus { background: rgba(59,130,246,0.08) !important; border-radius: 3px; }
        ::-webkit-scrollbar { width: 6px; height: 6px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: #242E45; border-radius: 3px; }
      `}</style>
    </div>
  );
}
