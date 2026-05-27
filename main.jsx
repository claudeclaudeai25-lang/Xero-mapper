import { useState, useRef } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";

/* ── helpers ───────────────────────────────────────────────────────────────── */
const uid = () => Math.random().toString(36).slice(2, 9);

const XERO_RT = {
  REVENUE:"pl", SALES:"pl", OTHERINCOME:"pl", DIRECTCOSTS:"pl",
  OVERHEADS:"pl", EXPENSE:"pl", DEPRECIATN:"pl",
  BANK:"bs", CURRENT:"bs", CURRLIAB:"bs", EQUITY:"bs",
  FIXED:"bs", INVENTORY:"bs", LIABILITY:"bs", PREPAYMENT:"bs",
  TERMLIAB:"bs", PAYGLIABILITY:"bs",
};

const PAL = [
  {id:"slate",   bg:"#e8edf5", fg:"#1e3a6e", bd:"#b0c4e0"},
  {id:"emerald", bg:"#e5f3ee", fg:"#125c38", bd:"#90cfb5"},
  {id:"amber",   bg:"#fef4e2", fg:"#7a4800", bd:"#f5ca70"},
  {id:"rose",    bg:"#fdecea", fg:"#7a1c1c", bd:"#f0aaaa"},
  {id:"violet",  bg:"#efe8fb", fg:"#43197a", bd:"#c5a8f0"},
  {id:"teal",    bg:"#e2f5f7", fg:"#1a5860", bd:"#90d0da"},
  {id:"orange",  bg:"#fef1e5", fg:"#7a3800", bd:"#f5b88a"},
  {id:"sky",     bg:"#e5f2fc", fg:"#1a4870", bd:"#90c5e8"},
];
const gp = id => PAL.find(p => p.id === id) || PAL[0];

/* ── Xero report code accounts ─────────────────────────────────────────────── */
const CAT_META = {
  ASS: { label: "Asset",     bg: "#e5f2fc", fg: "#1a4870", rt: "bs" },
  EQU: { label: "Equity",    bg: "#efe8fb", fg: "#43197a", rt: "bs" },
  EXP: { label: "Expense",   bg: "#fdecea", fg: "#7a1c1c", rt: "pl" },
  LIA: { label: "Liability", bg: "#fef4e2", fg: "#7a4800", rt: "bs" },
  REV: { label: "Revenue",   bg: "#e5f3ee", fg: "#125c38", rt: "pl" },
};
const catMeta = shortcut => CAT_META[shortcut.slice(0,3)] || CAT_META.EXP;

const mkA = (shortcut, name, rt) => ({ id: uid(), code: shortcut, name, type: shortcut, taxRate: "", reportType: rt });

const STANDARD_ACCOUNTS = [
  mkA("ASS","Assets","bs"),
  mkA("ASS.CUR","Current assets","bs"),
  mkA("ASS.CUR.CAS","Cash and cash equivalents","bs"),
  mkA("ASS.CUR.CAS.BAN","Bank accounts/(overdraft)","bs"),
  mkA("ASS.CUR.CAS.FLO","Cash floats","bs"),
  mkA("ASS.CUR.DIR","Loans to directors (current)","bs"),
  mkA("ASS.CUR.INY","Inventories","bs"),
  mkA("ASS.CUR.INY.WIP","Work in progress","bs"),
  mkA("ASS.CUR.LOA","Loan assets (current)","bs"),
  mkA("ASS.CUR.REC","Trade and other receivables","bs"),
  mkA("ASS.CUR.REC.ADA","Allowance for doubtful debts","bs"),
  mkA("ASS.CUR.REC.PRE","Prepayments","bs"),
  mkA("ASS.CUR.REC.TRA","Trade receivables","bs"),
  mkA("ASS.CUR.REL","Related party receivables - current","bs"),
  mkA("ASS.CUR.TER","Term deposits (current)","bs"),
  mkA("ASS.CUR.UDA","User defined current asset","bs"),
  mkA("ASS.NCA","Non current assets","bs"),
  mkA("ASS.NCA.FIX","Fixed assets","bs"),
  mkA("ASS.NCA.FIX.BUC","Buildings at cost","bs"),
  mkA("ASS.NCA.FIX.BUC.ACC","Accumulated depreciation of buildings","bs"),
  mkA("ASS.NCA.FIX.IMP","Impairment of fixed assets","bs"),
  mkA("ASS.NCA.FIX.LAC","Land at cost","bs"),
  mkA("ASS.NCA.FIX.LAC.REV","Land revaluation","bs"),
  mkA("ASS.NCA.FIX.LEA","Leasehold improvements at cost","bs"),
  mkA("ASS.NCA.FIX.LEA.ACC","Accumulated amortisation of leasehold improvements","bs"),
  mkA("ASS.NCA.FIX.PLA","Plant and equipment at cost","bs"),
  mkA("ASS.NCA.FIX.PLA.ACC","Accumulated depreciation of plant and equipment","bs"),
  mkA("ASS.NCA.FIX.REV","Buildings revaluation","bs"),
  mkA("ASS.NCA.FIX.VEH","Vehicles at cost","bs"),
  mkA("ASS.NCA.FIX.VEH.ACC","Accumulated depreciation of vehicles","bs"),
  mkA("ASS.NCA.INT","Intangibles","bs"),
  mkA("ASS.NCA.INT.AMO","Accumulated amortisation of intangibles","bs"),
  mkA("ASS.NCA.INT.DIS","Distribution rights","bs"),
  mkA("ASS.NCA.INT.GOO","Goodwill","bs"),
  mkA("ASS.NCA.INT.IMP","Impairment of intangibles","bs"),
  mkA("ASS.NCA.INV","Financial assets","bs"),
  mkA("ASS.NCA.INV.PRE","Preference shares","bs"),
  mkA("ASS.NCA.INV.SHA","Shares and debentures","bs"),
  mkA("ASS.NCA.INV.TER","Term deposits","bs"),
  mkA("ASS.NCA.LOA","Loan assets (non-current)","bs"),
  mkA("ASS.NCA.REA","Research and development","bs"),
  mkA("ASS.NCA.REA.IMP","Impairment of research and development","bs"),
  mkA("ASS.NCA.REL","Related party receivables - non current","bs"),
  mkA("ASS.NCA.UDA","User defined non current asset","bs"),
  mkA("EQU","Equity/Proprietors funds","bs"),
  mkA("EQU.ADV","Owners/Partners funds introduced","bs"),
  mkA("EQU.DRA","Owners/Partners drawings","bs"),
  mkA("EQU.GIF","Gifting","bs"),
  mkA("EQU.PFT","Owners/partners profit distribution","bs"),
  mkA("EQU.RES","Reserves","bs"),
  mkA("EQU.RES.FOR","Foreign currency translation reserve","bs"),
  mkA("EQU.RES.LRR","Livestock revaluation reserve","bs"),
  mkA("EQU.RES.REV","Revaluation reserves","bs"),
  mkA("EQU.RET","Retained earnings/Accumulated funds","bs"),
  mkA("EQU.RET.CUR","Current year earnings","bs"),
  mkA("EQU.RET.DIV","Dividends paid reserve","bs"),
  mkA("EQU.RET.DIV.ORD","Dividends paid on ordinary shares","bs"),
  mkA("EQU.RET.DIV.PRE","Dividends paid on preference shares","bs"),
  mkA("EQU.SET","Settlement sum","bs"),
  mkA("EQU.SHA","Share capital","bs"),
  mkA("EQU.SHA.ORD","Ordinary shares","bs"),
  mkA("EQU.SHA.ORD.BUY","Share buy-back (at nominal value)","bs"),
  mkA("EQU.SHA.PRE","Convertible redeemable preference shares","bs"),
  mkA("EQU.UDE","User defined equity","bs"),
  mkA("EXP","Expense","pl"),
  mkA("EXP.ADM","Administrative expenses","pl"),
  mkA("EXP.ADV","Advertising & marketing","pl"),
  mkA("EXP.AMO","Amortisation of intangibles expense","pl"),
  mkA("EXP.AUD","Audit fees","pl"),
  mkA("EXP.BAD","Bad debts","pl"),
  mkA("EXP.BAD.DOU","Provision for doubtful debts","pl"),
  mkA("EXP.CFL","Losses applied from prior periods","pl"),
  mkA("EXP.COS","Cost of goods sold","pl"),
  mkA("EXP.COS.CLO","Closing inventory","pl"),
  mkA("EXP.COS.OPE","Opening inventory","pl"),
  mkA("EXP.COS.PUR","Purchases","pl"),
  mkA("EXP.DEP","Depreciation","pl"),
  mkA("EXP.DIS","Distribution to beneficiary/partner","pl"),
  mkA("EXP.DIV","Dividends paid expense","pl"),
  mkA("EXP.EMP","Employment Costs","pl"),
  mkA("EXP.EMP.SHA","Shareholder salaries","pl"),
  mkA("EXP.EMP.SUP","Superannuation expenses","pl"),
  mkA("EXP.EMP.WAG","Wages and salaries","pl"),
  mkA("EXP.ENT","Entertainment","pl"),
  mkA("EXP.ENT.NON","Non deductible entertainment","pl"),
  mkA("EXP.EXT","Non recurring items","pl"),
  mkA("EXP.FAR","Farm expenses","pl"),
  mkA("EXP.FBT","Fringe Benefit Tax","pl"),
  mkA("EXP.FOR","Foreign currency gains/losses","pl"),
  mkA("EXP.IMP","Impairment loss","pl"),
  mkA("EXP.INC","Income tax expense","pl"),
  mkA("EXP.INS","Insurance expenses","pl"),
  mkA("EXP.INT","Interest and finance charges","pl"),
  mkA("EXP.INV","Investment expenses","pl"),
  mkA("EXP.INV.REN","Rental investment expenses","pl"),
  mkA("EXP.LOS","Loss on disposal of property, plant and equipment","pl"),
  mkA("EXP.NON","Other non deductible items","pl"),
  mkA("EXP.OCC","Occupancy expense","pl"),
  mkA("EXP.OPR","Operating expenses","pl"),
  mkA("EXP.PRO","Professional fees","pl"),
  mkA("EXP.REN","Rental and lease payments","pl"),
  mkA("EXP.REN.OPE","Operating lease payments","pl"),
  mkA("EXP.REP","Repairs & maintenance","pl"),
  mkA("EXP.TRA","Travel and accommodation","pl"),
  mkA("EXP.TRA.INT","International travel and accommodation","pl"),
  mkA("EXP.TRA.NAT","National travel and accommodation","pl"),
  mkA("EXP.UDE","User defined expense","pl"),
  mkA("EXP.UTI","Utilities","pl"),
  mkA("EXP.VEH","Vehicle expenses","pl"),
  mkA("LIA","Liabilities","bs"),
  mkA("LIA.CUR","Current Liabilities","bs"),
  mkA("LIA.CUR.CHM","Chattel mortgage (Current)","bs"),
  mkA("LIA.CUR.DEF","Deferred income","bs"),
  mkA("LIA.CUR.HPA","Hire purchase (current)","bs"),
  mkA("LIA.CUR.LOA","Loans (current)","bs"),
  mkA("LIA.CUR.LOA.DIR","Loans from directors (current)","bs"),
  mkA("LIA.CUR.LOA.SEC","Secured loans (current)","bs"),
  mkA("LIA.CUR.LOA.UNS","Unsecured loans (current)","bs"),
  mkA("LIA.CUR.PAY","Trade and other payables","bs"),
  mkA("LIA.CUR.PAY.DIV","Dividends payable","bs"),
  mkA("LIA.CUR.PAY.EMP","Employee entitlements","bs"),
  mkA("LIA.CUR.PAY.PAY","PAYG","bs"),
  mkA("LIA.CUR.PAY.TRA","Trade payables","bs"),
  mkA("LIA.CUR.PRO","Provisions","bs"),
  mkA("LIA.CUR.REL","Related party payables - current","bs"),
  mkA("LIA.CUR.TAX","Tax","bs"),
  mkA("LIA.CUR.TAX.GST","Goods and services tax","bs"),
  mkA("LIA.CUR.TAX.INC","Income Tax","bs"),
  mkA("LIA.CUR.UDL","User defined current liability","bs"),
  mkA("LIA.NCL","Non current liabilities","bs"),
  mkA("LIA.NCL.ADV","Beneficiary/shareholder advance accounts","bs"),
  mkA("LIA.NCL.CHM","Chattel mortgage (non-current)","bs"),
  mkA("LIA.NCL.DRA","Beneficiary/shareholder drawings","bs"),
  mkA("LIA.NCL.HPA","Hire purchase (non-current)","bs"),
  mkA("LIA.NCL.LOA","Loans (non current)","bs"),
  mkA("LIA.NCL.LOA.DIR","Loans from directors (non current)","bs"),
  mkA("LIA.NCL.LOA.SEC","Secured loans (non current)","bs"),
  mkA("LIA.NCL.LOA.UNS","Unsecured loans (non current)","bs"),
  mkA("LIA.NCL.PFT","Beneficiary/shareholder profit distribution","bs"),
  mkA("LIA.NCL.REL","Related party payables - non current","bs"),
  mkA("LIA.NCL.UDL","User defined non current liability","bs"),
  mkA("REV","Revenue","pl"),
  mkA("REV.COM","Comprehensive Income","pl"),
  mkA("REV.GRA","Grants","pl"),
  mkA("REV.GRA.GOV","Government grants","pl"),
  mkA("REV.INV","Investment revenue","pl"),
  mkA("REV.INV.DIV","Dividends","pl"),
  mkA("REV.INV.INT","Interest","pl"),
  mkA("REV.INV.REN","Rents","pl"),
  mkA("REV.NON","Non-taxable income","pl"),
  mkA("REV.OTH","Other revenue","pl"),
  mkA("REV.OTH.CAP","Capital gain on disposal of asset","pl"),
  mkA("REV.OTH.COM","Commissions","pl"),
  mkA("REV.OTH.GAI","Gain on disposal of property, plant & equipment","pl"),
  mkA("REV.OTH.INV","Gain on disposal of investments","pl"),
  mkA("REV.TRA","Trading revenue","pl"),
  mkA("REV.TRA.FAR","Farm income","pl"),
  mkA("REV.TRA.GOO","Sale of goods","pl"),
  mkA("REV.TRA.SER","Services","pl"),
  mkA("REV.UDR","User defined revenue","pl"),
  mkA("REV.UDR.1","User defined revenue 1","pl"),
  mkA("REV.UDR.2","User defined revenue 2","pl"),
  mkA("REV.UDR.3","User defined revenue 3","pl")
];

/* ── file parsers ───────────────────────────────────────────────────────────── */
function rowToAccount(row) {
  const g = (...keys) => keys.reduce((v, k) => v || String(row[k] || "").trim(), "");
  const name = g("* Name","Name","name","Account Name");
  if (!name) return null;
  const code = g("* Code","Code","code","Account Code");
  const type = g("Type","type","Account Type").toUpperCase();
  const taxRate = g("Tax Rate","Tax","tax rate");
  return { id: uid(), code, name, type, taxRate, reportType: XERO_RT[type] || "pl" };
}
const parseCOA = results =>
  results.data.flatMap(row => { const a = rowToAccount(row); return a ? [a] : []; });
const parseXLSXAccounts = buf => {
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: "" })
    .flatMap(row => { const a = rowToAccount(row); return a ? [a] : []; });
};

/* ── template (category) file parser ───────────────────────────────────────── */
function parseTemplateRows(rows) {
  const pl = [], bs = [];
  let idx = 0;
  rows.forEach(row => {
    const name = String(
      row["Account Name"] || row["Name"] || row["name"] || row["Category"] || ""
    ).trim();
    if (!name) return;
    const shortcut = String(
      row["shortcut"] || row["Shortcut"] || row["Short Code"] || row["Code"] || ""
    ).trim().toUpperCase().slice(0, 5);
    const rep = String(row["Report"] || row["report"] || row["Type"] || "").trim().toUpperCase();
    const rt = (rep === "BS" || rep === "BALANCE SHEET") ? "bs" : "pl";
    const cat = { id: uid(), name, shortcut, colorId: PAL[idx % PAL.length].id };
    idx++;
    if (rt === "bs") bs.push(cat); else pl.push(cat);
  });
  return { pl, bs };
}

/* ── shared styles ──────────────────────────────────────────────────────────── */
const S = {
  card: {
    background: "#fff",
    borderRadius: 8,
    border: "1px solid #ddd8ce",
  },
  pill: (bg = "#eae8e0", color = "#7a736a") => ({
    background: bg, color, borderRadius: 99,
    padding: "2px 9px", fontSize: 11, fontWeight: 600,
  }),
  primary: {
    background: "#1c2b45", color: "#fff", border: "none",
    borderRadius: 6, padding: "8px 18px", fontSize: 13,
    fontWeight: 600, cursor: "pointer",
  },
  tab: active => ({
    padding: "6px 16px", borderRadius: 6, border: "1.5px solid",
    borderColor: active ? "#1c2b45" : "#ddd8ce",
    background: active ? "#1c2b45" : "#fff",
    color: active ? "#fff" : "#1c2b45",
    fontWeight: 600, fontSize: 13, cursor: "pointer",
  }),
  colHd: {
    fontSize: 11, fontWeight: 700, textTransform: "uppercase",
    letterSpacing: "0.07em", color: "#8a836f",
  },
};

/* ═══════════════════════════════════════════════════════════════════════════ */
/* CategoryDropZone                                                             */
/* ═══════════════════════════════════════════════════════════════════════════ */
function CategoryDropZone({ cat, accounts, mapping, onDrop, onUnassign, onDragStart }) {
  const [over, setOver] = useState(false);
  const p = gp(cat.colorId);
  const catAccounts = accounts.filter(a => mapping[a.id] === cat.id);
  return (
    <div
      onDragOver={e => { e.preventDefault(); setOver(true); }}
      onDragLeave={() => setOver(false)}
      onDrop={e => { e.preventDefault(); setOver(false); onDrop(cat.id); }}
      style={{
        borderRadius: 8, marginBottom: 10,
        border: `2px ${over ? "solid" : "dashed"} ${over ? p.bd : "#d1cdc5"}`,
        background: over ? p.bg : "#fafaf8",
        padding: 12, minHeight: 80, transition: "all 0.15s",
      }}
    >
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
        <span style={{
          background: p.bg, color: p.fg, border: `1px solid ${p.bd}`,
          borderRadius: 4, padding: "2px 8px", fontSize: 11,
          fontWeight: 700, fontFamily: "monospace",
        }}>
          {cat.shortcut || cat.name.slice(0, 4).toUpperCase()}
        </span>
        <span style={{ fontWeight: 600, fontSize: 14, color: "#1c2b45" }}>{cat.name}</span>
        <span style={{ ...S.pill(), marginLeft: "auto" }}>{catAccounts.length}</span>
      </div>
      {catAccounts.length === 0 && !over && (
        <div style={{ color: "#c0b8a8", fontSize: 12, textAlign: "center", padding: "8px 0" }}>
          Drop accounts here
        </div>
      )}
      {catAccounts.map(a => (
        <div key={a.id} draggable
          onDragStart={e => onDragStart(e, a.id)}
          style={{
            display: "flex", alignItems: "center", gap: 8,
            padding: "5px 8px", background: "#fff", borderRadius: 4,
            border: `1px solid ${p.bd}`, marginBottom: 3, cursor: "grab",
          }}
        >
          {a.code && (
            <span style={{ fontFamily: "monospace", color: "#8a836f", fontSize: 11, minWidth: 36 }}>
              {a.code}
            </span>
          )}
          <span style={{ flex: 1, fontSize: 13 }}>{a.name}</span>
          <button onClick={() => onUnassign(a.id)}
            style={{ background: "none", border: "none", cursor: "pointer", color: "#c0b8a8", fontSize: 13, padding: "0 2px" }}>
            x
          </button>
        </div>
      ))}
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* StructurePanel — defined at module level to prevent focus loss              */
/* ═══════════════════════════════════════════════════════════════════════════ */
function StructurePanel({ rt, label, categories, accounts, mapping, onAdd, onUpd, onDel }) {
  const mapped = id => Object.values(mapping).filter(v => v === id).length;
  const cats = categories[rt];
  return (
    <div style={{ flex: 1, ...S.card, padding: 20 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
        <div>
          <div style={{ fontWeight: 700, fontSize: 16, color: "#1c2b45" }}>{label}</div>
          <div style={{ fontSize: 12, color: "#8a836f" }}>
            {cats.length} categories &middot; {accounts.filter(a => a.reportType === rt).length} accounts
          </div>
        </div>
        <button onClick={() => onAdd(rt)} style={S.primary}>+ Add</button>
      </div>

      {cats.length === 0 ? (
        <div style={{ border: "1.5px dashed #ddd8ce", borderRadius: 6, textAlign: "center", padding: "28px 16px", color: "#8a836f", fontSize: 14 }}>
          No categories yet
        </div>
      ) : (
        <>
          <div style={{ display: "flex", gap: 8, alignItems: "center", paddingBottom: 6, borderBottom: "2px solid #eae6de", marginBottom: 2 }}>
            <div style={{ width: 14, flexShrink: 0 }} />
            <div style={{ flex: 1, ...S.colHd }}>Category name</div>
            <div style={{ width: 72, ...S.colHd, textAlign: "center" }}>Short code</div>
            <div style={{ width: 88, ...S.colHd }}>Colour</div>
            <div style={{ width: 52, ...S.colHd, textAlign: "center" }}>Mapped</div>
            <div style={{ width: 32 }} />
          </div>
          {cats.map(cat => {
            const p = gp(cat.colorId);
            const mc = mapped(cat.id);
            return (
              <div key={cat.id} style={{ display: "flex", gap: 8, alignItems: "center", padding: "9px 0", borderBottom: "1px solid #eae6de" }}>
                <div style={{ width: 14, height: 14, borderRadius: 3, background: p.bg, border: `2px solid ${p.bd}`, flexShrink: 0 }} />
                <input
                  value={cat.name}
                  onChange={e => onUpd(rt, cat.id, { name: e.target.value })}
                  placeholder="e.g. Operating Expenses"
                  style={{ flex: 1, padding: "7px 10px", borderRadius: 5, border: "1.5px solid #ddd8ce", fontSize: 13, color: "#1c2b45", fontFamily: "inherit", outline: "none" }}
                />
                <input
                  value={cat.shortcut || ""}
                  onChange={e => onUpd(rt, cat.id, { shortcut: e.target.value.toUpperCase().slice(0, 5) })}
                  placeholder="e.g. OH"
                  style={{ width: 72, padding: "7px 8px", borderRadius: 5, border: "1.5px solid #ddd8ce", fontSize: 12, fontFamily: "monospace", textAlign: "center", color: "#1c2b45", outline: "none" }}
                />
                <select
                  value={cat.colorId}
                  onChange={e => onUpd(rt, cat.id, { colorId: e.target.value })}
                  style={{ width: 88, padding: "7px 6px", borderRadius: 5, border: "1.5px solid #ddd8ce", fontSize: 12, color: "#1c2b45", outline: "none" }}
                >
                  {PAL.map(pl => <option key={pl.id} value={pl.id}>{pl.id}</option>)}
                </select>
                <div style={{ width: 52, textAlign: "center" }}>
                  {mc > 0
                    ? <span style={S.pill()}>{mc}</span>
                    : <span style={{ color: "#c0b8a8", fontSize: 12 }}>-</span>}
                </div>
                <button onClick={() => onDel(rt, cat.id)}
                  style={{ width: 32, background: "none", border: "1.5px solid #f0aaaa", color: "#b83232", borderRadius: 5, padding: "5px 0", fontSize: 12, cursor: "pointer" }}>
                  x
                </button>
              </div>
            );
          })}
        </>
      )}
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* StructureView                                                                */
/* ═══════════════════════════════════════════════════════════════════════════ */
function StructureView({ categories, setCategories, accounts, mapping }) {
  const templateRef = useRef();
  const [uploadMsg, setUploadMsg] = useState(null);

  const onAdd = rt => {
    const n = categories[rt].length;
    setCategories(p => ({
      ...p,
      [rt]: [...p[rt], { id: uid(), name: `Category ${n + 1}`, shortcut: "", colorId: PAL[n % PAL.length].id }],
    }));
  };
  const onUpd = (rt, id, u) =>
    setCategories(p => ({ ...p, [rt]: p[rt].map(c => c.id === id ? { ...c, ...u } : c) }));
  const onDel = (rt, id) =>
    setCategories(p => ({ ...p, [rt]: p[rt].filter(c => c.id !== id) }));

  const handleTemplate = file => {
    if (!file) return;
    const done = result => {
      const total = result.pl.length + result.bs.length;
      if (!total) { setUploadMsg({ ok: false, text: "No categories found. Check column headers: Account Name, shortcut" }); return; }
      setCategories(result);
      setUploadMsg({ ok: true, text: `${total} categories loaded (${result.pl.length} P&L, ${result.bs.length} BS)` });
    };
    const n = file.name.toLowerCase();
    if (n.endsWith(".csv")) {
      Papa.parse(file, { header: true, skipEmptyLines: true, complete: r => done(parseTemplateRows(r.data)) });
    } else if (n.endsWith(".xlsx") || n.endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = e => {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        done(parseTemplateRows(XLSX.utils.sheet_to_json(ws, { defval: "" })));
      };
      reader.readAsArrayBuffer(file);
    }
  };

  const shared = { categories, accounts, mapping, onAdd, onUpd, onDel };

  return (
    <div style={{ maxWidth: 1200, margin: "0 auto", padding: "32px 24px" }}>
      <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 24, marginBottom: 28 }}>
        <div>
          <h1 style={{ fontSize: 26, fontWeight: 700, color: "#1c2b45", marginBottom: 4, marginTop: 0 }}>
            Report Structure
          </h1>
          <p style={{ color: "#8a836f", fontSize: 15, margin: 0 }}>
            Define the line items Xero accounts will be mapped to. Build manually, or upload a template.
          </p>
        </div>
        <div style={{ flexShrink: 0, textAlign: "right" }}>
          <button onClick={() => { setUploadMsg(null); templateRef.current.click(); }}
            style={{ ...S.primary, display: "inline-flex", alignItems: "center", gap: 6 }}>
            Upload template
          </button>
          <input ref={templateRef} type="file" accept=".csv,.xlsx,.xls"
            style={{ display: "none" }}
            onChange={e => { handleTemplate(e.target.files[0]); e.target.value = ""; }}
          />
          {uploadMsg && (
            <div style={{ fontSize: 12, marginTop: 6, color: uploadMsg.ok ? "#1b5e4d" : "#b83232" }}>
              {uploadMsg.text}
            </div>
          )}
          <div style={{ fontSize: 11, color: "#b0a898", marginTop: 6 }}>
            Columns: Account Name &middot; shortcut &middot; Report (optional)
          </div>
        </div>
      </div>
      <div style={{ display: "flex", gap: 20 }}>
        <StructurePanel rt="pl" label="Profit & Loss" {...shared} />
        <StructurePanel rt="bs" label="Balance Sheet" {...shared} />
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* MapView                                                                      */
/* ═══════════════════════════════════════════════════════════════════════════ */
function MapView({ accounts, categories, mapping, setMapping, activeReport, setActiveReport }) {
  const [search, setSearch] = useState("");
  const [dragId, setDragId] = useState(null);

  const allCatIds = new Set([...categories.pl, ...categories.bs].map(c => c.id));
  const assign = (accId, catId) => setMapping(p => ({ ...p, [accId]: catId }));
  const unassign = id => setMapping(p => { const n = { ...p }; delete n[id]; return n; });

  // Left panel: ALL accounts regardless of P&L/BS — full Xero list
  const unassigned = accounts.filter(a => !mapping[a.id] || !allCatIds.has(mapping[a.id]));
  const filtered = search
    ? unassigned.filter(a => `${a.code} ${a.name}`.toLowerCase().includes(search.toLowerCase()))
    : unassigned;

  // Progress bar covers all accounts
  const total = accounts.length;
  const mappedCount = accounts.filter(a => mapping[a.id] && allCatIds.has(mapping[a.id])).length;
  const pct = total ? Math.round(mappedCount / total * 100) : 0;

  const onDragStart = (e, id) => { setDragId(id); e.dataTransfer.effectAllowed = "move"; };
  const onDrop = catId => { if (dragId) assign(dragId, catId); setDragId(null); };

  const noCats = categories.pl.length === 0 && categories.bs.length === 0;

  return (
    <div style={{ maxWidth: 1200, margin: "0 auto", padding: "32px 24px" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 16, marginBottom: 18 }}>
        <h1 style={{ fontSize: 26, fontWeight: 700, color: "#1c2b45", margin: 0 }}>Map Accounts</h1>
        <div style={{ display: "flex", gap: 6, marginLeft: "auto" }}>
          {[["pl", "P&L"], ["bs", "Balance Sheet"]].map(([rt, label]) => (
            <button key={rt} onClick={() => setActiveReport(rt)} style={S.tab(activeReport === rt)}>
              {label}
            </button>
          ))}
        </div>
      </div>

      <div style={{ ...S.card, padding: "12px 16px", display: "flex", alignItems: "center", gap: 12, marginBottom: 18 }}>
        <div style={{ flex: 1, height: 5, background: "#eae6de", borderRadius: 99, overflow: "hidden" }}>
          <div style={{ height: "100%", background: "#1b5e4d", borderRadius: 99, width: `${pct}%`, transition: "width 0.3s" }} />
        </div>
        <span style={{ fontSize: 13, color: "#8a836f", whiteSpace: "nowrap" }}>
          <b style={{ color: "#1c2b45" }}>{mappedCount}</b> / {total} mapped ({pct}%)
        </span>
      </div>

      <div style={{ display: "flex", gap: 20, alignItems: "flex-start" }}>

        {/* Left: full Xero account list */}
        <div style={{ width: 360, flexShrink: 0 }}>
          <div style={{ ...S.card, padding: 16 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
              <span style={{ fontWeight: 700, fontSize: 15, color: "#1c2b45" }}>Xero Accounts</span>
              <span style={S.pill()}>{filtered.length}</span>
            </div>
            <input placeholder="Search accounts..."
              value={search}
              onChange={e => setSearch(e.target.value)}
              style={{ width: "100%", padding: "7px 10px", borderRadius: 5, border: "1.5px solid #ddd8ce", fontSize: 13, fontFamily: "inherit", color: "#1c2b45", outline: "none", boxSizing: "border-box", marginBottom: 8 }}
            />
            <div style={{ maxHeight: 560, overflowY: "auto" }}>
              {filtered.length === 0 && (
                <div style={{ color: "#8a836f", fontSize: 13, textAlign: "center", padding: "16px 0" }}>
                  {unassigned.length === 0 ? "All accounts mapped" : "No matches"}
                </div>
              )}
              {filtered.map(a => (
                <div key={a.id} draggable
                  onDragStart={e => onDragStart(e, a.id)}
                  onDragEnd={() => setDragId(null)}
                  style={{
                    display: "flex", alignItems: "flex-start", gap: 8,
                    padding: "5px 8px", border: "1px solid #ddd8ce", borderRadius: 5,
                    marginBottom: 3, cursor: "grab", userSelect: "none",
                    background: dragId === a.id ? "#eae8e0" : "#fafaf8",
                    opacity: dragId === a.id ? 0.5 : 1,
                  }}
                >
                  {a.code && (
                    <span style={{
                      fontFamily: "monospace", color: "#b0a898", fontSize: 10,
                      width: 130, flexShrink: 0,
                      overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                    }}>
                      {a.code}
                    </span>
                  )}
                  <span style={{ flex: 1, fontSize: 12, lineHeight: 1.4 }}>
                    {a.name}
                  </span>
                  {(() => { const m = catMeta(a.code); return (
                    <span style={{ fontSize: 9, fontWeight: 700, padding: "1px 5px", borderRadius: 3, background: m.bg, color: m.fg, flexShrink: 0 }}>
                      {m.label}
                    </span>
                  ); })()}
                </div>
              ))}
            </div>
          </div>
        </div>

        {/* Right: categories for active report */}
        <div style={{ flex: 1 }}>
          {noCats ? (
            <div style={{ ...S.card, padding: 48, textAlign: "center", color: "#8a836f" }}>
              No categories defined yet. Go to Structure to add them or upload a template.
            </div>
          ) : categories[activeReport].length === 0 ? (
            <div style={{ ...S.card, padding: 32, textAlign: "center", color: "#8a836f" }}>
              No {activeReport === "pl" ? "P&L" : "Balance Sheet"} categories defined.
              Switch tabs or go to Structure to add them.
            </div>
          ) : (
            categories[activeReport].map(cat => (
              <CategoryDropZone key={cat.id} cat={cat} accounts={accounts}
                mapping={mapping} onDrop={onDrop} onUnassign={unassign} onDragStart={onDragStart} />
            ))
          )}
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* ReportView                                                                   */
/* ═══════════════════════════════════════════════════════════════════════════ */
function ReportView({ accounts, categories, mapping }) {
  const [rt, setRt] = useState("pl");
  const allCatIds = new Set([...categories.pl, ...categories.bs].map(c => c.id));
  const rAccts = accounts.filter(a => a.reportType === rt);
  const unmapped = rAccts.filter(a => !mapping[a.id] || !allCatIds.has(mapping[a.id]));

  return (
    <div style={{ maxWidth: 1000, margin: "0 auto", padding: "32px 24px" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 16, marginBottom: 24 }}>
        <h1 style={{ fontSize: 26, fontWeight: 700, color: "#1c2b45", margin: 0 }}>Report Map</h1>
        <div style={{ display: "flex", gap: 6, marginLeft: "auto" }}>
          {[["pl", "P&L"], ["bs", "Balance Sheet"]].map(([r, l]) => (
            <button key={r} onClick={() => setRt(r)} style={S.tab(rt === r)}>{l}</button>
          ))}
        </div>
      </div>

      {categories[rt].map(cat => {
        const accts = rAccts.filter(a => mapping[a.id] === cat.id);
        const p = gp(cat.colorId);
        return (
          <div key={cat.id} style={{ ...S.card, borderLeft: `4px solid ${p.bd}`, padding: 0, marginBottom: 14, overflow: "hidden" }}>
            <div style={{ background: p.bg, padding: "12px 18px", display: "flex", alignItems: "center", gap: 10 }}>
              <span style={{ fontSize: 16, fontWeight: 700, color: p.fg }}>{cat.name}</span>
              <span style={{ ...S.pill(p.bd, p.fg), marginLeft: "auto" }}>{accts.length} accounts</span>
            </div>
            {accts.length === 0 ? (
              <div style={{ padding: "12px 18px", color: "#8a836f", fontSize: 13 }}>No accounts assigned.</div>
            ) : (
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                <thead>
                  <tr style={{ borderBottom: "1px solid #eae6de" }}>
                    {["Code", "Account Name", "Xero Type", "Tax Rate"].map(h => (
                      <th key={h} style={{ padding: "7px 16px", textAlign: "left", color: "#8a836f", fontWeight: 600, fontSize: 11, textTransform: "uppercase" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {accts.map((a, i) => (
                    <tr key={a.id} style={{ background: i % 2 ? "#fdfcfa" : "#fff", borderBottom: i < accts.length - 1 ? "1px solid #f5f2ec" : "none" }}>
                      <td style={{ padding: "7px 16px", fontFamily: "monospace", color: "#8a836f", fontSize: 11 }}>{a.code}</td>
                      <td style={{ padding: "7px 16px", fontWeight: 500 }}>{a.name}</td>
                      <td style={{ padding: "7px 16px", color: "#8a836f" }}>{a.type}</td>
                      <td style={{ padding: "7px 16px", color: "#8a836f" }}>{a.taxRate}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        );
      })}

      {unmapped.length > 0 && (
        <div style={{ ...S.card, padding: 0, overflow: "hidden", marginBottom: 14 }}>
          <div style={{ background: "#f5f3ee", padding: "12px 18px", display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontWeight: 700, fontSize: 15, color: "#1c2b45" }}>Unmapped</span>
            <span style={S.pill()}>{unmapped.length}</span>
          </div>
          <div style={{ padding: "4px 16px 8px" }}>
            {unmapped.map(a => (
              <div key={a.id} style={{ display: "flex", gap: 16, padding: "6px 0", borderBottom: "1px solid #f5f2ec", fontSize: 13 }}>
                <span style={{ flex: 1 }}>{a.name}</span>
                <span style={{ color: "#8a836f" }}>{a.type}</span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* ExportView                                                                   */
/* ═══════════════════════════════════════════════════════════════════════════ */
function ExportView({ accounts, categories, mapping }) {
  const [active, setActive] = useState("xlsx");
  const [copied, setCopied] = useState(false);

  const allCats = [
    ...categories.pl.map(c => ({ ...c, rt: "pl" })),
    ...categories.bs.map(c => ({ ...c, rt: "bs" })),
  ];
  const catMap = Object.fromEntries(allCats.map(c => [c.id, c]));
  const total = accounts.length;
  const mappedCount = Object.keys(mapping).filter(id => catMap[mapping[id]]).length;

  const buildRows = () => {
    const rows = [["Shortcut", "Account Name", "Report", "Category", "Category Shortcut"]];
    accounts.forEach(a => {
      const cat = catMap[mapping[a.id]];
      rows.push([a.code, a.name, a.reportType.toUpperCase(), cat?.name || "", cat?.shortcut || ""]);
    });
    return rows;
  };

  const downloadXLSX = () => {
    const rows = buildRows();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    // Column widths
    ws["!cols"] = [{ wch: 22 }, { wch: 45 }, { wch: 10 }, { wch: 30 }, { wch: 18 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Mapping");
    XLSX.writeFile(wb, "xero-chart-mapping.xlsx");
  };

  const csvContent = () =>
    buildRows().map(r => r.map(v => `"${String(v || "").replace(/"/g, '""')}"`).join(",")).join("\r\n");

  const jsonContent = () => JSON.stringify({
    generated: new Date().toISOString(),
    summary: { total, mapped: mappedCount, unmapped: total - mappedCount },
    pl: categories.pl.map(c => ({
      name: c.name, shortcut: c.shortcut,
      accounts: accounts.filter(a => mapping[a.id] === c.id).map(a => ({ shortcut: a.code, name: a.name })),
    })),
    bs: categories.bs.map(c => ({
      name: c.name, shortcut: c.shortcut,
      accounts: accounts.filter(a => mapping[a.id] === c.id).map(a => ({ shortcut: a.code, name: a.name })),
    })),
    unmapped: accounts.filter(a => !catMap[mapping[a.id]]).map(a => ({ shortcut: a.code, name: a.name })),
  }, null, 2);

  const textContent = active === "csv" ? csvContent() : jsonContent();

  const copy = () => {
    navigator.clipboard.writeText(textContent).then(() => {
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    });
  };

  const stats = [
    [total,               "Total accounts",   "#1c2b45"],
    [mappedCount,         "Mapped",           "#1b5e4d"],
    [total - mappedCount, "Unmapped",         total - mappedCount > 0 ? "#b83232" : "#8a836f"],
    [categories.pl.length,"P&L categories",   "#1c2b45"],
    [categories.bs.length,"BS categories",    "#1c2b45"],
  ];

  return (
    <div style={{ maxWidth: 900, margin: "0 auto", padding: "32px 24px" }}>
      <h1 style={{ fontSize: 26, fontWeight: 700, color: "#1c2b45", marginBottom: 6, marginTop: 0 }}>Export</h1>
      <p style={{ color: "#8a836f", fontSize: 15, marginBottom: 24 }}>
        Download your completed mapping as Excel, or copy as CSV / JSON.
      </p>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: 12, marginBottom: 28 }}>
        {stats.map(([n, label, color]) => (
          <div key={label} style={{ ...S.card, padding: "14px 16px" }}>
            <div style={{ fontSize: 24, fontWeight: 700, color }}>{n}</div>
            <div style={{ color: "#8a836f", fontSize: 12 }}>{label}</div>
          </div>
        ))}
      </div>

      {/* Excel download — primary action */}
      <div style={{ ...S.card, padding: "20px 24px", marginBottom: 20, display: "flex", alignItems: "center", gap: 20 }}>
        <div style={{ flex: 1 }}>
          <div style={{ fontWeight: 700, fontSize: 15, color: "#1c2b45", marginBottom: 4 }}>Excel (.xlsx)</div>
          <div style={{ fontSize: 13, color: "#8a836f" }}>
            Formatted spreadsheet with column widths set — opens directly in Excel.
          </div>
        </div>
        <button onClick={downloadXLSX} style={{ ...S.primary, padding: "10px 28px", fontSize: 14, flexShrink: 0 }}>
          Download Excel
        </button>
      </div>

      {/* CSV / JSON text panel */}
      <div style={{ ...S.card, overflow: "hidden" }}>
        <div style={{ display: "flex", alignItems: "center", borderBottom: "1px solid #eae6de", padding: "0 16px" }}>
          {[["csv","CSV"],["json","JSON"]].map(([id, label]) => (
            <button key={id} onClick={() => { setActive(id); setCopied(false); }}
              style={{
                padding: "12px 20px", border: "none",
                borderBottom: active === id ? "2px solid #1c2b45" : "2px solid transparent",
                background: "none", fontWeight: 600, fontSize: 13, cursor: "pointer",
                color: active === id ? "#1c2b45" : "#8a836f", fontFamily: "inherit",
                marginBottom: -1,
              }}>
              {label}
            </button>
          ))}
          <div style={{ marginLeft: "auto", paddingRight: 4 }}>
            <button onClick={copy} style={{
              ...S.primary, padding: "7px 18px", fontSize: 13,
              background: copied ? "#1b5e4d" : "#1c2b45", transition: "background 0.2s",
            }}>
              {copied ? "Copied!" : `Copy ${active.toUpperCase()}`}
            </button>
          </div>
        </div>
        <textarea readOnly value={textContent}
          style={{
            width: "100%", height: 280, padding: 16, border: "none", outline: "none",
            resize: "none", fontFamily: "monospace", fontSize: 11, lineHeight: 1.6,
            background: "#fafaf8", color: "#1c2b45", boxSizing: "border-box",
          }}
        />
        <div style={{ padding: "10px 16px", borderTop: "1px solid #eae6de", background: "#f5f3ee", fontSize: 12, color: "#8a836f" }}>
          {active === "csv" ? "Paste into Excel or save as .csv" : "Paste into a .json file or reporting tool"}
        </div>
      </div>
    </div>
  );
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/* Root                                                                         */
/* ═══════════════════════════════════════════════════════════════════════════ */
export default function XeroMapper() {
  const [view, setView] = useState("structure");
  const [accounts, setAccounts] = useState(STANDARD_ACCOUNTS);
  const [categories, setCategories] = useState({ pl: [], bs: [] });
  const [mapping, setMapping] = useState({});
  const [activeReport, setActiveReport] = useState("pl");
  const customFileRef = useRef();

  const loadCustomAccounts = file => {
    if (!file) return;
    const n = file.name.toLowerCase();
    if (n.endsWith(".csv")) {
      Papa.parse(file, { header: true, skipEmptyLines: true, complete: r => {
        const accts = parseCOA(r);
        if (accts.length) { setAccounts(accts); setMapping({}); }
      }});
    } else if (n.endsWith(".xlsx") || n.endsWith(".xls")) {
      const reader = new FileReader();
      reader.onload = e => {
        const accts = parseXLSXAccounts(new Uint8Array(e.target.result));
        if (accts.length) { setAccounts(accts); setMapping({}); }
      };
      reader.readAsArrayBuffer(file);
    }
  };

  const STEPS = ["structure", "map", "report", "export"];
  const LABELS = ["Structure", "Map", "Report", "Export"];

  return (
    <div style={{ background: "#f0ece4", fontFamily: "system-ui, -apple-system, sans-serif", color: "#1c2b45" }}>
      <div style={{ background: "#1c2b45", padding: "0 20px", display: "flex", alignItems: "center", height: 52 }}>
        <span style={{ fontSize: 15, fontWeight: 700, color: "#fff", letterSpacing: "0.03em" }}>
          XeroMapper
        </span>
        <nav style={{ display: "flex", gap: 2, margin: "0 auto" }}>
          {STEPS.map((s, i) => (
            <button key={s} onClick={() => setView(s)}
              style={{
                padding: "5px 14px", borderRadius: 4, border: "none", cursor: "pointer",
                background: view === s ? "rgba(255,255,255,0.15)" : "transparent",
                color: view === s ? "#fff" : "rgba(255,255,255,0.65)",
                fontSize: 13, fontWeight: 600, fontFamily: "inherit",
              }}>
              <span style={{ fontSize: 10, opacity: 0.5, marginRight: 4 }}>{i + 1}</span>
              {LABELS[i]}
            </button>
          ))}
        </nav>
        <button onClick={() => customFileRef.current.click()}
          style={{
            background: "rgba(255,255,255,0.1)", border: "1px solid rgba(255,255,255,0.2)",
            borderRadius: 5, padding: "5px 12px", fontSize: 12,
            color: "rgba(255,255,255,0.75)", cursor: "pointer", fontFamily: "inherit", fontWeight: 600,
          }}>
          Load custom accounts
        </button>
        <input ref={customFileRef} type="file" accept=".csv,.xlsx,.xls"
          style={{ display: "none" }}
          onChange={e => { loadCustomAccounts(e.target.files[0]); e.target.value = ""; }}
        />
      </div>

      <div style={{ minHeight: 600 }}>
        {view === "structure" && (
          <StructureView categories={categories} setCategories={setCategories} accounts={accounts} mapping={mapping} />
        )}
        {view === "map" && (
          <MapView accounts={accounts} categories={categories} mapping={mapping}
            setMapping={setMapping} activeReport={activeReport} setActiveReport={setActiveReport} />
        )}
        {view === "report" && (
          <ReportView accounts={accounts} categories={categories} mapping={mapping} />
        )}
        {view === "export" && (
          <ExportView accounts={accounts} categories={categories} mapping={mapping} />
        )}
      </div>
    </div>
  );
}
