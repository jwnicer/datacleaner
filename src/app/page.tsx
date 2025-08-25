
"use client";

import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";

/**
 * Revised UI – Batch 3 (Mapper & Rules + Issues Preview)
 * -----------------------------------------------------------------
 * What this batch adds on top of Batch 2:
 *  - Per‑column Rules UI (chips) with parameters
 *  - "+ Add rule" menu filtered by column type
 *  - Packages: save current selection, apply, or apply subset
 *  - Issues Preview before cleaning (row+column, suggested fixes)
 *  - Filterable Issues Table (search, by column, by rule)
 *
 * NOTE: Cleaning & export will be fully wired in Batch 4.
 */

// ================= i18n (minimal keys used in this batch) =================
const STRINGS = {
  en: {
    title: "Data Cleaner (No‑AI)",
    subtitle: "Upload → Map → Review → Clean → Export",
    step1: "Upload",
    step2: "Mapper & Rules",
    step3: "Review Issues",
    step4: "Clean & Export",
    step5: "Manage",
    uploadHeader: "1) Upload CSV or Excel",
    uploadSub: "Your data stays on your device. Processed locally in the browser.",
    mapperHeader: "2) Mapper & Rule Selection",
    datasetSummary: "Dataset summary",
    rows: "rows",
    columns: "columns",
    column: "Column",
    inferredType: "Inferred Type",
    override: "Override",
    previewIssues: "Preview Detected Issues",
    tipBuildPkg: "Tip: Build a package from selected columns, then apply it elsewhere.",
    back: "Back",
    continue: "Continue",
    reviewHeader: "3) Detected Issues Before Cleaning",
    totalIssues: "Total issues",
    issuesByColumn: "Issues by column",
    approve: "Approve",
    backToMapper: "Back to Mapper",
    searchValue: "Search value…",
    filterByColumn: "Filter by column",
    filterByRule: "Filter by rule id",
    showing: "Showing",
    of: "of",
  },
};

// ================= Data types & Rules registry =================
const DATA_TYPES = ["string", "number", "integer", "date", "boolean", "email", "url"];

const RULES_REGISTRY = [
  { id: "required", name: "Required (non-empty)", appliesTo: DATA_TYPES, params: [], isTransform: false },
  { id: "trim", name: "Trim whitespace", appliesTo: ["string", "email", "url"], params: [], isTransform: true },
  { id: "normalizeWhitespace", name: "Normalize inner whitespace", appliesTo: ["string"], params: [], isTransform: true },
  { id: "lowercase", name: "Lowercase", appliesTo: ["string", "email", "url"], params: [], isTransform: true },
  { id: "uppercase", name: "Uppercase", appliesTo: ["string"], params: [], isTransform: true },
  { id: "titlecase", name: "Title Case", appliesTo: ["string"], params: [], isTransform: true },
  { id: "emailFormat", name: "Valid email format", appliesTo: ["string", "email"], params: [], isTransform: false },
  { id: "urlFormat", name: "Valid URL format", appliesTo: ["string", "url"], params: [], isTransform: false },
  { id: "numericCast", name: "Cast to number", appliesTo: ["string", "number", "integer"], params: [], isTransform: true },
  { id: "numberRange", name: "Number in range", appliesTo: ["number", "integer"], params: [
    { key: "min", label: "Min", type: "number", optional: true },
    { key: "max", label: "Max", type: "number", optional: true },
  ], isTransform: false },
  { id: "dateParse", name: "Parse date -> YYYY-MM-DD", appliesTo: ["string", "date"], params: [], isTransform: true },
  { id: "unique", name: "Unique in column", appliesTo: ["string", "number", "integer", "email", "url"], params: [], isTransform: false },
  { id: "regex", name: "Match regex (validate)", appliesTo: DATA_TYPES, params: [
    { key: "pattern", label: "Pattern", type: "string", optional: false },
    { key: "flags", label: "Flags", type: "string", optional: true },
  ], isTransform: false },
];

// ================= Utilities =================
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const looksLikeEmail = (s: any) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(asString(s).trim());
const looksLikeURL = (s: any) => { try { const u = new URL(asString(s).trim()); return !!u.hostname; } catch { return false; } };
const looksLikeBoolean = (s: any) => ["true","false","yes","no","y","n","1","0"].includes(asString(s).trim().toLowerCase());
const numericish = (s: any) => { if (typeof s === "number") return true; const v = asString(s); if (!v) return false; return !isNaN(Number(v.replace(/,/g, ""))); };
const integerish = (s: any) => { if (!numericish(s)) return false; const n = Number(asString(s).replace(/,/g, "")); return Number.isInteger(n); };
const dateish = (s: any) => { if (s instanceof Date) return true; const str = asString(s).trim(); if (!str) return false; const d = dayjs(str); return d.isValid(); };
const titleCase = (str: any) => asString(str).toLowerCase().replace(/\b([a-z])(\w*)/g, (_: any, a: string, b: string) => a.toUpperCase() + b);

function detectColumnType(values: any[]) {
  const sample = values.filter((v) => !isEmpty(v)).slice(0, 200);
  if (sample.length === 0) return "string";
  const tests = {
    email: sample.filter(looksLikeEmail).length / sample.length,
    url: sample.filter(looksLikeURL).length / sample.length,
    boolean: sample.filter(looksLikeBoolean).length / sample.length,
    integer: sample.filter(integerish).length / sample.length,
    number: sample.filter(numericish).length / sample.length,
    date: sample.filter(dateish).length / sample.length,
  };
  if (tests.email > 0.8) return "email";
  if (tests.url > 0.8) return "url";
  if (tests.boolean > 0.8) return "boolean";
  if (tests.integer > 0.8) return "integer";
  if (tests.number > 0.8) return "number";
  if (tests.date > 0.6) return "date";
  return "string";
}

// Download helpers
function downloadBlob(content: any, filename: string, contentType: string) {
  const blob = new Blob([content], { type: contentType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = filename; a.click(); URL.revokeObjectURL(url);
}
function exportAsCSV(rows: any[], filename = "cleaned.csv") { const csv = Papa.unparse(rows, { quotes: false }); downloadBlob(csv, filename, "text/csv;charset=utf-8;"); }
function exportAsXLSX(rows: any[], filename = "cleaned.xlsx") { const ws = XLSX.utils.json_to_sheet(rows); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Sheet1"); XLSX.writeFile(wb, filename); }
function importJSON(file: File, onData: (data: any) => void) { const reader = new FileReader(); reader.onload = (e) => { try { const data = JSON.parse(e.target!.result as string); onData(data); } catch { alert("Invalid JSON"); } }; reader.readAsText(file); }

// ================= Rule Execution =================
function runRuleOnValue(rule: { id: string }, value: any, column: string, params: any) {
  const v0 = value; const vStr = asString(value);
  switch (rule.id) {
    case 'required': { if (isEmpty(v0)) return { issue: 'Empty required value', after: v0 }; return { ok: true, after: v0 }; }
    case 'trim': { const after = vStr.trim(); if (after !== v0) return { issue: 'Trimmed whitespace', after }; return { ok: true, after }; }
    case 'normalizeWhitespace': { const after = vStr.replace(/\s+/g, ' '); if (after !== v0) return { issue: 'Normalized inner whitespace', after }; return { ok: true, after }; }
    case 'lowercase': { const after = vStr.toLowerCase(); if (after !== v0) return { issue: 'Lowercased', after }; return { ok: true, after }; }
    case 'uppercase': { const after = vStr.toUpperCase(); if (after !== v0) return { issue: 'Uppercased', after }; return { ok: true, after }; }
    case 'titlecase': { const after = titleCase(vStr); if (after !== v0) return { issue: 'Title-cased', after }; return { ok: true, after }; }
    case 'emailFormat': { if (!isEmpty(v0) && !looksLikeEmail(v0)) return { issue: 'Invalid email format', after: v0 }; return { ok: true, after: v0 }; }
    case 'urlFormat': { if (!isEmpty(v0) && !looksLikeURL(v0)) return { issue: 'Invalid URL format', after: v0 }; return { ok: true, after: v0 }; }
    case 'numericCast': { if (isEmpty(v0)) return { ok: true, after: v0 }; const s = vStr.replace(/,/g, ''); const n = Number(s); if (Number.isNaN(n)) return { issue: 'Cannot cast to number', after: v0 }; return { issue: v0 !== n ? 'Casted to number' : undefined, after: n }; }
    case 'numberRange': { if (isEmpty(v0)) return { ok: true, after: v0 }; const n = typeof v0 === 'number' ? v0 : Number(vStr.replace(/,/g, '')); if (Number.isNaN(n)) return { issue: 'Not a number', after: v0 }; const { min, max } = params || {}; if (min !== undefined && n < Number(min)) return { issue: `Below min ${min}`, after: v0 }; if (max !== undefined && n > Number(max)) return { issue: `Above max ${max}`, after: v0 }; return { ok: true, after: v0 }; }
    case 'dateParse': { if (isEmpty(v0)) return { ok: true, after: v0 }; const d = dayjs(v0); if (!d.isValid()) return { issue: 'Unparseable date', after: v0 }; const after = d.format('YYYY-MM-DD'); if (after !== v0) return { issue: 'Reformatted date', after }; return { ok: true, after }; }
    case 'unique': { return { ok: true, after: v0 }; }
    case 'regex': { const { pattern, flags } = params || {}; if (!pattern) return { ok: true, after: v0 }; try { const re = new RegExp(pattern, flags || undefined); if (!isEmpty(v0) && !re.test(asString(v0))) return { issue: `Does not match /${pattern}/${flags||''}`, after: v0 }; return { ok: true, after: v0 }; } catch { return { issue: 'Bad regex pattern', after: v0 }; } }
    default: return { ok: true, after: v0 };
  }
}
function runRulesOnCell(rulesForCol: any[], value: any, column: string) {
  let after = value; const cellIssues: any[] = [];
  for (const r of rulesForCol) { const res = runRuleOnValue(r, after, column, r.params); if (res.issue) cellIssues.push({ ruleId: r.id, message: res.issue, before: after, after: res.after }); after = res.after; }
  return { after, cellIssues };
}
function computeUniqueIssues(data: any[], column: string) { const seen = new Set(); const dups = new Set(); data.forEach((row) => { const key = JSON.stringify(row[column]); if (seen.has(key)) dups.add(key); else seen.add(key); }); return { isDup: (v: any) => dups.has(JSON.stringify(v)) }; }

// ================= LocalStorage keys =================
const PKG_KEY = "dataCleaner_rulePackages_v1";
const HIDDEN_RULES_KEY = "dataCleaner_hiddenRules_v1";
const load = (k: string, fallback: any) => { try { return JSON.parse(localStorage.getItem(k) || JSON.stringify(fallback)); } catch { return fallback; } };
const save = (k: string, v: any) => localStorage.setItem(k, JSON.stringify(v));

// ================= Subcomponents =================
function Th({ children }: { children: React.ReactNode }) { return <th className="text-left p-3 border-b border-gray-200 font-medium text-gray-700">{children}</th>; }
function Card({ children }: { children: React.ReactNode }) { return <section className="rounded-2xl shadow bg-white border border-gray-200 p-6">{children}</section>; }
function SectionHeader({ title, subtitle }: { title: string, subtitle?: string }) { return (<div className="mb-4"><div className="text-lg font-semibold">{title}</div>{subtitle && <div className="text-sm text-gray-500">{subtitle}</div>}</div>); }

function RulePill({ rule, onRemove, onParamChange }: { rule: any, onRemove: () => void, onParamChange: (key: string, value: any) => void}) {
  const def = RULES_REGISTRY.find((r) => r.id === rule.id);
  return (
    <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
      <span className="text-xs font-medium">{def?.name || rule.id}</span>
      {def?.params?.length ? (
        <div className="flex items-center gap-1">
          {def.params.map((p) => (
            <label key={p.key} className="text-[10px] text-indigo-900/80">
              {p.label}:{" "}
              <input
                className="border rounded px-1 py-0.5 text-[10px] w-20"
                type={p.type === "number" ? "number" : "text"}
                value={rule.params?.[p.key] ?? ""}
                onChange={(e) => onParamChange(p.key, e.target.value)}
                placeholder={p.optional ? "(opt)" : ""}
              />
            </label>
          ))}
        </div>
      ) : null}
      <button onClick={onRemove} className="text-xs text-indigo-900/60 hover:text-red-600" aria-label="Remove rule">×</button>
    </div>
  );
}

function RuleAdder({ colType, hiddenRuleIds = [], onAdd }: { colType: string, hiddenRuleIds: string[], onAdd: (ruleId: string) => void }) {
  const options = RULES_REGISTRY.filter((r) => r.appliesTo.includes(colType) && !hiddenRuleIds.includes(r.id));
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const filtered = options.filter((o) => o.name.toLowerCase().includes(search.toLowerCase()));
  return (
    <div className="relative inline-block">
      <button onClick={() => setOpen((v) => !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">+ Add rule</button>
      {open && (
        <div className="absolute right-0 mt-2 w-80 bg-white border rounded-2xl shadow-xl z-10 p-2">
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search rules..." className="w-full border rounded-lg px-2 py-1 text-sm mb-2" />
          <div className="max-h-64 overflow-auto mt-2">
            {filtered.map((o) => (
              <button key={o.id} onClick={() => { onAdd(o.id); setOpen(false); }} className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-gray-50 text-sm">{o.name}</button>
            ))}
            {filtered.length === 0 && (<div className="text-xs text-gray-500 px-2 py-1">No rules for '{colType}'</div>)}
          </div>
        </div>
      )}
    </div>
  );
}

function PackageControls({ packages, onCreate, onApply, onApplySubset, onDelete, onManage }: { packages: any[], onCreate: (name: string) => void, onApply: (name: string) => void, onApplySubset: (name: string, ruleIds: string[]) => void, onDelete: (name: string) => void, onManage?: () => void }) {
  const [pkgName, setPkgName] = useState("");
  const [selected, setSelected] = useState("");
  const [showSubset, setShowSubset] = useState(false);
  const pkg = packages.find((p) => p.name === selected);
  const [subset, setSubset] = useState(new Set<string>());
  useEffect(() => { if (pkg) setSubset(new Set(pkg.rules.map((r: any) => r.id))); }, [selected, pkg]);
  const toggleSubset = (id: string) => setSubset((prev) => { const next = new Set(Array.from(prev)); if (next.has(id)) next.delete(id); else next.add(id); return next; });

  return (
    <div className="flex items-center gap-2">
      <input value={pkgName} onChange={(e) => setPkgName(e.target.value)} placeholder="New package name" className="border rounded-lg px-2 py-1 text-sm" />
      <button onClick={() => { if (pkgName.trim()) { onCreate(pkgName.trim()); setPkgName(""); } }} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Save as Package</button>

      <select value={selected} onChange={(e) => setSelected(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
        <option value="">Select package</option>
        {packages.map((p) => (<option key={p.name} value={p.name}>{p.name}</option>))}
      </select>
      <button onClick={() => selected && onApply(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply</button>
      <button onClick={() => selected && setShowSubset(true)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply some…</button>
      <button onClick={() => selected && onDelete(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50 text-red-600">Delete</button>
      {onManage && <button onClick={onManage} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Manage</button>}

      {showSubset && pkg && (
        <div className="fixed inset-0 z-30 bg-black/30 grid place-items-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg p-4">
            <div className="flex items-center justify-between mb-2">
              <div className="font-semibold">Apply some rules from: {pkg.name}</div>
              <button onClick={() => setShowSubset(false)} className="px-2 py-1 rounded-lg border">Close</button>
            </div>
            <div className="max-h-80 overflow-auto space-y-1">
              {pkg.rules.map((r: any) => (
                <label key={r.id} className="flex items-center gap-2 text-sm">
                  <input type="checkbox" checked={subset.has(r.id)} onChange={() => toggleSubset(r.id)} />
                  <span className="font-medium">{r.id}</span>
                </label>
              ))}
            </div>
            <div className="mt-3 flex items-center justify-end gap-2">
              <button onClick={() => { onApplySubset && onApplySubset(pkg.name, Array.from(subset)); setShowSubset(false); }} className="px-3 py-1.5 rounded-xl bg-indigo-600 text-white">Apply selected</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function IssuesTable({ issues }: { issues: any[] }) {
  const [q, setQ] = useState("");
  const [col, setCol] = useState("");
  const [rule, setRule] = useState("");
  const filtered = useMemo(() => (issues||[]).filter((i) => {
    const Q = q.trim().toLowerCase();
    if (Q && !String(i.before ?? "").toLowerCase().includes(Q) && !String(i.after ?? "").toLowerCase().includes(Q) && !String(i.message ?? "").toLowerCase().includes(Q)) return false;
    if (col && i.column !== col) return false;
    if (rule && i.ruleId !== rule) return false;
    return true;
  }), [issues, q, col, rule]);
  const uniqueCols = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.column))).sort(), [issues]);
  const uniqueRules = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.ruleId))).sort(), [issues]);

  return (
    <div>
      <div className="flex flex-wrap gap-2 mb-2">
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search value…" className="border rounded-lg px-2 py-1 text-sm" />
        <select value={col} onChange={(e) => setCol(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
          <option value="">Filter by column</option>
          {uniqueCols.map((c) => (<option key={c} value={c}>{c}</option>))}
        </select>
        <select value={rule} onChange={(e) => setRule(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
          <option value="">Filter by rule id</option>
          {uniqueRules.map((r) => (<option key={r} value={r}>{r}</option>))}
        </select>
        <span className="text-sm text-gray-500 self-center">Showing {filtered.length} of {(issues||[]).length}</span>
      </div>
      <div className="overflow-auto border rounded-2xl max-h-[50vh]">
        <table className="min-w-full text-xs">
          <thead className="bg-gray-50 sticky top-0">
            <tr>
              <Th>Row</Th>
              <Th>Column</Th>
              <Th>Rule</Th>
              <Th>Issue</Th>
              <Th>Before</Th>
              <Th>Suggested</Th>
            </tr>
          </thead>
          <tbody>
            {filtered.slice(0, 2000).map((i, idx) => (
              <tr key={idx} className={idx % 2 ? 'bg-gray-50' : 'bg-white'}>
                <td className="p-2 border-b">{i.rowIndex}</td>
                <td className="p-2 border-b">{i.column}</td>
                <td className="p-2 border-b">{i.ruleId}</td>
                <td className="p-2 border-b">{i.message}</td>
                <td className="p-2 border-b">{String(i.before ?? "")}</td>
                <td className="p-2 border-b">{String(i.after ?? "")}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="text-xs text-gray-500 mt-2">Showing up to 2,000 issues here for performance. Export the full issue report if needed.</div>
    </div>
  );
}

function exportIssuesCSV(issues: any[]) {
  const rows = (issues||[]).map((i) => ({ Row: i.rowIndex, Column: i.column, Rule: i.ruleId, Issue: i.message, Before: i.before, Suggested: i.after }));
  exportAsCSV(rows, "issues.csv");
}

// ================= Main Component =================
export default function DataCleaner_Batch3() {
  const t = (k: keyof typeof STRINGS['en']) => STRINGS.en[k] ?? k;

  // Steps & state
  const [step, setStep] = useState(1);
  const [fileMeta, setFileMeta] = useState<{name: string, type: string} | null>(null);
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [colTypes, setColTypes] = useState<{[key: string]: string}>({});
  const [rulesByCol, setRulesByCol] = useState<{[key: string]: any[]}>({});
  const [selection, setSelection] = useState<{[key: string]: boolean}>({});
  const [issues, setIssues] = useState<any[]>([]);
  const [packages, setPackages] = useState(load(PKG_KEY, []));
  const [hiddenRuleIds, setHiddenRuleIds] = useState(load(HIDDEN_RULES_KEY, []));

  // Seed starter packages if none exist
  useEffect(() => {
    if (!packages || packages.length === 0) {
      const starters = [
        { name: "Common Text Hygiene", rules: [ { id: "trim" }, { id: "normalizeWhitespace" }, { id: "titlecase" } ] },
        { name: "Email Hygiene", rules: [ { id: "trim" }, { id: "lowercase" }, { id: "emailFormat" }, { id: "unique" } ] },
        { name: "Date Standard", rules: [ { id: "trim" }, { id: "dateParse" } ] },
        { name: "Numeric Standard", rules: [ { id: "trim" }, { id: "numericCast" }, { id: "numberRange", params: {} } ] },
      ]; setPackages(starters); save(PKG_KEY, starters);
    }
  }, [packages]);

  // Parsing
  async function handleFile(file: File | undefined) {
    if (!file) return;
    setFileMeta({ name: file.name, type: file.type });
    const name = file.name.toLowerCase();
    if (name.endsWith('.csv')) {
      return new Promise<void>((resolve, reject) => {
        Papa.parse(file, {
          header: true, skipEmptyLines: true,
          complete: (result) => {
            const rows = result.data as any[]; setRawRows(rows);
            const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r)))); setColumns(cols);
            const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
            const rb: {[key: string]: any[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb);
            setStep(2); resolve();
          }, error: (err: any) => { alert(err?.message || 'Parse error'); reject(err); },
        });
      });
    } else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
      const buf = await file.arrayBuffer(); const wb = XLSX.read(buf, { type: 'array' }); const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' }) as any[]; setRawRows(rows);
      const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r)))); setColumns(cols);
      const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
      const rb: {[key: string]: any[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb); setStep(2);
    } else { alert('Unsupported file type. Upload CSV or Excel'); }
  }

  // Rules CRUD
  function addRule(col: string, ruleId: string) {
    const rule = RULES_REGISTRY.find((r) => r.id === ruleId); if (!rule) return;
    setRulesByCol((prev) => ({ ...prev, [col]: [...(prev[col] || []), { id: rule.id, params: {} }] }));
  }
  function removeRule(col: string, idx: number) { setRulesByCol((prev) => ({ ...prev, [col]: (prev[col] || []).filter((_, i) => i !== idx) })); }
  function updateRuleParams(col: string, idx: number, key: string, value: any) { setRulesByCol((prev) => { const arr = [...(prev[col] || [])]; arr[idx] = { ...arr[idx], params: { ...(arr[idx].params || {}), [key]: value } }; return { ...prev, [col]: arr }; }); }

  // Packages
  function createPackageFromSelected(name: string) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (colsSelected.length === 0) return alert('Select columns first.');
    const allRules: any[] = []; colsSelected.forEach((c) => { (rulesByCol[c] || []).forEach((r) => allRules.push({ id: r.id, params: r.params || {} })); });
    const unique: any[] = []; const seen = new Set();
    allRules.forEach((r) => { const key = r.id + '::' + JSON.stringify(r.params || {}); if (!seen.has(key)) { seen.add(key); unique.push(r); } });
    const newPkgs = [...packages, { name, rules: unique }]; setPackages(newPkgs); save(PKG_KEY, newPkgs);
  }
  function applyPackageToSelected(name: string) {
    const pkg = packages.find((p: any) => p.name === name); if (!pkg) return;
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (colsSelected.length === 0) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; (pkg as any).rules.forEach((r: any) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function applyPackageSubsetToSelected(name: string, ruleIds: string[]) {
    const pkg = packages.find((p: any) => p.name === name); if (!pkg) return;
    const subset = (pkg as any).rules.filter((r: any) => ruleIds.includes(r.id));
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (colsSelected.length === 0) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; subset.forEach((r: any) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function deletePackage(name: string) { const newPkgs = packages.filter((p: any) => p.name !== name); setPackages(newPkgs); save(PKG_KEY, newPkgs); }

  // Issues Preview
  function previewIssues() {
    if (!rawRows.length) return;
    const newIssues: any[] = [];
    rawRows.forEach((row, ri) => {
      columns.forEach((col) => {
        const rlist = rulesByCol[col] || []; if (!rlist.length) return;
        const { cellIssues } = runRulesOnCell(rlist, row[col], col);
        if (cellIssues.length) cellIssues.forEach((ci) => newIssues.push({ rowIndex: ri + 2, column: col, ruleId: ci.ruleId, message: ci.message, before: ci.before, after: ci.after }));
      });
    });
    // Unique checks
    columns.forEach((col) => {
      const rlist = rulesByCol[col] || []; if (!rlist.some((r) => r.id === 'unique')) return;
      const { isDup } = computeUniqueIssues(rawRows, col);
      rawRows.forEach((row, ri) => { if (isDup(row[col])) newIssues.push({ rowIndex: ri + 2, column: col, ruleId: 'unique', message: 'Duplicate value in column', before: row[col], after: row[col] }); });
    });
    setIssues(newIssues); setStep(3);
  }

  const issueCounts = useMemo(() => { const byCol: {[key: string]: number} = {}; issues.forEach((i) => { byCol[i.column] = (byCol[i.column] || 0) + 1; }); return { total: issues.length, byCol }; }, [issues]);
  const allColumnsSelected = columns.length > 0 && columns.every((c) => selection[c]);
  const toggleSelectAll = (val: boolean) => setSelection(Object.fromEntries(columns.map((c) => [c, val])));

  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900">
      {/* Header */}
      <header className="sticky top-0 z-20 bg-white/80 backdrop-blur border-b border-gray-200">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-indigo-600 text-white grid place-items-center font-bold">DC</div>
            <div>
              <h1 className="text-xl font-semibold">{t('title')}</h1>
              <p className="text-xs text-gray-500">{t('subtitle')}</p>
            </div>
          </div>
          <nav className="flex items-center gap-2 text-sm">
            {[1,2,3,4,5].map((id) => (
              <button key={id} onClick={() => setStep(id)} className={`px-3 py-1.5 rounded-xl border ${step===id? 'bg-indigo-600 text-white border-indigo-600' : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-100'}`}>{id}. {STRINGS.en[`step${id}` as keyof typeof STRINGS['en']]}</button>
            ))}
          </nav>
        </div>
      </header>

      {/* Main */}
      <main className="mx-auto max-w-7xl px-4 py-6 space-y-6">
        {step === 1 && (
          <Card>
            <SectionHeader title={t('uploadHeader')} subtitle={t('uploadSub')} />
            <div className="border-2 border-dashed rounded-2xl p-10 grid place-items-center">
              <input type="file" accept=".csv,.xlsx,.xls" onChange={(e) => handleFile(e.target.files?.[0])} className="block w-full text-sm text-gray-700 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100" />
            </div>
            {fileMeta && (<div className="mt-4 text-sm text-gray-700"><span className="font-medium">{fileMeta.name}</span> — {rawRows.length} {t('rows')}</div>)}
          </Card>
        )}

        {step === 2 && (
          <Card>
            <SectionHeader title={t('mapperHeader')} />
            <div className="flex items-center justify-between mb-4">
              <div className="flex items-center gap-2">
                <button onClick={() => toggleSelectAll(!allColumnsSelected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{allColumnsSelected ? 'Unselect all' : 'Select all'}</button>
                <PackageControls
                  packages={packages}
                  onCreate={(name) => createPackageFromSelected(name)}
                  onApply={(name) => applyPackageToSelected(name)}
                  onApplySubset={(name, ids) => applyPackageSubsetToSelected(name, ids)}
                  onDelete={(name) => deletePackage(name)}
                />
              </div>
              <div>
                <button onClick={() => previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">{t('previewIssues')}</button>
              </div>
            </div>

            <div className="overflow-auto border rounded-2xl">
              <table className="min-w-full text-sm">
                <thead className="bg-gray-50 sticky top-0 z-10">
                  <tr>
                    <Th />
                    <Th>{t('column')}</Th>
                    <Th>{t('inferredType')}</Th>
                    <Th>{t('override')}</Th>
                    <Th>Rules</Th>
                    <Th>Actions</Th>
                  </tr>
                </thead>
                <tbody>
                  {columns.map((col, idx) => (
                    <tr key={col} className={idx % 2 ? 'bg-gray-50' : 'bg-white'}>
                      <td className="p-3 border-b align-top">
                        <input type="checkbox" checked={!!selection[col]} onChange={(e) => setSelection((s) => ({ ...s, [col]: e.target.checked }))} />
                      </td>
                      <td className="p-3 border-b align-top font-medium">{col}</td>
                      <td className="p-3 border-b align-top text-gray-600">{colTypes[col]}</td>
                      <td className="p-3 border-b align-top">
                        <select value={colTypes[col]} onChange={(e) => setColTypes((t) => ({ ...t, [col]: e.target.value }))} className="border rounded-lg px-2 py-1">
                          {DATA_TYPES.map((t) => (<option key={t} value={t}>{t}</option>))}
                        </select>
                      </td>
                      <td className="p-3 border-b align-top">
                        <div className="flex flex-wrap gap-2">
                          {(rulesByCol[col] || []).map((r, i) => (
                            <RulePill key={col+i} rule={r} onRemove={() => removeRule(col, i)} onParamChange={(key, val) => updateRuleParams(col, i, key, val)} />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <RuleAdder colType={colTypes[col]} hiddenRuleIds={hiddenRuleIds} onAdd={(ruleId) => addRule(col, ruleId)} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">{t('tipBuildPkg')}</div>
              <div className="flex items-center gap-2">
                <button onClick={() => setStep(1)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{t('back')}</button>
                <button onClick={() => previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">{t('previewIssues')}</button>
              </div>
            </div>
          </Card>
        )}

        {step === 3 && (
          <Card>
            <SectionHeader title={t('reviewHeader')} />
            <div className="flex items-center justify-between mb-4">
              <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{t('backToMapper')}</button>
              <button onClick={() => alert('Approved. Cleaning is in Batch 4.')} className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700">{t('approve')}</button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-2xl">
                <div className="text-sm text-gray-500">{t('totalIssues')}</div>
                <div className="text-2xl font-semibold">{issueCounts.total}</div>
              </div>
              <div className="p-4 border rounded-2xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">{t('issuesByColumn')}</div>
                <div className="flex flex-wrap gap-2">
                  {columns.map((c) => (<span key={c} className="px-2 py-1 rounded-full bg-gray-100 text-xs">{c}: {issueCounts.byCol[c] || 0}</span>))}
                </div>
              </div>
            </div>

            <IssuesTable issues={issues} />

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">We apply transformations (trim, case, parse). Validation-only rules are reported but not auto‑fixed.</div>
              <div className="flex items-center gap-2">
                <button onClick={() => alert('Cleaning is implemented in Batch 4.')} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Next: Cleaning</button>
                <button onClick={() => exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
              </div>
            </div>
          </Card>
        )}

        {step > 3 && (
          <Card><div className="text-sm text-gray-600">Cleaning & export ship in <strong>Batch 4</strong>.</div></Card>
        )}
      </main>
    </div>
  );
}
