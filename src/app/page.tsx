
"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";

/**
 * Revised UI – Batch 6 (Part 3/3)
 * Adds:
 *  • Per‑column BEFORE/AFTER diffs (transforms preview)
 *  • Column Templates (Name, Email, Phone, Date, Currency, URL, Address)
 *  • Bulk Rule Apply to selected columns (with params)
 *  • Issues table keyboard navigation (↑/↓ or j/k; Enter to focus)
 *  • Keeps Part 2 engine: row policies, dedupe, audit, exports
 *
 * Client‑side only; no Firebase/GenKit.
 */

// ===== Types =====
interface RuleDef {
    id: string;
    name: string;
    appliesTo: string[];
    params: { key: string; label: string; type: string; optional?: boolean }[];
    isTransform: boolean;
    builtin?: boolean;
}

interface RuleInstance {
    id: string;
    params: Record<string, any>;
}

interface Package {
    name: string;
    version?: string;
    rules: RuleInstance[];
    history?: any[];
}

interface Issue {
    rowIndex: number;
    column: string;
    ruleId: string;
    message: string;
    before: any;
    after: any;
}

interface AuditLogEntry {
    type: string;
    rowIndex: number;
    column?: string;
    ruleId?: string;
    before?: any;
    after?: any;
    reasons?: { ruleId: string; column: string; message: string }[];
    key?: string;
    keep?: string;
}

interface Summary {
    inRows: number;
    transformed: number;
    droppedValidation: number;
    droppedDedupe: number;
    outRows: number;
}


// ===== Steps =====
const STEPS = [
  { id: 1, name: "Upload" },
  { id: 2, name: "Mapper & Rules" },
  { id: 3, name: "Review & Policies" },
  { id: 4, name: "Clean & Export" },
  { id: 5, name: "Manage" },
];

// ===== Supported data types =====
const DATA_TYPES = ["string", "number", "integer", "date", "boolean", "email", "url"];

// ===== Rule Registry =====
const RULES_REGISTRY: RuleDef[] = [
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
  { id: "dateParse", name: "Parse date → YYYY-MM-DD", appliesTo: ["string", "date"], params: [], isTransform: true },
  { id: "unique", name: "Unique in column (reports only)", appliesTo: ["string", "number", "integer", "email", "url"], params: [], isTransform: false },
  { id: "regex", name: "Match regex (validate)", appliesTo: DATA_TYPES, params: [
    { key: "pattern", label: "Pattern", type: "string", optional: false },
    { key: "flags", label: "Flags", type: "string", optional: true },
  ], isTransform: false },
];

// ===== Templates =====
const COLUMN_TEMPLATES = [
  { key: 'name', label: 'Name', type: 'string', rules: [ {id:'trim'}, {id:'normalizeWhitespace'}, {id:'titlecase'} ] },
  { key: 'email', label: 'Email', type: 'email', rules: [ {id:'trim'}, {id:'lowercase'}, {id:'emailFormat'}, {id:'unique'} ] },
  { key: 'phone', label: 'Phone', type: 'string', rules: [ {id:'trim'}, {id:'normalizeWhitespace'}, {id:'regex', params:{ pattern: "^\\+?[0-9()\\-\\s]{7,}$" }} ] },
  { key: 'date', label: 'Date', type: 'date', rules: [ {id:'trim'}, {id:'dateParse'} ] },
  { key: 'currency', label: 'Currency/Amount', type: 'number', rules: [ {id:'trim'}, {id:'numericCast'} ] },
  { key: 'url', label: 'URL', type: 'url', rules: [ {id:'trim'}, {id:'urlFormat'} ] },
  { key: 'address', label: 'Address', type: 'string', rules: [ {id:'trim'}, {id:'normalizeWhitespace'}, {id:'titlecase'} ] },
];

// ===== Utilities =====
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));
const looksLikeEmail = (s: any) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(asString(s).trim());
const looksLikeURL = (s: any) => { try { const u = new URL(asString(s).trim()); return !!u.hostname; } catch { return false; } };
const looksLikeBoolean = (s: any) => ["true","false","yes","no","y","n","1","0"].includes(asString(s).trim().toLowerCase());
const numericish = (s: any) => { if (typeof s === "number") return true; const v = asString(s); if (!v) return false; return !isNaN(Number(v.replace(/,/g, ""))); };
const integerish = (s: any) => { if (!numericish(s)) return false; const n = Number(asString(s).replace(/,/g, "")); return Number.isInteger(n); };
const dateish = (s: any) => { if (s instanceof Date) return true; const str = asString(s).trim(); if (!str) return false; const d = dayjs(str); return d.isValid(); };
const titleCase = (str: any) => asString(str).toLowerCase().replace(/\b([a-z])(\w*)/g, (_: any, a: string, b: string) => a.toUpperCase() + b);

function detectColumnType(values: any[]) { const sample = values.filter((v) => !isEmpty(v)).slice(0, 200); if (sample.length === 0) return "string"; const tests = { email: sample.filter(looksLikeEmail).length / sample.length, url: sample.filter(looksLikeURL).length / sample.length, boolean: sample.filter(looksLikeBoolean).length / sample.length, integer: sample.filter(integerish).length / sample.length, number: sample.filter(numericish).length / sample.length, date: sample.filter(dateish).length / sample.length }; if (tests.email > 0.8) return "email"; if (tests.url > 0.8) return "url"; if (tests.boolean > 0.8) return "boolean"; if (tests.integer > 0.8) return "integer"; if (tests.number > 0.8) return "number"; if (tests.date > 0.6) return "date"; return "string"; }

// ===== Download helpers =====
function downloadBlob(content: any, filename: string, contentType: string) { const blob = new Blob([content], { type: contentType }); const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = filename; a.click(); URL.revokeObjectURL(url); }
function exportAsCSV(rows: any[], filename = "cleaned.csv") { const csv = Papa.unparse(rows, { quotes: false }); downloadBlob(csv, filename, "text/csv;charset=utf-8;"); }
function exportAsXLSX(rows: any[], filename = "cleaned.xlsx") { const ws = XLSX.utils.json_to_sheet(rows); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Sheet1"); XLSX.writeFile(wb, filename); }
function importJSON(file: File, onData: (data: any) => void) { const reader = new FileReader(); reader.onload = (e: any) => { try { const data = JSON.parse(e.target.result); onData(data); } catch { alert("Invalid JSON"); } }; reader.readAsText(file); }

// ===== Rule execution =====
function runRuleOnValue(rule: RuleInstance, value: any, column: string, params: any) {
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

function runRulesOnCell(rulesForCol: RuleInstance[], value: any, column: string) {
  let after = value; const cellIssues: any[] = [];
  for (const r of rulesForCol) { const res = runRuleOnValue(r, after, column, r.params); if (res.issue) cellIssues.push({ ruleId: r.id, message: res.issue, before: after, after: res.after }); after = res.after; }
  return { after, cellIssues };
}

function computeUniqueIssues(data: any[], column: string) { const seen = new Set(); const dups = new Set(); data.forEach((row) => { const key = JSON.stringify(row[column]); if (seen.has(key)) dups.add(key); else seen.add(key); }); return { isDup: (v: any) => dups.has(JSON.stringify(v)) }; }

// ===== LocalStorage =====
const PKG_KEY = "dataCleaner_rulePackages_v3";
const HIDDEN_RULES_KEY = "dataCleaner_hiddenRules_v1";
const loadPkgs = (): Package[] => { try { return JSON.parse(localStorage.getItem(PKG_KEY) || "[]"); } catch { return []; } };
const savePkgs = (v: Package[]) => localStorage.setItem(PKG_KEY, JSON.stringify(v));
const loadHidden = (): string[] => { try { return JSON.parse(localStorage.getItem(HIDDEN_RULES_KEY) || "[]"); } catch { return []; } };
const saveHidden = (v: string[]) => localStorage.setItem(HIDDEN_RULES_KEY, JSON.stringify(v));

// ===== Policies/Dedupe defaults =====
const DEFAULT_DROP_RULES: {[key: string]: boolean} = { required: true, emailFormat: false, urlFormat: false, numberRange: false, regex: false };

function dedupeRows(rows: any[], keyCols: string[], keep = 'first', caseInsensitive = false) {
  if (!keyCols.length) return { kept: rows, removed: [] };
  const seen = new Map(); const removed: any[] = [];
  const norm = (v: any) => (caseInsensitive && typeof v === 'string') ? v.toLowerCase() : v;
  const keyFor = (row: any) => JSON.stringify(keyCols.map((c) => norm(row[c])));
  if (keep === 'first') {
    const kept: any[] = [];
    rows.forEach((row, idx) => { const k = keyFor(row); if (!seen.has(k)) { seen.set(k, kept.length); kept.push(row); } else { removed.push({ type: 'dedupe', keep: 'first', originalIndex: idx, key: k }); } });
    return { kept, removed };
  }
  for (let idx = 0; idx < rows.length; idx++) { const k = keyFor(rows[idx]); seen.set(k, idx); }
  const lastIndex = new Set(Array.from(seen.values()));
  const kept: any[] = []; rows.forEach((row, idx) => { const keepIt = lastIndex.has(idx); if (keepIt) kept.push(row); else removed.push({ type: 'dedupe', keep: 'last', originalIndex: idx, key: keyFor(row) }); });
  return { kept, removed };
}

// ===== Small UI atoms =====
function Badge({ children }: {children: React.ReactNode}) { return <span className="px-2 py-0.5 rounded-full bg-gray-100 text-gray-700 text-xs border">{children}</span>; }
function Stat({ label, value }: {label: string, value: any}) { return (<div className="p-4 border rounded-2xl bg-white"><div className="text-xs text-gray-500">{label}</div><div className="text-xl font-semibold">{value}</div></div>); }

function RulePill({ rule, onRemove, onParamChange }: { rule: RuleInstance; onRemove: () => void; onParamChange: (key: string, value: any) => void; }) {
  const def = RULES_REGISTRY.find((r) => r.id === rule.id);
  return (
    <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
      <span className="text-xs font-medium">{def?.name || rule.id}</span>
      {def?.params?.length ? (
        <div className="flex items-center gap-1">
          {def.params.map((p) => (
            <label key={p.key} className="text-[10px] text-indigo-900/80">
              {p.label}:{" "}
              <input className="border rounded px-1 py-0.5 text-[10px] w-20" type={p.type === 'number' ? 'number' : 'text'} value={rule.params?.[p.key] ?? ''} onChange={(e) => onParamChange?.(p.key, e.target.value)} placeholder={p.optional ? '(opt)' : ''} />
            </label>
          ))}
        </div>
      ) : null}
      <button onClick={onRemove} aria-label="Remove" className="text-xs text-indigo-900/60 hover:text-red-600">×</button>
    </div>
  );
}

function RuleAdder({ colType, hiddenRuleIds = [], onAdd }: { colType: string; hiddenRuleIds: string[]; onAdd: (ruleId: string) => void; }) {
  const options = RULES_REGISTRY.filter((r) => r.appliesTo.includes(colType) && !hiddenRuleIds.includes(r.id));
  const [open, setOpen] = useState(false); const [search, setSearch] = useState("");
  const filtered = options.filter((o) => o.name.toLowerCase().includes(search.toLowerCase()));
  return (
    <div className="relative inline-block">
      <button onClick={() => setOpen((v) => !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">+ Add rule</button>
      {open && (
        <div className="absolute right-0 mt-2 w-80 bg-white border rounded-2xl shadow-xl z-10 p-2">
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search rules..." className="w-full border rounded-lg px-2 py-1 text-sm" />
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

function PackageControls({ packages, onCreate, onApply, onApplySubset, onDelete, onManage }: { packages: Package[]; onCreate: (name: string) => void; onApply: (name: string) => void; onApplySubset: (name: string, ruleIds: string[]) => void; onDelete: (name: string) => void; onManage: () => void; }) {
  const [pkgName, setPkgName] = useState(""); const [selected, setSelected] = useState(""); const [showSubset, setShowSubset] = useState(false);
  const pkg = packages.find((p) => p.name === selected); const [subset, setSubset] = useState(new Set());
  useEffect(() => { if (pkg) setSubset(new Set(pkg.rules.map((r) => r.id))); }, [selected, pkg]);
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
              {pkg.rules.map((r) => (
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

// ===== NEW: Bulk Rule Apply =====
function BulkRuleApply({ colTypes, selectedCols, onApplyRule }: { colTypes: {[key: string]: string}, selectedCols: string[], onApplyRule: (ruleId: string, params: any) => void}) {
  const [ruleId, setRuleId] = useState(""); const [params, setParams] = useState<{[key: string]: any}>({});
  const def = RULES_REGISTRY.find((r) => r.id === ruleId);
  const commonType = selectedCols.length ? colTypes[selectedCols[0]] : null;
  const applicable = RULES_REGISTRY.filter((r) => !commonType || r.appliesTo.includes(commonType));
  return (
    <div className="flex items-center gap-2">
      <select value={ruleId} onChange={(e) => { setRuleId(e.target.value); setParams({}); }} className="border rounded-lg px-2 py-1 text-sm">
        <option value="">Bulk add rule…</option>
        {applicable.map((r) => (<option key={r.id} value={r.id}>{r.name}</option>))}
      </select>
      {def?.params?.map((p) => (
        <label key={p.key} className="text-xs text-gray-700">
          {p.label}:{" "}
          <input className="border rounded px-2 py-1 text-xs w-24" type={p.type === 'number' ? 'number' : 'text'} value={params[p.key] ?? ''} onChange={(e) => setParams((s) => ({ ...s, [p.key]: e.target.value }))} placeholder={p.optional ? '(opt)' : ''} />
        </label>
      ))}
      <button disabled={!ruleId || selectedCols.length === 0} onClick={() => onApplyRule(ruleId, params)} className={`px-3 py-1.5 rounded-xl border ${!ruleId || selectedCols.length===0 ? 'bg-gray-100 text-gray-400' : 'bg-white hover:bg-gray-50'}`}>Apply to selected</button>
    </div>
  );
}

// ===== NEW: Column Template picker =====
function TemplatePicker({ onApplyTemplate }: { onApplyTemplate: (template: any) => void }) {
  const [open, setOpen] = useState(false); const [q, setQ] = useState("");
  const filtered = COLUMN_TEMPLATES.filter((t) => t.label.toLowerCase().includes(q.toLowerCase()));
  return (
    <div className="relative inline-block">
      <button onClick={() => setOpen((v) => !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Templates</button>
      {open && (
        <div className="absolute right-0 mt-2 w-80 bg-white border rounded-2xl shadow-xl z-10 p-2">
          <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search templates…" className="w-full border rounded-lg px-2 py-1 text-sm" />
          <div className="max-h-72 overflow-auto mt-2">
            {filtered.map((t) => (
              <button key={t.key} onClick={() => { onApplyTemplate(t); setOpen(false); }} className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-gray-50 text-sm">
                <div className="font-medium">{t.label}</div>
                <div className="text-xs text-gray-500">Sets type → {t.type}; adds {t.rules.length} rules</div>
              </button>
            ))}
            {filtered.length === 0 && (<div className="text-xs text-gray-500 px-2 py-1">No match</div>)}
          </div>
        </div>
      )}
    </div>
  );
}

// ===== NEW: Issues table (keyboard nav) =====
function IssuesTable({ issues }: { issues: Issue[] }) {
  const [q, setQ] = useState(""); const [col, setCol] = useState(""); const [rule, setRule] = useState("");
  const [sel, setSel] = useState(0); const rowRefs = useRef<(HTMLTableRowElement | null)[]>([]);
  const uniqueCols = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.column))).sort(), [issues]);
  const uniqueRules = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.ruleId))).sort(), [issues]);
  const filtered = useMemo(() => (issues||[]).filter((i) => {
    const Q = q.trim().toLowerCase();
    if (Q && !String(i.before ?? '').toLowerCase().includes(Q) && !String(i.after ?? '').toLowerCase().includes(Q) && !String(i.message ?? '').toLowerCase().includes(Q)) return false;
    if (col && i.column !== col) return false;
    if (rule && i.ruleId !== rule) return false;
    return true;
  }), [issues, q, col, rule]);

  useEffect(() => { if (rowRefs.current[sel]) rowRefs.current[sel]?.scrollIntoView({ block: 'nearest' }); }, [sel]);
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.target && ((e.target as HTMLElement).tagName === 'INPUT' || (e.target as HTMLElement).tagName === 'SELECT' || (e.target as HTMLElement).tagName === 'TEXTAREA')) return;
      if (e.key === 'ArrowDown' || e.key.toLowerCase() === 'j') setSel((s) => Math.min(s + 1, filtered.length - 1));
      if (e.key === 'ArrowUp' || e.key.toLowerCase() === 'k') setSel((s) => Math.max(s - 1, 0));
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [filtered.length]);

  return (
    <div>
      <div className="flex flex-wrap gap-2 mb-2">
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Search value…" className="border rounded-lg px-2 py-1 text-sm" />
        <select value={col} onChange={(e) => setCol(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
          <option value="">Filter by column</option>
          {uniqueCols.map((c) => (<option key={c} value={c}>{c}</option>))}
        </select>
        <select value={rule} onChange={(e) => setRule(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
          <option value="">Filter by rule</option>
          {uniqueRules.map((r) => (<option key={r} value={r}>{r}</option>))}
        </select>
        <span className="text-sm text-gray-500 self-center">Showing {filtered.length} of {(issues||[]).length}</span>
      </div>

      <div className="overflow-auto border rounded-2xl max-h-[50vh]">
        <table className="min-w-full text-xs">
          <thead className="bg-gray-50 sticky top-0">
            <tr>
              <th className="text-left p-2 border-b">Row</th>
              <th className="text-left p-2 border-b">Column</th>
              <th className="text-left p-2 border-b">Rule</th>
              <th className="text-left p-2 border-b">Issue</th>
              <th className="text-left p-2 border-b">Before</th>
              <th className="text-left p-2 border-b">Suggested</th>
            </tr>
          </thead>
          <tbody>
            {filtered.slice(0, 2000).map((i, idx) => (
              <tr key={idx} ref={(el) => { if(rowRefs.current) rowRefs.current[idx] = el}} className={(idx===sel? 'ring-2 ring-indigo-400':'') + ' ' + (idx%2? 'bg-gray-50':'bg-white')}>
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
      <div className="text-xs text-gray-500 mt-2">Tip: use ↑/↓ or j/k to move. Showing up to 2,000 issues for performance.</div>
    </div>
  );
}

function exportIssuesCSV(issues: Issue[]) { const rows = (issues||[]).map((i) => ({ Row: i.rowIndex, Column: i.column, Rule: i.ruleId, Issue: i.message, Before: i.before, Suggested: i.after })); exportAsCSV(rows, 'issues.csv'); }

// ===== NEW: Per‑column Diff Panel =====
function DiffPanel({ rows, column, rulesByCol }: { rows: any[], column: string, rulesByCol: {[key: string]: RuleInstance[]} }) {
  const rules = rulesByCol[column] || [];
  const transforms = rules.filter((r) => RULES_REGISTRY.find((d) => d.id === r.id)?.isTransform);
  const samples = useMemo(() => rows.slice(0, 300).map((row) => ({ before: row[column], after: transforms.reduce((v, r) => runRuleOnValue(r, v, column, r.params).after, row[column]) })), [rows, column, transforms]);
  const changed = samples.filter((s) => String(s.before) !== String(s.after));
  return (
    <div className="border rounded-2xl p-4">
      <div className="flex items-center justify-between mb-2">
        <div className="font-medium">Preview: {column}</div>
        <div className="text-xs text-gray-500">Transforms only ({transforms.length})</div>
      </div>
      <div className="text-xs text-gray-600 mb-2">Changed rows in sample: <b>{changed.length}</b> / {samples.length}</div>
      <div className="overflow-auto max-h-72 border rounded-xl">
        <table className="min-w-full text-xs">
          <thead className="bg-gray-50 sticky top-0"><tr>
            <th className="text-left p-2 border-b">Before</th>
            <th className="text-left p-2 border-b">After</th>
          </tr></thead>
          <tbody>
            {samples.map((s, i) => (
              <tr key={i} className={(String(s.before)!==String(s.after) ? 'bg-yellow-50' : '') + ' ' + (i%2? '':'bg-white')}>
                <td className="p-2 border-b align-top whitespace-pre-wrap">{String(s.before ?? '')}</td>
                <td className="p-2 border-b align-top whitespace-pre-wrap">{String(s.after ?? '')}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ===== Main Component (Part 3) =====
export default function DataCleaner_Batch6_Part3() {
  // Core state
  const [step, setStep] = useState(1);
  const [fileMeta, setFileMeta] = useState<{name: string, type: string} | null>(null);
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [colTypes, setColTypes] = useState<{[key: string]: string}>({});
  const [rulesByCol, setRulesByCol] = useState<{[key: string]: RuleInstance[]}>({});
  const [selection, setSelection] = useState<{[key: string]: boolean}>({});

  // Issues & approval
  const [issues, setIssues] = useState<Issue[]>([]);
  const [approved, setApproved] = useState(false);

  // Packages & visibility
  const [packages, setPackages] = useState<Package[]>(loadPkgs());
  const [hiddenRuleIds, setHiddenRuleIds] = useState<string[]>(loadHidden());

  // Row policies & dedupe
  const [dropRules, setDropRules] = useState(DEFAULT_DROP_RULES);
  const [dedupeEnabled, setDedupeEnabled] = useState(false);
  const [dedupeKeep, setDedupeKeep] = useState('first');
  const [dedupeCaseInsensitive, setDedupeCaseInsensitive] = useState(false);
  const [dedupeColumns, setDedupeColumns] = useState<string[]>([]);

  // Engine outputs
  const [progress, setProgress] = useState(0);
  const [cleanedRows, setCleanedRows] = useState<any[]>([]);
  const [auditLog, setAuditLog] = useState<AuditLogEntry[]>([]);
  const [summary, setSummary] = useState<Summary | null>(null);

  // Diff preview
  const [previewCol, setPreviewCol] = useState("");

  // Seed packages
  useEffect(() => {
    if (!packages || packages.length === 0) {
      const starters = [
        { name: 'Common Text Hygiene', rules: [ {id:'trim'}, {id:'normalizeWhitespace'}, {id:'titlecase'} ] },
        { name: 'Email Hygiene', rules: [ {id:'trim'}, {id:'lowercase'}, {id:'emailFormat'}, {id:'unique'} ] },
        { name: 'Date Standard', rules: [ {id:'trim'}, {id:'dateParse'} ] },
        { name: 'Numeric Standard', rules: [ {id:'trim'}, {id:'numericCast'}, {id:'numberRange', params:{} } ] },
      ];
      setPackages(starters); savePkgs(starters);
    }
  }, []);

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
            const rows = (result.data as any[]).map((r, idx) => ({ __rowIndex: idx + 2, ...r }));
            setRawRows(rows);
            const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r).filter((k)=> k !== '__rowIndex')))); setColumns(cols);
            const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
            const rb: {[key: string]: RuleInstance[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb);
            setStep(2); resolve();
          }, error: (err: any) => { alert(err?.message || 'Parse error'); reject(err); },
        });
      });
    } else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
      const buf = await file.arrayBuffer(); const wb = XLSX.read(buf, { type: 'array' }); const ws = wb.Sheets[wb.SheetNames[0]];
      const rows0: any[] = XLSX.utils.sheet_to_json(ws, { defval: '' });
      const rows = rows0.map((r, idx) => ({ __rowIndex: idx + 2, ...r }));
      setRawRows(rows);
      const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r).filter((k)=> k !== '__rowIndex')))); setColumns(cols);
      const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
      const rb: {[key: string]: RuleInstance[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb); setStep(2);
    } else { alert('Unsupported file type. Upload CSV or Excel'); }
  }

  // Rules CRUD
  function addRule(col: string, ruleId: string) { const rule = RULES_REGISTRY.find((r) => r.id === ruleId); if (!rule) return; setRulesByCol((prev) => ({ ...prev, [col]: [...(prev[col] || []), { id: rule.id, params: {} }] })); }
  function removeRule(col: string, idx: number) { setRulesByCol((prev) => ({ ...prev, [col]: (prev[col] || []).filter((_, i) => i !== idx) })); }
  function updateRuleParams(col: string, idx: number, key: string, value: any) { setRulesByCol((prev) => { const arr = [...(prev[col] || [])]; arr[idx] = { ...arr[idx], params: { ...(arr[idx].params || {}), [key]: value } }; return { ...prev, [col]: arr }; }); }

  // Packages
  function createPackageFromSelected(name: string) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (colsSelected.length === 0) return alert('Select columns first.');
    const allRules: RuleInstance[] = []; colsSelected.forEach((c) => { (rulesByCol[c] || []).forEach((r) => allRules.push({ id: r.id, params: r.params || {} })); });
    const unique: RuleInstance[] = []; const seen = new Set();
    allRules.forEach((r) => { const key = r.id + '::' + JSON.stringify(r.params || {}); if (!seen.has(key)) { seen.add(key); unique.push(r); } });
    const newPkgs: Package[] = [...packages, { name, rules: unique }]; setPackages(newPkgs); savePkgs(newPkgs);
  }
  function applyPackageToSelected(name: string) {
    const pkg = packages.find((p) => p.name === name); if (!pkg) return;
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; pkg.rules.forEach((r) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function applyPackageSubsetToSelected(name: string, ruleIds: string[]) {
    const pkg = packages.find((p) => p.name === name); if (!pkg) return; const subset = pkg.rules.filter((r) => ruleIds.includes(r.id));
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; subset.forEach((r) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function deletePackage(name: string) { const newPkgs = packages.filter((p) => p.name !== name); setPackages(newPkgs); savePkgs(newPkgs); }

  // NEW: Apply Template to selected columns
  function applyTemplateToSelected(tpl: any) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; tpl.rules.forEach((r: RuleInstance) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) merged.push({ id: r.id, params: { ...(r.params || {}) } }); }); copy[c] = merged; } return copy; });
    setColTypes((t) => { const next: {[key: string]: string} = { ...t }; colsSelected.forEach((c) => next[c] = tpl.type); return next; });
  }

  // NEW: Bulk add one rule to selected columns
  function bulkApplyRule(ruleId: string, params: any) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; if (!merged.some((m) => m.id === ruleId && JSON.stringify(m.params||{}) === JSON.stringify(params||{}))) merged.push({ id: ruleId, params: { ...(params || {}) } }); copy[c] = merged; } return copy; });
  }

  // Issues Preview (before cleaning)
  function previewIssues() {
    if (!rawRows.length) return;
    const newIssues: Issue[] = [];
    rawRows.forEach((row, ri) => {
      columns.forEach((col) => {
        const rlist = rulesByCol[col] || []; if (!rlist.length) return;
        const { cellIssues } = runRulesOnCell(rlist, row[col], col);
        if (cellIssues.length) cellIssues.forEach((ci) => newIssues.push({ rowIndex: row.__rowIndex ?? ri + 2, column: col, ruleId: ci.ruleId, message: ci.message, before: ci.before, after: ci.after }));
      });
    });
    columns.forEach((col) => {
      const rlist = rulesByCol[col] || []; if (!rlist.some((r) => r.id === 'unique')) return;
      const { isDup } = computeUniqueIssues(rawRows, col);
      rawRows.forEach((row, ri) => { if (isDup(row[col])) newIssues.push({ rowIndex: row.__rowIndex ?? ri + 2, column: col, ruleId: 'unique', message: 'Duplicate value in column', before: row[col], after: row[col] }); });
    });
    setIssues(newIssues); setApproved(false); setStep(3);
  }

  // Cleaning engine (from Part 2)
  function cleanData() {
    if (!approved) return; setProgress(5);
    const transformsByCol: {[key: string]: RuleInstance[]} = {}; for (const col of columns) transformsByCol[col] = (rulesByCol[col] || []).filter((r) => RULES_REGISTRY.find((d) => d.id === r.id)?.isTransform);
    const transformAudit: AuditLogEntry[] = [];
    const transformed = rawRows.map((row, ri) => { const newRow = { ...row }; for (const col of columns) { let v = newRow[col]; for (const r of (transformsByCol[col] || [])) { const res = runRuleOnValue(r, v, col, r.params); const changed = res.issue && (res.issue.includes('Trimmed') || res.issue.includes('Lowercased') || res.issue.includes('Uppercased') || res.issue.includes('Title-cased') || res.issue.includes('Casted') || res.issue.includes('Reformatted') || res.issue.includes('Normalized')); if (changed) transformAudit.push({ type: 'transform', rowIndex: row.__rowIndex ?? ri + 2, column: col, ruleId: r.id, before: v, after: res.after }); v = res.after; } newRow[col] = v; } return newRow; });

    setProgress(40);

    const validationRulesByCol: {[key: string]: RuleInstance[]} = {}; for (const col of columns) validationRulesByCol[col] = (rulesByCol[col] || []).filter((r) => !RULES_REGISTRY.find((d) => d.id === r.id)?.isTransform);
    const keptAfterValidation: any[] = []; const droppedValidation: AuditLogEntry[] = [];
    transformed.forEach((row, idx) => { let drop = false; const reasons: { ruleId: string; column: string; message: string }[] = []; for (const col of columns) { for (const r of (validationRulesByCol[col] || [])) { const res = runRuleOnValue(r, row[col], col, r.params); if (res.issue && dropRules[r.id]) { drop = true; reasons.push({ ruleId: r.id, column: col, message: res.issue }); } } } if (drop) droppedValidation.push({ type: 'drop-validation', rowIndex: row.__rowIndex ?? idx + 2, reasons }); else keptAfterValidation.push(row); });

    setProgress(65);

    let keptAfterDedupe = keptAfterValidation; let dedupeRemoved: AuditLogEntry[] = [];
    if (dedupeEnabled && dedupeColumns.length) { const { kept, removed } = dedupeRows(keptAfterValidation, dedupeColumns, dedupeKeep, dedupeCaseInsensitive); keptAfterDedupe = kept; dedupeRemoved = removed.map((r: any) => ({ type: 'drop-duplicate', rowIndex: (keptAfterValidation[r.originalIndex]?.__rowIndex) || r.originalIndex + 2, key: r.key, keep: r.keep })); }

    setProgress(85);

    const out = keptAfterDedupe.map(({ __rowIndex, ...rest }) => rest);
    setCleanedRows(out);
    const audit: AuditLogEntry[] = [...transformAudit, ...droppedValidation, ...dedupeRemoved]; setAuditLog(audit);
    setSummary({ inRows: rawRows.length, transformed: transformAudit.length, droppedValidation: droppedValidation.length, droppedDedupe: dedupeRemoved.length, outRows: out.length });
    setProgress(100); setStep(4);
  }

  // Derived stats
  const issueCounts = useMemo(() => { const byCol: {[key: string]: number} = {}; issues.forEach((i) => { byCol[i.column] = (byCol[i.column] || 0) + 1; }); return { total: issues.length, byCol }; }, [issues]);
  const allColumnsSelected = columns.length > 0 && columns.every((c) => selection[c]);
  const toggleSelectAll = (val: boolean) => setSelection(Object.fromEntries(columns.map((c) => [c, val])));

  function exportAuditCSV(){ const rows=auditLog.map((a: any)=> ({ Type:a.type, Row:a.rowIndex, Column:a.column||'', Rule:a.ruleId||'', Reason:a.message||'', Before:a.before??'', After:a.after??'', Key:a.key||'', Keep:a.keep||'' })); exportAsCSV(rows,'audit_log.csv'); }
  function exportDroppedRowsCSV(){ const droppedIdx=new Set(auditLog.filter((a)=> a.type==='drop-validation' || a.type==='drop-duplicate').map((a)=> a.rowIndex)); const rows=rawRows.filter((r)=> droppedIdx.has(r.__rowIndex)).map(({__rowIndex,...rest})=> rest); exportAsCSV(rows,'dropped_rows.csv'); }

  const selectedCols = useMemo(() => Object.keys(selection).filter((c) => selection[c]), [selection]);

  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900">
      {/* Header */}
      <header className="sticky top-0 z-20 bg-white/80 backdrop-blur border-b border-gray-200">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-indigo-600 text-white grid place-items-center font-bold">DC</div>
            <div>
              <h1 className="text-xl font-semibold">Data Cleaner (No‑AI)</h1>
              <p className="text-xs text-gray-500">Upload → Map → Review → Clean → Export</p>
            </div>
          </div>
          <nav className="flex items-center gap-4 text-sm">
            {STEPS.map((s) => (
              <button key={s.id} onClick={() => setStep(s.id)} className={`px-3 py-1.5 rounded-xl border ${step===s.id? 'bg-indigo-600 text-white border-indigo-600' : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-100'}`}>{s.id}. {s.name}</button>
            ))}
          </nav>
        </div>
      </header>

      {/* Main */}
      <main className="mx-auto max-w-7xl px-4 py-6 space-y-6">
        {/* Step 1: Upload */}
        {step === 1 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <h2 className="text-lg font-semibold mb-2">1) Upload CSV or Excel</h2>
            <p className="text-sm text-gray-600 mb-4">Local‑only processing in your browser.</p>
            <div className="border-2 border-dashed rounded-2xl p-8 grid place-items-center">
              <input type="file" accept=".csv,.xlsx,.xls" onChange={(e) => handleFile(e.target.files?.[0])} className="block w-full text-sm text-gray-700 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100" />
            </div>
            {fileMeta && (<div className="mt-4 text-sm text-gray-700">Loaded: <span className="font-medium">{fileMeta.name}</span> — {rawRows.length} rows</div>)}
          </section>
        )}

        {/* Step 2: Mapper & Rules */}
        {step === 2 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">2) Mapper & Rule Selection</h2>
              <div className="flex items-center gap-2 flex-wrap">
                <button onClick={() => toggleSelectAll(!allColumnsSelected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{allColumnsSelected ? 'Unselect all' : 'Select all'}</button>
                <TemplatePicker onApplyTemplate={applyTemplateToSelected} />
                <BulkRuleApply colTypes={colTypes} selectedCols={selectedCols} onApplyRule={bulkApplyRule} />
                <PackageControls packages={packages} onCreate={(name) => createPackageFromSelected(name)} onApply={(name) => applyPackageToSelected(name)} onApplySubset={(name, ids) => applyPackageSubsetToSelected(name, ids)} onDelete={(name) => deletePackage(name)} onManage={() => setStep(5)} />
                <button onClick={() => previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
              </div>
            </div>

            <div className="overflow-auto border rounded-2xl">
              <table className="min-w-full text-sm">
                <thead className="bg-gray-50">
                  <tr>
                    <th className="text-left p-3 border-b"></th>
                    <th className="text-left p-3 border-b">Column</th>
                    <th className="text-left p-3 border-b">Inferred Type</th>
                    <th className="text-left p-3 border-b">Override</th>
                    <th className="text-left p-3 border-b">Rules</th>
                    <th className="text-left p-3 border-b">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {columns.map((col) => (
                    <tr key={col} className="odd:bg-white even:bg-gray-50">
                      <td className="p-3 border-b align-top"><input type="checkbox" checked={!!selection[col]} onChange={(e) => setSelection((s) => ({ ...s, [col]: e.target.checked }))} /></td>
                      <td className="p-3 border-b align-top font-medium">{col}</td>
                      <td className="p-3 border-b align-top text-gray-600">{colTypes[col]}</td>
                      <td className="p-3 border-b align-top">
                        <select value={colTypes[col]} onChange={(e) => setColTypes((t) => ({ ...t, [col]: e.target.value }))} className="border rounded-lg px-2 py-1">
                          {DATA_TYPES.map((t) => (<option key={t} value={t}>{t}</option>))}
                        </select>
                      </td>
                      <td className="p-3 border-b align-top">
                        <div className="flex flex-wrap gap-2">
                          {(rulesByCol[col] || []).map((r, idx) => (
                            <RulePill key={col+idx} rule={r} onRemove={() => removeRule(col, idx)} onParamChange={(key, val) => updateRuleParams(col, idx, key, val)} />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <div className="flex items-center gap-2">
                          <RuleAdder colType={colTypes[col]} hiddenRuleIds={hiddenRuleIds} onAdd={(ruleId) => addRule(col, ruleId)} />
                          <button onClick={() => { setPreviewCol(col); }} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Preview diff</button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {previewCol && (
              <div className="mt-4 grid grid-cols-1 gap-4">
                <DiffPanel rows={rawRows} column={previewCol} rulesByCol={rulesByCol} />
              </div>
            )}

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Use templates, bulk add, or packages to accelerate setup. "Preview diff" shows transforms only.</div>
              <div className="flex items-center gap-2">
                <button onClick={() => setStep(1)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
                <button onClick={() => previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 3: Review & Policies */}
        {step === 3 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">3) Detected Issues & Row Policies</h2>
              <div className="flex items-center gap-2">
                <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
                <button onClick={() => setApproved(true)} className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700">Approve</button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-2xl"><div className="text-sm text-gray-500">Total issues</div><div className="text-2xl font-semibold">{issueCounts.total}</div></div>
              <div className="p-4 border rounded-2xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">Issues by column</div>
                <div className="flex flex-wrap gap-2">{columns.map((c) => (<Badge key={c}>{c}: {issueCounts.byCol[c] || 0}</Badge>))}</div>
              </div>
            </div>

            <IssuesTable issues={issues} />

            {/* Row Policies */}
            <div className="mt-6 grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Drop rows when these validations fail</div>
                {['required','emailFormat','urlFormat','numberRange','regex'].map((rid) => (
                  <label key={rid} className="flex items-center gap-2 text-sm mb-1">
                    <input type="checkbox" checked={!!dropRules[rid]} onChange={(e)=> setDropRules((dr)=> ({...dr, [rid]: e.target.checked}))} />
                    <span>{RULES_REGISTRY.find(r=>r.id===rid)?.name}</span>
                  </label>
                ))}
                <div className="text-xs text-gray-500 mt-2">Note: "Unique" handled via Dedupe.</div>
              </div>

              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Deduplicate rows</div>
                <label className="flex items-center gap-2 text-sm mb-2">
                  <input type="checkbox" checked={dedupeEnabled} onChange={(e)=> setDedupeEnabled(e.target.checked)} /> Enable dedupe
                </label>
                {dedupeEnabled && (
                  <>
                    <div className="text-sm mb-2">Key columns</div>
                    <div className="flex flex-wrap gap-2 mb-3">
                      {columns.map((c)=> (
                        <label key={c} className="text-xs flex items-center gap-1 border rounded-lg px-2 py-1">
                          <input type="checkbox" checked={dedupeColumns.includes(c)} onChange={(e)=> setDedupeColumns((arr)=> e.target.checked ? Array.from(new Set([...arr, c])) : arr.filter((x)=> x!==c))} /> {c}
                        </label>
                      ))}
                    </div>
                    <div className="flex items-center gap-4 mb-2 text-sm">
                      <label className="flex items-center gap-1"><input type="radio" name="keep" checked={dedupeKeep==='first'} onChange={()=> setDedupeKeep('first')} /> Keep first</label>
                      <label className="flex items-center gap-1"><input type="radio" name="keep" checked={dedupeKeep==='last'} onChange={()=> setDedupeKeep('last')} /> Keep last</label>
                    </div>
                    <label className="flex items-center gap-2 text-sm">
                      <input type="checkbox" checked={dedupeCaseInsensitive} onChange={(e)=> setDedupeCaseInsensitive(e.target.checked)} /> Case‑insensitive keys
                    </label>
                  </>
                )}
              </div>
            </div>

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Transforms run first, then validations and dedupe. You can export the issue report anytime.</div>
              <div className="flex items-center gap-2">
                <button disabled={!approved} onClick={cleanData} className={`px-4 py-2 rounded-2xl font-medium shadow ${approved? 'bg-indigo-600 text-white hover:bg-indigo-700':'bg-gray-200 text-gray-500 cursor-not-allowed'}`}>Start Cleaning</button>
                <button onClick={()=> exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 4: Cleaned Data & Export */}
        {step === 4 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">4) Cleaned Data & Export</h2>
              <button onClick={()=> setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
            </div>

            <div className="mb-4">
              <div className="h-3 bg-gray-200 rounded-full overflow-hidden"><div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} /></div>
              <div className="text-xs text-gray-500 mt-1">Progress: {progress}%</div>
            </div>

            {summary && (
              <div className="grid grid-cols-2 md:grid-cols-5 gap-3 mb-4">
                <Stat label="Rows in" value={summary.inRows} />
                <Stat label="Transforms" value={summary.transformed} />
                <Stat label="Dropped (validation)" value={summary.droppedValidation} />
                <Stat label="Dropped (dedupe)" value={summary.droppedDedupe} />
                <Stat label="Rows out" value={summary.outRows} />
              </div>
            )}

            <div className="flex flex-wrap gap-2 mb-4">
              <button onClick={()=> exportAsCSV(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned CSV</button>
              <button onClick={()=> exportAsXLSX(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned Excel</button>
              <button onClick={()=> exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
              <button onClick={()=> exportAuditCSV()} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Audit Log (CSV)</button>
              <button onClick={()=> exportDroppedRowsCSV()} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Dropped Rows (CSV)</button>
            </div>

            <div className="overflow-auto border rounded-2xl max-h-[50vh]">
              <table className="min-w-full text-xs">
                <thead className="bg-gray-50 sticky top-0"><tr>
                  {columns.map((c)=> (<th key={c} className="text-left p-2 border-b">{c}</th>))}
                </tr></thead>
                <tbody>
                  {cleanedRows.slice(0,200).map((row,idx)=> (
                    <tr key={idx} className={idx%2? 'bg-gray-50':'bg-white'}>
                      {columns.map((c)=> (<td key={c} className="p-2 border-b">{String(row[c] ?? "")}</td>))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="text-xs text-gray-500 mt-2">Showing first 200 cleaned rows.</div>
          </section>
        )}

        {/* Step 5: Manage */}
        {step === 5 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">5) Manage Packages & Rule Visibility</h2>
              <button onClick={()=> setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
            </div>
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Packages</div>
                <div className="flex items-center gap-2 mb-2">
                  <button onClick={()=> downloadBlob(JSON.stringify(packages,null,2),'packages.json','application/json')} className="px-3 py-1.5 rounded-xl border">Export JSON</button>
                  <label className="px-3 py-1.5 rounded-xl border cursor-pointer">Import JSON
                    <input type="file" accept="application/json" className="hidden" onChange={(e)=> e.target.files?.[0] && importJSON(e.target.files[0], (data)=>{ if(Array.isArray(data)){ setPackages(data); savePkgs(data);} else { alert('Invalid package file'); } })} />
                  </label>
                </div>
                <ul className="space-y-2 max-h-72 overflow-auto">
                  {packages.map((p)=> (
                    <li key={p.name} className="p-2 border rounded-xl flex items-center gap-2">
                      <input defaultValue={p.name} onBlur={(e)=>{ const nn=e.target.value.trim(); if(nn && nn!==p.name){ const next=packages.map((x)=> x.name===p.name? {...x, name: nn}: x); setPackages(next); savePkgs(next); } }} className="border rounded px-2 py-1 text-sm flex-1" />
                      <button onClick={()=>{ const next=packages.filter((x)=> x.name!==p.name); setPackages(next); savePkgs(next); }} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
                    </li>
                  ))}
                </ul>
              </div>

              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Rule visibility (components)</div>
                <div className="text-xs text-gray-500 mb-2">Toggle which rules appear in the "+ Add rule" menu.</div>
                <div className="flex flex-col gap-1 max-h-72 overflow-auto">
                  {RULES_REGISTRY.map((r)=> (
                    <label key={r.id} className="flex items-center gap-2 text-sm">
                      <input type="checkbox" checked={!hiddenRuleIds.includes(r.id)} onChange={(e)=>{ const next=e.target.checked? hiddenRuleIds.filter((id)=> id!==r.id): [...new Set([...hiddenRuleIds, r.id])]; setHiddenRuleIds(next); saveHidden(next); }} />
                      <span className="font-medium">{r.name}</span>
                      <span className="text-xs text-gray-500">({r.id})</span>
                    </label>
                  ))}
                </div>
              </div>
            </div>
          </section>
        )}
      </main>
    </div>
  );
}