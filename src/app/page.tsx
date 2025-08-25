
"use client";

import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";

/**
 * Revised UI – Batch 5 (Custom Rules + Package Versioning)
 * ------------------------------------------------------------------
 * ✔ Works 100% client‑side (no GenKit / Firebase)
 * ✔ Upload CSV/XLS/XLSX → Mapper & Rules → Issues Preview → Clean → Export
 * ✔ Packages: save/apply, + version bump (patch/minor/major) & rollback
 * ✔ Rule visibility: hide items from the “+ Add rule” menu
 * ✔ Custom rules: create/manage simple transform/validate rules safely
 *
 * This file starts from the latest single‑file app structure you edited
 * (DataCleanerApp + RuleAdder + RulePill + PackageControls + IssuesTable)
 * but fixes syntax glitches and adds the Batch 5 features in a stable way.
 */

// ========================= Steps & Types =========================
const STEPS = [
  { id: 1, name: "Upload" },
  { id: 2, name: "Mapper & Rules" },
  { id: 3, name: "Review Issues" },
  { id: 4, name: "Clean & Export" },
  { id: 5, name: "Manage" },
];

const DATA_TYPES = ["string", "number", "integer", "date", "boolean", "email", "url"];

interface ParamDef {
    key: string;
    label: string;
    type: string;
    optional: boolean;
}

interface RuleDef {
    id: string;
    name: string;
    appliesTo: string[];
    params: ParamDef[];
    isTransform: boolean;
    builtin: boolean;
    template?: string;
}

interface RuleInstance {
    id: string;
    params: Record<string, any>;
}

interface Package {
    name: string;
    version: string;
    rules: RuleInstance[];
    history: any[];
}

interface Issue {
    rowIndex: number;
    column: string;
    ruleId: string;
    message: string;
    before: any;
    after: any;
}


// ========================= Storage Keys =========================
const PKG_KEY = "dataCleaner_rulePackages_v2";           // v2 to avoid conflict with older shape
const HIDDEN_RULES_KEY = "dataCleaner_hiddenRules_v1";
const CUSTOM_RULES_KEY = "dataCleaner_customRules_v1";

const loadLS = (k: string, fallback: any) => { try { return JSON.parse(localStorage.getItem(k) || JSON.stringify(fallback)); } catch { return fallback; } };
const saveLS = (k: string, v: any) => localStorage.setItem(k, JSON.stringify(v));

// ========================= Built‑in Rules =========================
// Each rule def: { id, name, appliesTo: string[], params: Param[], isTransform: boolean, builtin: true }
const BUILTIN_RULES: RuleDef[] = [
  { id: "required", name: "Required (non-empty)", appliesTo: DATA_TYPES, params: [], isTransform: false, builtin: true },
  { id: "trim", name: "Trim whitespace", appliesTo: ["string", "email", "url"], params: [], isTransform: true, builtin: true },
  { id: "normalizeWhitespace", name: "Normalize inner whitespace", appliesTo: ["string"], params: [], isTransform: true, builtin: true },
  { id: "lowercase", name: "Lowercase", appliesTo: ["string", "email", "url"], params: [], isTransform: true, builtin: true },
  { id: "uppercase", name: "Uppercase", appliesTo: ["string"], params: [], isTransform: true, builtin: true },
  { id: "titlecase", name: "Title Case", appliesTo: ["string"], params: [], isTransform: true, builtin: true },
  { id: "emailFormat", name: "Valid email format", appliesTo: ["string", "email"], params: [], isTransform: false, builtin: true },
  { id: "urlFormat", name: "Valid URL format", appliesTo: ["string", "url"], params: [], isTransform: false, builtin: true },
  { id: "numericCast", name: "Cast to number", appliesTo: ["string", "number", "integer"], params: [], isTransform: true, builtin: true },
  { id: "numberRange", name: "Number in range", appliesTo: ["number", "integer"], params: [
      { key: "min", label: "Min", type: "number", optional: true },
      { key: "max", label: "Max", type: "number", optional: true },
    ], isTransform: false, builtin: true },
  { id: "dateParse", name: "Parse date → YYYY-MM-DD", appliesTo: ["string", "date"], params: [], isTransform: true, builtin: true },
  { id: "unique", name: "Unique in column", appliesTo: ["string", "number", "integer", "email", "url"], params: [], isTransform: false, builtin: true },
  { id: "regex", name: "Match regex (validate)", appliesTo: DATA_TYPES, params: [
      { key: "pattern", label: "Pattern", type: "string", optional: false },
      { key: "flags", label: "Flags", type: "string", optional: true },
    ], isTransform: false, builtin: true },
];

// ========================= Custom Rule Templates =========================
// To keep this safe (no eval), we expose a few templated custom rules.
const CUSTOM_TEMPLATES = [
  { template: "replace", label: "Replace (string)", kind: "transform", appliesTo: ["string", "email", "url"],
    params: [
      { key: "find", label: "Find", type: "string", optional: false },
      { key: "replace", label: "Replace with", type: "string", optional: true },
      { key: "useRegex", label: "Use regex? (true/false)", type: "boolean", optional: true },
      { key: "flags", label: "Regex flags", type: "string", optional: true },
    ] },
  { template: "prefix", label: "Add prefix", kind: "transform", appliesTo: DATA_TYPES,
    params: [{ key: "value", label: "Prefix", type: "string", optional: false }] },
  { template: "suffix", label: "Add suffix", kind: "transform", appliesTo: DATA_TYPES,
    params: [{ key: "value", label: "Suffix", type: "string", optional: false }] },
  { template: "stripChars", label: "Strip characters", kind: "transform", appliesTo: ["string", "email", "url"],
    params: [{ key: "chars", label: "Chars to remove", type: "string", optional: false }] },
  { template: "padLeft", label: "Pad left", kind: "transform", appliesTo: ["string", "number", "integer"],
    params: [ { key: "length", label: "Length", type: "number", optional: false }, { key: "char", label: "Pad char", type: "string", optional: true } ] },
  { template: "padRight", label: "Pad right", kind: "transform", appliesTo: ["string", "number", "integer"],
    params: [ { key: "length", label: "Length", type: "number", optional: false }, { key: "char", label: "Pad char", type: "string", optional: true } ] },
  { template: "mapValues", label: "Map values", kind: "transform", appliesTo: DATA_TYPES,
    params: [ { key: "mapJson", label: "Mapping JSON (object)", type: "string", optional: false } ] },
  { template: "regexValidate", label: "Regex validate", kind: "validate", appliesTo: DATA_TYPES,
    params: [ { key: "pattern", label: "Pattern", type: "string", optional: false }, { key: "flags", label: "Flags", type: "string", optional: true } ] },
];

// ========================= Utilities =========================
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));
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

// ========================= Export helpers =========================
function downloadBlob(content: any, filename: string, contentType: string) {
  const blob = new Blob([content], { type: contentType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = filename; a.click(); URL.revokeObjectURL(url);
}
function exportAsCSV(rows: any[], filename = "cleaned.csv") { const csv = Papa.unparse(rows, { quotes: false }); downloadBlob(csv, filename, "text/csv;charset=utf-8;"); }
function exportAsXLSX(rows: any[], filename = "cleaned.xlsx") { const ws = XLSX.utils.json_to_sheet(rows); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Sheet1"); XLSX.writeFile(wb, filename); }
function importJSON(file: File, onData: (data: any) => void) { const reader = new FileReader(); reader.onload = (e: any) => { try { const data = JSON.parse(e.target.result); onData(data); } catch { alert("Invalid JSON"); } }; reader.readAsText(file); }

// ========================= Rule Execution =========================
function runBuiltinRule(rule: RuleInstance, value: any) {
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
    case 'numberRange': { if (isEmpty(v0)) return { ok: true, after: v0 }; const n = typeof v0 === 'number' ? v0 : Number(vStr.replace(/,/g, '')); if (Number.isNaN(n)) return { issue: 'Not a number', after: v0 }; const { min, max } = rule.params || {}; if (min !== undefined && n < Number(min)) return { issue: `Below min ${min}`, after: v0 }; if (max !== undefined && n > Number(max)) return { issue: `Above max ${max}`, after: v0 }; return { ok: true, after: v0 }; }
    case 'dateParse': { if (isEmpty(v0)) return { ok: true, after: v0 }; const d = dayjs(v0); if (!d.isValid()) return { issue: 'Unparseable date', after: v0 }; const after = d.format('YYYY-MM-DD'); if (after !== v0) return { issue: 'Reformatted date', after }; return { ok: true, after }; }
    case 'unique': { return { ok: true, after: v0 }; }
    case 'regex': { const { pattern, flags } = rule.params || {}; if (!pattern) return { ok: true, after: v0 }; try { const re = new RegExp(pattern, flags || undefined); if (!isEmpty(v0) && !re.test(asString(v0))) return { issue: `Does not match /${pattern}/${flags||''}`, after: v0 }; return { ok: true, after: v0 }; } catch { return { issue: 'Bad regex pattern', after: v0 }; } }
    default: return { ok: true, after: v0 };
  }
}

function runCustomRule(rule: RuleInstance & { template?: string }, value: any) {
  const v0 = value; const vStr = asString(value);
  const p = rule.params || {};
  switch (rule.template) {
    case 'replace': {
      if (!p.find) return { ok: true, after: v0 };
      if (String(p.useRegex).toLowerCase() === 'true') {
        try { const re = new RegExp(p.find, p.flags || undefined); const after = vStr.replace(re, p.replace || ''); if (after !== v0) return { issue: 'Replaced by regex', after }; } catch { return { issue: 'Bad regex pattern', after: v0 }; }
      } else {
        const after = vStr.split(p.find).join(p.replace || ''); if (after !== v0) return { issue: 'Replaced substring', after }; 
      }
      return { ok: true, after: v0 };
    }
    case 'prefix': { if (!p.value) return { ok: true, after: v0 }; const after = `${p.value}${vStr}`; if (after !== v0) return { issue: 'Added prefix', after }; return { ok: true, after }; }
    case 'suffix': { if (!p.value) return { ok: true, after: v0 }; const after = `${vStr}${p.value}`; if (after !== v0) return { issue: 'Added suffix', after }; return { ok: true, after }; }
    case 'stripChars': { if (!p.chars) return { ok: true, after: v0 }; const re = new RegExp(`[${p.chars.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&')}]`, 'g'); const after = vStr.replace(re, ''); if (after !== v0) return { issue: 'Stripped characters', after }; return { ok: true, after }; }
    case 'padLeft': { const len = Number(p.length||0); if (!len) return { ok: true, after: v0 }; const ch = (p.char||'0')[0]; const after = vStr.padStart(len, ch); if (after !== v0) return { issue: 'Padded left', after }; return { ok: true, after }; }
    case 'padRight': { const len = Number(p.length||0); if (!len) return { ok: true, after: v0 }; const ch = (p.char||'0')[0]; const after = vStr.padEnd(len, ch); if (after !== v0) return { issue: 'Padded right', after }; return { ok: true, after }; }
    case 'mapValues': { if (!p.mapJson) return { ok: true, after: v0 }; try { const m = JSON.parse(p.mapJson||'{}'); const key = vStr in m ? vStr : (String(v0) in m ? String(v0) : null); if (key !== null) { const after = m[key]; if (after !== v0) return { issue: 'Mapped value', after }; } return { ok: true, after: v0 }; } catch { return { issue: 'Bad mapping JSON', after: v0 }; }
    }
    case 'regexValidate': { if (!p.pattern) return { ok: true, after: v0 }; try { const re = new RegExp(p.pattern, p.flags || undefined); if (!isEmpty(v0) && !re.test(vStr)) return { issue: 'Regex validation failed', after: v0 }; return { ok: true, after: v0 }; } catch { return { issue: 'Bad regex pattern', after: v0 }; }
    }
    default: return { ok: true, after: v0 };
  }
}

function runRulesOnCell(rulesForCol: RuleInstance[], value: any, getRuleDef: (id: string) => RuleDef | undefined) {
  let after = value; const cellIssues: any[] = [];
  for (const r of rulesForCol) {
    const def = getRuleDef(r.id);
    let res;
    if (def?.builtin) res = runBuiltinRule(r, after);
    else res = runCustomRule({ ...r, template: def?.template }, after);
    if (res?.issue) cellIssues.push({ ruleId: r.id, message: res.issue, before: after, after: res.after });
    after = res?.after;
  }
  return { after, cellIssues };
}

function computeUniqueIssues(data: any[], column: string) { const seen = new Set(); const dups = new Set(); data.forEach((row) => { const key = JSON.stringify(row[column]); if (seen.has(key)) dups.add(key); else seen.add(key); }); return { isDup: (v: any) => dups.has(JSON.stringify(v)) }; }

// ========================= UI Primitives =========================
function Pill({ children, tone = "gray" }: { children: React.ReactNode, tone?: "gray" | "indigo" }) { const tones = { gray: "bg-gray-100 text-gray-700", indigo: "bg-indigo-50 text-indigo-700" }; return <span className={`px-2 py-1 rounded-full text-xs ${tones[tone]}`}>{children}</span>; }

function RulePill({ rule, def, onRemove, onParamChange }: { rule: RuleInstance, def: RuleDef, onRemove: () => void, onParamChange: (key: string, value: any) => void }) {
  return (
    <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
      <span className="text-xs font-medium">{def?.name || rule.id}</span>
      {def?.params?.length ? (
        <div className="flex items-center gap-1">
          {def.params.map((p) => (
            <label key={p.key} className="text-[10px] text-indigo-900/80">
              {p.label}:{" "}
              <input
                className="border rounded px-1 py-0.5 text-[10px] w-24"
                type={p.type === "number" ? "number" : p.type === 'boolean' ? 'text' : "text"}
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

function RuleAdder({ colType, rulesRegistry, hiddenRuleIds = [], onAdd }: { colType: string, rulesRegistry: RuleDef[], hiddenRuleIds: string[], onAdd: (id: string) => void }) {
  const options = rulesRegistry.filter((r) => r.appliesTo.includes(colType) && !hiddenRuleIds.includes(r.id));
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const filtered = options.filter((o) => o.name.toLowerCase().includes(search.toLowerCase()));
  return (
    <div className="relative inline-block">
      <button onClick={() => setOpen((v) => !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">+ Add rule</button>
      {open && (
        <div className="absolute right-0 mt-2 w-80 bg-white border rounded-2xl shadow-xl z-10 p-2">
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search rules..." className="w-full border rounded-lg px-2 py-1 text-sm" />
          <div className="max-h-64 overflow-auto mt-2">
            {filtered.map((o) => (
              <button key={o.id} onClick={() => { onAdd(o.id); setOpen(false); }} className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-gray-50 text-sm">{o.name}{!o.builtin && <span className="ml-2 text-[10px] text-indigo-600">(custom)</span>}</button>
            ))}
            {filtered.length === 0 && (<div className="text-xs text-gray-500 px-2 py-1">No rules for '{colType}'</div>)}
          </div>
        </div>
      )}
    </div>
  );
}

function IssuesTable({ issues }: { issues: Issue[] }) {
  const [q, setQ] = useState("");
  const [col, setCol] = useState("");
  const [rule, setRule] = useState("");
  const uniqueCols = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.column))).sort(), [issues]);
  const uniqueRules = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.ruleId))).sort(), [issues]);
  const filtered = useMemo(() => (issues||[]).filter((i) => {
    const Q = q.trim().toLowerCase();
    if (Q && !String(i.before ?? "").toLowerCase().includes(Q) && !String(i.after ?? "").toLowerCase().includes(Q) && !String(i.message ?? "").toLowerCase().includes(Q)) return false;
    if (col && i.column !== col) return false;
    if (rule && i.ruleId !== rule) return false;
    return true;
  }), [issues, q, col, rule]);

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
      <div className="text-xs text-gray-500 mt-2">Showing up to 2,000 issues here for performance. Export the full report for everything.</div>
    </div>
  );
}

function exportIssuesCSV(issues: Issue[]) { const rows = (issues||[]).map((i) => ({ Row: i.rowIndex, Column: i.column, Rule: i.ruleId, Issue: i.message, Before: i.before, Suggested: i.after })); exportAsCSV(rows, "issues.csv"); }

// ========================= Manage Panels =========================
function PackageControls({ packages, onCreate, onApply, onApplySubset, onDelete, onManage }: { packages: Package[], onCreate: (name: string) => void, onApply: (name: string) => void, onApplySubset: (name: string, ruleIds: string[]) => void, onDelete: (name: string) => void, onManage?: () => void }) {
  const [pkgName, setPkgName] = useState("");
  const [selected, setSelected] = useState("");
  const [showSubset, setShowSubset] = useState(false);
  const pkg = packages.find((p) => p.name === selected);
  const [subset, setSubset] = useState(new Set<string>());
  useEffect(() => { if (pkg) setSubset(new Set(pkg.rules.map((r) => r.id))); }, [selected, pkg]);
  const toggleSubset = (id: string) => setSubset((prev) => { const next = new Set(Array.from(prev)); if (next.has(id)) next.delete(id); else next.add(id); return next; });

  return (
    <div className="flex items-center gap-2">
      <input value={pkgName} onChange={(e) => setPkgName(e.target.value)} placeholder="New package name" className="border rounded-lg px-2 py-1 text-sm" />
      <button onClick={() => { if (pkgName.trim()) { onCreate(pkgName.trim()); setPkgName(""); } }} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Save as Package</button>

      <select value={selected} onChange={(e) => setSelected(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
        <option value="">Select package</option>
        {packages.map((p) => (<option key={p.name} value={p.name}>{p.name} v{p.version||'1.0.0'}</option>))}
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

function VersionBadge({ v }: { v: string }) { return <span className="ml-2 text-[10px] px-1.5 py-0.5 rounded bg-gray-100">v{v||'1.0.0'}</span>; }

function bumpSemver(v = '1.0.0', type = 'patch') {
  const [maj, min, pat] = v.split('.').map((n) => parseInt(n||'0', 10));
  if (type === 'major') return `${maj+1}.0.0`;
  if (type === 'minor') return `${maj}.${min+1}.0`;
  return `${maj}.${min}.${(pat||0)+1}`;
}

function ManagePanel({ rulesRegistry, setRulesRegistry }: { rulesRegistry: RuleDef[], setRulesRegistry: (rules: RuleDef[]) => void }) {
  const [packages, setPackages] = useState<Package[]>([]);
  const [hiddenRuleIds, setHiddenRuleIds] = useState<string[]>([]);
  const [customRules, setCustomRules] = useState<RuleDef[]>([]);

  useEffect(() => {
    const old = loadLS(PKG_KEY, []);
    setPackages(old.map((p: any) => ({ ...p, version: p.version || '1.0.0', history: p.history || [] })));
    setHiddenRuleIds(loadLS(HIDDEN_RULES_KEY, []));
    setCustomRules(loadLS(CUSTOM_RULES_KEY, []));
  }, []);


  // Keep registry in sync with custom rules
  useEffect(() => { setRulesRegistry([ ...BUILTIN_RULES, ...customRules ]); }, [customRules, setRulesRegistry]);

  // Save side‑effects
  useEffect(() => { saveLS(PKG_KEY, packages); }, [packages]);
  useEffect(() => { saveLS(HIDDEN_RULES_KEY, hiddenRuleIds); }, [hiddenRuleIds]);
  useEffect(() => { saveLS(CUSTOM_RULES_KEY, customRules); }, [customRules]);

  // ----- Packages UI -----
  function exportPkgs() { downloadBlob(JSON.stringify(packages, null, 2), 'packages.json', 'application/json'); }
  function importPkgs(file: File) { importJSON(file, (data) => { if (Array.isArray(data)) setPackages(data); else alert('Invalid package file'); }); }
  function deletePkg(name: string) { setPackages((prev: Package[]) => prev.filter((p) => p.name !== name)); }
  function bump(name: string, type: 'patch' | 'minor' | 'major') {
    setPackages((prev: Package[]) => prev.map((p) => {
      if (p.name !== name) return p;
      const nextV = bumpSemver(p.version, type);
      const entry = { version: nextV, ts: Date.now(), rules: p.rules };
      return { ...p, version: nextV, history: [...(p.history||[]), entry] };
    }));
  }
  function rollback(name: string, toVersion: string) {
    setPackages((prev: Package[]) => prev.map((p) => {
      if (p.name !== name) return p;
      const target = (p.history||[]).find((h) => String(h.version) === String(toVersion));
      if (!target) return p;
      return { ...p, version: target.version, rules: target.rules, history: p.history };
    }));
  }

  // ----- Custom Rules UI -----
  const [draft, setDraft] = useState({ id: '', name: '', template: CUSTOM_TEMPLATES[0].template, appliesTo: ['string'], isTransform: true, params: {} });

  function addCustomRule() {
    const tpl = CUSTOM_TEMPLATES.find((t) => t.template === draft.template);
    if (!draft.id || !draft.name || !tpl) return alert('Fill in ID, Name, Template');
    if (!draft.id.startsWith('custom:')) return alert("Custom rule id must start with 'custom:'");
    const def: RuleDef = { id: draft.id, name: draft.name, template: tpl.template, appliesTo: draft.appliesTo, params: tpl.params, isTransform: tpl.kind === 'transform', builtin: false };
    if (customRules.some((r) => r.id === def.id)) return alert('ID already exists');
    setCustomRules((prev) => [...prev, def]);
    setDraft({ id: '', name: '', template: CUSTOM_TEMPLATES[0].template, appliesTo: ['string'], isTransform: true, params: {} });
  }
  function removeCustomRule(id: string) { setCustomRules((prev) => prev.filter((r) => r.id !== id)); }

  return (
    <div className="grid grid-cols-1 xl:grid-cols-3 gap-6">
      {/* Packages */}
      <section className="border rounded-2xl p-4 bg-white xl:col-span-2">
        <div className="flex items-center justify-between mb-2">
          <div className="font-medium">Packages</div>
          <div className="flex items-center gap-2">
            <button onClick={exportPkgs} className="px-3 py-1.5 rounded-xl border">Export JSON</button>
            <label className="px-3 py-1.5 rounded-xl border cursor-pointer">Import JSON
              <input type="file" accept="application/json" className="hidden" onChange={(e) => e.target.files?.[0] && importPkgs(e.target.files[0])} />
            </label>
          </div>
        </div>
        <ul className="space-y-2 max-h-96 overflow-auto">
          {packages.map((p) => (
            <li key={p.name} className="p-3 border rounded-xl">
              <div className="flex items-center justify-between">
                <div className="font-medium">{p.name}<VersionBadge v={p.version} /></div>
                <div className="flex items-center gap-2">
                  <button onClick={() => bump(p.name, 'patch')} className="px-2 py-1 text-xs rounded-lg border">Bump patch</button>
                  <button onClick={() => bump(p.name, 'minor')} className="px-2 py-1 text-xs rounded-lg border">Bump minor</button>
                  <button onClick={() => bump(p.name, 'major')} className="px-2 py-1 text-xs rounded-lg border">Bump major</button>
                  <button onClick={() => deletePkg(p.name)} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
                </div>
              </div>
              {(p.history && p.history.length > 0) && (
                <div className="mt-2 text-xs">
                  <div className="mb-1 text-gray-600">History:</div>
                  <div className="flex flex-wrap gap-2">
                    {p.history.map((h) => (
                      <button key={h.version} onClick={() => rollback(p.name, h.version)} className="px-2 py-1 rounded-lg border">Rollback to v{h.version}</button>
                    ))}
                  </div>
                </div>
              )}
            </li>
          ))}
        </ul>
      </section>

      {/* Rule visibility & Custom rules */}
      <section className="border rounded-2xl p-4 bg-white">
        <div className="font-medium mb-2">Rule visibility (components)</div>
        <div className="text-xs text-gray-500 mb-2">Toggle which rules appear in the "+ Add rule" menu.</div>
        <div className="flex flex-col gap-1 max-h-56 overflow-auto mb-4">
          {rulesRegistry.map((r) => (
            <label key={r.id} className="flex items-center gap-2 text-sm">
              <input type="checkbox" checked={!hiddenRuleIds.includes(r.id)} onChange={(e) => {
                const next = e.target.checked ? hiddenRuleIds.filter((id) => id !== r.id) : [...new Set([...hiddenRuleIds, r.id])];
                setHiddenRuleIds(next);
              }} />
              <span className="font-medium">{r.name}</span>
              <span className="text-xs text-gray-500">({r.id}) {r.builtin ? '' : 'custom'}</span>
            </label>
          ))}
        </div>

        <div className="font-medium mb-2">Custom rules</div>
        <div className="text-xs text-gray-500 mb-2">Create safe, parameterized rules (no code execution).</div>
        <div className="space-y-2 mb-3">
          <input value={draft.id} onChange={(e) => setDraft((d)=>({...d, id: e.target.value}))} placeholder="custom:id (must start with custom:)" className="border rounded-lg px-2 py-1 w-full text-sm" />
          <input value={draft.name} onChange={(e) => setDraft((d)=>({...d, name: e.target.value}))} placeholder="Rule name" className="border rounded-lg px-2 py-1 w-full text-sm" />
          <select value={draft.template} onChange={(e)=> setDraft((d)=>({...d, template: e.target.value}))} className="border rounded-lg px-2 py-1 w-full text-sm">
            {CUSTOM_TEMPLATES.map((t)=> (<option key={t.template} value={t.template}>{t.label}</option>))}
          </select>
          <div className="flex flex-wrap gap-2">
            {DATA_TYPES.map((dt)=> (
              <label key={dt} className="text-xs flex items-center gap-1 border rounded-lg px-2 py-1">
                <input type="checkbox" checked={(draft.appliesTo as string[]).includes(dt)} onChange={(e)=> setDraft((d)=> ({...d, appliesTo: e.target.checked ? Array.from(new Set([...d.appliesTo, dt])) : d.appliesTo.filter((x: string)=> x!==dt) }))} />
                {dt}
              </label>
            ))}
          </div>
          <button onClick={addCustomRule} className="px-3 py-1.5 rounded-xl bg-indigo-600 text-white">Add custom rule</button>
        </div>

        <ul className="space-y-2 max-h-44 overflow-auto">
          {customRules.map((r)=> (
            <li key={r.id} className="p-2 border rounded-xl flex items-center justify-between">
              <div className="text-sm"><span className="font-medium">{r.name}</span> <span className="text-gray-500">({r.id})</span> <Pill tone="indigo">{r.template}</Pill></div>
              <button onClick={()=> removeCustomRule(r.id)} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
            </li>
          ))}
        </ul>
      </section>
    </div>
  );
}

// ========================= Main App =========================
export default function DataCleaner_Batch5() {
  const [step, setStep] = useState(1);
  const [fileMeta, setFileMeta] = useState<{name: string, type: string} | null>(null);
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [colTypes, setColTypes] = useState<{[key: string]: string}>({});
  const [rulesByCol, setRulesByCol] = useState<{[key: string]: RuleInstance[]}>({});
  const [selection, setSelection] = useState<{[key: string]: boolean}>({});

  const [issues, setIssues] = useState<Issue[]>([]);
  const [approved, setApproved] = useState(false);
  const [progress, setProgress] = useState(0);
  const [cleanedRows, setCleanedRows] = useState<any[]>([]);

  const [packages, setPackages] = useState<Package[]>([]);
  const [hiddenRuleIds, setHiddenRuleIds] = useState<string[]>([]);
  const [rulesRegistry, setRulesRegistry] = useState<RuleDef[]>([]);

  useEffect(() => {
    // seed starters if none
    const existing = loadLS(PKG_KEY, []);
    if (existing.length) {
      setPackages(existing)
    } else {
      const starters: Package[] = [
        { name: 'Common Text Hygiene', version: '1.0.0', rules: [ { id: 'trim', params:{} }, { id: 'normalizeWhitespace', params:{} }, { id: 'titlecase', params:{} } ], history: [] },
        { name: 'Email Hygiene', version: '1.0.0', rules: [ { id: 'trim', params:{} }, { id: 'lowercase', params:{} }, { id: 'emailFormat', params:{} }, { id: 'unique', params:{} } ], history: [] },
        { name: 'Date Standard', version: '1.0.0', rules: [ { id: 'trim', params:{} }, { id: 'dateParse', params:{} } ], history: [] },
        { name: 'Numeric Standard', version: '1.0.0', rules: [ { id: 'trim', params:{} }, { id: 'numericCast', params:{} }, { id: 'numberRange', params: {} } ], history: [] },
      ];
      setPackages(starters);
      saveLS(PKG_KEY, starters);
    }
    setHiddenRuleIds(loadLS(HIDDEN_RULES_KEY, []));
    setRulesRegistry([ ...BUILTIN_RULES, ...loadLS(CUSTOM_RULES_KEY, []) ]);
  }, []);


  useEffect(() => { saveLS(PKG_KEY, packages); }, [packages]);
  useEffect(() => { saveLS(HIDDEN_RULES_KEY, hiddenRuleIds); }, [hiddenRuleIds]);

  const rulesById = useMemo(() => Object.fromEntries(rulesRegistry.map((r) => [r.id, r])), [rulesRegistry]);
  const getRuleDef = (id: string) => rulesById[id];

  // -------- Parsing --------
  async function handleFile(file: File | undefined) {
    if (!file) return; setFileMeta({ name: file.name, type: file.type });
    const name = file.name.toLowerCase();
    if (name.endsWith('.csv')) {
      return new Promise<void>((resolve, reject) => {
        Papa.parse(file, { header: true, skipEmptyLines: true, complete: (result) => {
          const rows = result.data as any[]; setRawRows(rows);
          const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r)))); setColumns(cols);
          const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
          const rb: {[key: string]: RuleInstance[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb); setStep(2); resolve();
        }, error: (err) => { alert(err?.message || 'Parse error'); reject(err); } });
      });
    } else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
      const buf = await file.arrayBuffer(); const wb = XLSX.read(buf, { type: 'array' }); const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' }) as any[]; setRawRows(rows);
      const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r)))); setColumns(cols);
      const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
      const rb: {[key: string]: RuleInstance[]} = {}; cols.forEach((c) => (rb[c] = [])); setRulesByCol(rb); setStep(2);
    } else { alert('Unsupported file type. Upload CSV or Excel'); }
  }

  // -------- Rules CRUD --------
  function addRule(col: string, ruleId: string) { const def = getRuleDef(ruleId); if (!def) return; setRulesByCol((prev) => ({ ...prev, [col]: [...(prev[col] || []), { id: ruleId, params: {} }] })); }
  function removeRule(col: string, idx: number) { setRulesByCol((prev) => ({ ...prev, [col]: (prev[col] || []).filter((_, i) => i !== idx) })); }
  function updateRuleParams(col: string, idx: number, key: string, value: any) { setRulesByCol((prev) => { const arr = [...(prev[col] || [])]; arr[idx] = { ...arr[idx], params: { ...(arr[idx].params || {}), [key]: value } }; return { ...prev, [col]: arr }; }); }

  // -------- Packages --------
  function createPackageFromSelected(name: string) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    const allRules: RuleInstance[] = []; colsSelected.forEach((c) => { (rulesByCol[c] || []).forEach((r) => allRules.push({ id: r.id, params: r.params || {} })); });
    const unique: RuleInstance[] = []; const seen = new Set();
    allRules.forEach((r) => { const key = r.id + '::' + JSON.stringify(r.params || {}); if (!seen.has(key)) { seen.add(key); unique.push(r); } });
    const next: Package[] = [ ...packages, { name, version: '1.0.0', rules: unique, history: [] } ]; setPackages(next);
  }
  function applyPackageToSelected(name: string) {
    const pkg = packages.find((p) => p.name === name); if (!pkg) return;
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; pkg.rules.forEach((r) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function applyPackageSubsetToSelected(name: string, ruleIds: string[]) {
    const pkg = packages.find((p) => p.name === name); if (!pkg) return;
    const subset = pkg.rules.filter((r) => ruleIds.includes(r.id));
    const colsSelected = Object.keys(selection).filter((c) => selection[c]); if (!colsSelected.length) return alert('Select columns first.');
    setRulesByCol((prev) => { const copy = { ...prev }; for (const c of colsSelected) { const existing = copy[c] || []; const merged = [...existing]; subset.forEach((r) => { if (!merged.some((m) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) { merged.push({ id: r.id, params: { ...(r.params || {}) } }); } }); copy[c] = merged; } return copy; });
  }
  function deletePackage(name: string) { setPackages((prev: Package[]) => prev.filter((p) => p.name !== name)); }

  // -------- Issues Preview --------
  function previewIssues() {
    if (!rawRows.length) return;
    const newIssues: Issue[] = [];
    rawRows.forEach((row, ri) => {
      columns.forEach((col) => {
        const rlist = rulesByCol[col] || []; if (!rlist.length) return;
        const { cellIssues } = runRulesOnCell(rlist, row[col], getRuleDef);
        if (cellIssues.length) cellIssues.forEach((ci: any) => newIssues.push({ rowIndex: ri + 2, column: col, ruleId: ci.ruleId, message: ci.message, before: ci.before, after: ci.after }));
      });
    });
    // Unique checks
    columns.forEach((col) => {
      const rlist = rulesByCol[col] || []; if (!rlist.some((r) => r.id === 'unique')) return;
      const { isDup } = computeUniqueIssues(rawRows, col);
      rawRows.forEach((row, ri) => { if (isDup(row[col])) newIssues.push({ rowIndex: ri + 2, column: col, ruleId: 'unique', message: 'Duplicate value in column', before: row[col], after: row[col] }); });
    });
    setIssues(newIssues); setApproved(false); setStep(3);
  }

  // -------- Cleaning --------
  function cleanData() {
    if (!approved) return;
    setProgress(5);
    const transformsByCol: {[key: string]: RuleInstance[]} = {}; 
    for (const col of columns) { 
      transformsByCol[col] = (rulesByCol[col] || []).filter((r) => !!getRuleDef(r.id)?.isTransform); 
    }
    const out = rawRows.map((row) => {
      const newRow = { ...row };
      for (const col of columns) {
        let v = newRow[col];
        for (const r of (transformsByCol[col] || [])) {
          const def = getRuleDef(r.id);
          const res = def?.builtin ? runBuiltinRule(r, v) : runCustomRule({ ...r, template: def?.template }, v);
          v = res.after;
        }
        newRow[col] = v;
      }
      return newRow;
    });
    setProgress(70);
    setTimeout(() => { setCleanedRows(out); setProgress(100); setStep(4); }, 300);
  }

  // -------- Derived --------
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
            <p className="text-sm text-gray-600 mb-4">Your data stays on your device. Processed locally in your browser.</p>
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
              <div className="flex items-center gap-2">
                <button onClick={() => toggleSelectAll(!allColumnsSelected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{allColumnsSelected ? 'Unselect all' : 'Select all'}</button>
                <PackageControls
                  packages={packages}
                  onCreate={(name) => createPackageFromSelected(name)}
                  onApply={(name) => applyPackageToSelected(name)}
                  onApplySubset={(name, ids) => applyPackageSubsetToSelected(name, ids)}
                  onDelete={(name) => deletePackage(name)}
                  onManage={() => setStep(5)}
                />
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
                            <RulePill key={col+idx} rule={r} def={getRuleDef(r.id)!} onRemove={() => removeRule(col, idx)} onParamChange={(key, val) => updateRuleParams(col, idx, key, val)} />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <RuleAdder colType={colTypes[col]} rulesRegistry={rulesRegistry} hiddenRuleIds={hiddenRuleIds} onAdd={(ruleId) => addRule(col, ruleId)} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Tip: Build a package from selected columns, then apply it elsewhere.</div>
              <div className="flex items-center gap-2">
                <button onClick={() => setStep(1)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
                <button onClick={() => previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 3: Review Issues */}
        {step === 3 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">3) Detected Issues Before Cleaning</h2>
              <div className="flex items-center gap-2">
                <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
                <button onClick={() => { setApproved(true); cleanData(); }} className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700">Approve & Clean</button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-2xl">
                <div className="text-sm text-gray-500">Total issues</div>
                <div className="text-2xl font-semibold">{issueCounts.total}</div>
              </div>
              <div className="p-4 border rounded-2xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">Issues by column</div>
                <div className="flex flex-wrap gap-2">
                  {columns.map((c) => (<span key={c} className="px-2 py-1 rounded-full bg-gray-100 text-xs">{c}: {issueCounts.byCol[c] || 0}</span>))}
                </div>
              </div>
            </div>

            <IssuesTable issues={issues} />

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Transforms (trim, case, parse, cast, custom transforms) are applied in order. Validation‑only rules are reported but not auto‑fixed.</div>
              <div className="flex items-center gap-2">
                <button disabled={!approved} onClick={cleanData} className={`px-4 py-2 rounded-2xl font-medium shadow ${approved? 'bg-indigo-600 text-white hover:bg-indigo-700' : 'bg-gray-200 text-gray-500 cursor-not-allowed'}`}>Start Cleaning</button>
                <button onClick={() => exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 4: Clean & Export */}
        {step === 4 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">4) Cleaned Data & Export</h2>
              <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
            </div>

            <div className="mb-4">
              <div className="h-3 bg-gray-200 rounded-full overflow-hidden"><div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} /></div>
              <div className="text-xs text-gray-500 mt-1">Progress: {progress}%</div>
            </div>

            <div className="flex flex-wrap gap-2 mb-4">
              <button onClick={() => exportAsCSV(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned CSV</button>
              <button onClick={() => exportAsXLSX(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned Excel</button>
              <button onClick={() => exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
            </div>

            <div className="overflow-auto border rounded-2xl max-h-[50vh]">
              <table className="min-w-full text-xs">
                <thead className="bg-gray-50 sticky top-0">
                  <tr>{columns.map((c) => (<th key={c} className="text-left p-2 border-b">{c}</th>))}</tr>
                </thead>
                <tbody>
                  {cleanedRows.slice(0, 200).map((row, idx) => (
                    <tr key={idx} className={idx % 2 ? 'bg-gray-50' : 'bg-white'}>
                      {columns.map((c) => (<td key={c} className="p-2 border-b">{String(row[c] ?? "")}</td>))}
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
              <h2 className="text-lg font-semibold">5) Manage Packages, Visibility & Custom Rules</h2>
              <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
            </div>
            <ManagePanel rulesRegistry={rulesRegistry} setRulesRegistry={setRulesRegistry} />
          </section>
        )}
      </main>
    </div>
  );
}
