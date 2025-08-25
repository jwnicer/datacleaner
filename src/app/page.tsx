"use client";

import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";
import { motion } from "framer-motion";

/**
 * Data Cleaner App (No-AI)
 * ---------------------------------
 * A client‑side React app that:
 * 1) Uploads CSV/XLSX
 * 2) Auto‑detects column data types (mapper) and lets you override
 * 3) Lets you configure per‑column data quality/format rules or apply a saved package
 * 4) Shows detected issues (row+column) before cleaning
 * 5) Approve -> run cleaning (transform) 
 * 6) Export cleaned file (CSV/XLSX) and issue report
 *
 * Designed to run standalone in the browser; no Firebase/GenKit required.
 *
 * Styling: Tailwind only (no external UI kit assumptions).  
 * Dependencies: papaparse, xlsx, dayjs
 */

const STEPS = [
  { id: 1, name: "Upload" },
  { id: 2, name: "Mapper & Rules" },
  { id: 3, name: "Review Issues" },
  { id: 4, name: "Clean & Export" },
  { id: 5, name: "Manage" },
];

// --- Data types our mapper supports ---
const DATA_TYPES = [
  "string",
  "number",
  "integer",
  "date",
  "boolean",
  "email",
  "url",
];

// --- Rule Registry ---
// Each rule has: id, name, appliesTo (types), hasParams, params schema, isTransform
const RULES_REGISTRY = [
  {
    id: "required",
    name: "Required (non-empty)",
    appliesTo: DATA_TYPES,
    params: [],
    isTransform: false,
  },
  {
    id: "trim",
    name: "Trim whitespace",
    appliesTo: ["string", "email", "url"],
    params: [],
    isTransform: true,
  },
  {
    id: "normalizeWhitespace",
    name: "Normalize inner whitespace",
    appliesTo: ["string"],
    params: [],
    isTransform: true,
  },
  {
    id: "lowercase",
    name: "Lowercase",
    appliesTo: ["string", "email", "url"],
    params: [],
    isTransform: true,
  },
  {
    id: "uppercase",
    name: "Uppercase",
    appliesTo: ["string"],
    params: [],
    isTransform: true,
  },
  {
    id: "titlecase",
    name: "Title Case",
    appliesTo: ["string"],
    params: [],
    isTransform: true,
  },
  {
    id: "emailFormat",
    name: "Valid email format",
    appliesTo: ["string", "email"],
    params: [],
    isTransform: false,
  },
  {
    id: "urlFormat",
    name: "Valid URL format",
    appliesTo: ["string", "url"],
    params: [],
    isTransform: false,
  },
  {
    id: "numericCast",
    name: "Cast to number",
    appliesTo: ["string", "number", "integer"],
    params: [],
    isTransform: true,
  },
  {
    id: "numberRange",
    name: "Number in range",
    appliesTo: ["number", "integer"],
    params: [
      { key: "min", label: "Min", type: "number", optional: true },
      { key: "max", label: "Max", type: "number", optional: true },
    ],
    isTransform: false,
  },
  {
    id: "dateParse",
    name: "Parse date -> YYYY-MM-DD",
    appliesTo: ["string", "date"],
    params: [],
    isTransform: true,
  },
  {
    id: "unique",
    name: "Unique in column",
    appliesTo: ["string", "number", "integer", "email", "url"],
    params: [],
    isTransform: false,
  },
  {
    id: "regex",
    name: "Match regex (validate)",
    appliesTo: DATA_TYPES,
    params: [
      { key: "pattern", label: "Pattern", type: "string", optional: false },
      { key: "flags", label: "Flags", type: "string", optional: true },
    ],
    isTransform: false,
  },
];

// --- Utilities ---
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));

function looksLikeEmail(s: any) {
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(asString(s).trim());
}
function looksLikeURL(s: any) {
  try {
    const u = new URL(asString(s).trim());
    return !!u.hostname;
  } catch (e) {
    return false;
  }
}
function looksLikeBoolean(s: any) {
  const v = asString(s).trim().toLowerCase();
  return ["true", "false", "yes", "no", "y", "n", "1", "0"].includes(v);
}
function toBoolean(s: any) {
  const v = asString(s).trim().toLowerCase();
  return ["true", "yes", "y", "1"].includes(v);
}
function numericish(s: any) {
  if (typeof s === "number") return true;
  if (typeof s !== "string") s = String(s ?? "");
  if (!s) return false;
  return !isNaN(Number(s.replace(/,/g, "")));
}
function integerish(s: any) {
  if (!numericish(s)) return false;
  const n = Number(String(s).replace(/,/g, ""));
  return Number.isInteger(n);
}
function dateish(s: any) {
  if (s instanceof Date) return true;
  const str = asString(s).trim();
  if (!str) return false;
  const d = dayjs(str);
  return d.isValid();
}

function detectColumnType(values: any[]) {
  // Sample up to first 200 non-empty values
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
  // Prioritize strongest signals
  if (tests.email > 0.8) return "email";
  if (tests.url > 0.8) return "url";
  if (tests.boolean > 0.8) return "boolean";
  if (tests.integer > 0.8) return "integer";
  if (tests.number > 0.8) return "number";
  if (tests.date > 0.6) return "date"; // date parsing is fuzzy
  return "string";
}

function titleCase(str: any) {
  return asString(str)
    .toLowerCase()
    .replace(/\b([a-z])(\w*)/g, (_: any, a: string, b: string) => a.toUpperCase() + b);
}

// Download helpers
function downloadBlob(content: any, filename: string, contentType: string) {
  const blob = new Blob([content], { type: contentType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function exportAsCSV(rows: any[], filename = "cleaned.csv") {
  const csv = Papa.unparse(rows, { quotes: false });
  downloadBlob(csv, filename, "text/csv;charset=utf-8;");
}

function exportAsXLSX(rows: any[], filename = "cleaned.xlsx") {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
  XLSX.writeFile(wb, filename);
}

// --- Rule execution ---
function runRuleOnValue(rule: any, value: any, column: any, params: any) {
  const v0 = value;
  const vStr = asString(value);
  switch (rule.id) {
    case "required": {
      if (isEmpty(v0)) {
        return { issue: `Empty required value`, after: v0 };
      }
      return { ok: true, after: v0 };
    }
    case "trim": {
      const after = vStr.trim();
      if (after !== v0) return { issue: `Trimmed whitespace`, after };
      return { ok: true, after };
    }
    case "normalizeWhitespace": {
      const after = vStr.replace(/\s+/g, " ");
      if (after !== v0) return { issue: `Normalized inner whitespace`, after };
      return { ok: true, after };
    }
    case "lowercase": {
      const after = vStr.toLowerCase();
      if (after !== v0) return { issue: `Lowercased`, after };
      return { ok: true, after };
    }
    case "uppercase": {
      const after = vStr.toUpperCase();
      if (after !== v0) return { issue: `Uppercased`, after };
      return { ok: true, after };
    }
    case "titlecase": {
      const after = titleCase(vStr);
      if (after !== v0) return { issue: `Title-cased`, after };
      return { ok: true, after };
    }
    case "emailFormat": {
      if (!isEmpty(v0) && !looksLikeEmail(v0)) {
        return { issue: `Invalid email format`, after: v0 };
      }
      return { ok: true, after: v0 };
    }
    case "urlFormat": {
      if (!isEmpty(v0) && !looksLikeURL(v0)) {
        return { issue: `Invalid URL format`, after: v0 };
      }
      return { ok: true, after: v0 };
    }
    case "numericCast": {
      if (isEmpty(v0)) return { ok: true, after: v0 };
      const s = vStr.replace(/,/g, "");
      const n = Number(s);
      if (Number.isNaN(n)) {
        return { issue: `Cannot cast to number`, after: v0 };
      }
      return { issue: v0 !== n ? `Casted to number` : undefined, after: n };
    }
    case "numberRange": {
      if (isEmpty(v0)) return { ok: true, after: v0 };
      const n = typeof v0 === "number" ? v0 : Number(vStr.replace(/,/g, ""));
      if (Number.isNaN(n)) return { issue: `Not a number`, after: v0 };
      const { min, max } = params || {};
      if (min !== undefined && n < Number(min)) {
        return { issue: `Below min ${min}`, after: v0 };
      }
      if (max !== undefined && n > Number(max)) {
        return { issue: `Above max ${max}`, after: v0 };
      }
      return { ok: true, after: v0 };
    }
    case "dateParse": {
      if (isEmpty(v0)) return { ok: true, after: v0 };
      const d = dayjs(v0);
      if (!d.isValid()) return { issue: `Unparseable date`, after: v0 };
      const after = d.format("YYYY-MM-DD");
      if (after !== v0) return { issue: `Reformatted date`, after };
      return { ok: true, after };
    }
    case "unique": {
      // Handled in a column-level pass (needs set membership). Here do nothing.
      return { ok: true, after: v0 };
    }
    case "regex": {
      const { pattern, flags } = params || {};
      if (!pattern) return { ok: true, after: v0 };
      try {
        const re = new RegExp(pattern, flags || undefined);
        if (!isEmpty(v0) && !re.test(asString(v0))) {
          return { issue: `Does not match /${pattern}/${flags || ""}` , after: v0 };
        }
        return { ok: true, after: v0 };
      } catch (e) {
        return { issue: `Bad regex pattern`, after: v0 };
      }
    }
    default:
      return { ok: true, after: v0 };
  }
}

// Apply rules in order, returning {after, issues[]} with suggested fixes when possible
function runRulesOnCell(rulesForCol: any[], value: any, column: any) {
  let after = value;
  const cellIssues: any[] = [];
  for (const r of rulesForCol) {
    const res = runRuleOnValue(r, after, column, r.params);
    if (res.issue) {
      cellIssues.push({ ruleId: r.id, message: res.issue, before: after, after: res.after });
    }
    after = res.after;
  }
  return { after, cellIssues };
}

function computeUniqueIssues(data: any[], column: any) {
  const seen = new Set();
  const dups = new Set();
  data.forEach((row) => {
    const key = JSON.stringify(row[column]);
    if (seen.has(key)) dups.add(key); else seen.add(key);
  });
  return { isDup: (v: any) => dups.has(JSON.stringify(v)) };
}

// --- LocalStorage helpers for Packages & Visibility ---
const PKG_KEY = "dataCleaner_rulePackages_v1";
const loadPackages = () => { try { return JSON.parse(localStorage.getItem(PKG_KEY) || "[]"); } catch { return []; } };
const savePackages = (pkgs: any) => localStorage.setItem(PKG_KEY, JSON.stringify(pkgs));

const HIDDEN_RULES_KEY = "dataCleaner_hiddenRules_v1";
const loadHiddenRuleIds = () => { try { return JSON.parse(localStorage.getItem(HIDDEN_RULES_KEY) || "[]"); } catch { return []; } };
const saveHiddenRuleIds = (ids: any) => localStorage.setItem(HIDDEN_RULES_KEY, JSON.stringify(ids));

// --- Main App ---
export default function DataCleanerApp() {
  const [step, setStep] = useState(1);
  const [fileMeta, setFileMeta] = useState<any>(null); // {name, type}
  const [rawRows, setRawRows] = useState<any[]>([]); // array of objects
  const [columns, setColumns] = useState<any[]>([]);
  const [colTypes, setColTypes] = useState<any>({}); // {col: type}
  const [rulesByCol, setRulesByCol] = useState<any>({}); // {col: [{id, params}]}
  const [issues, setIssues] = useState<any[]>([]); // rows of {rowIndex, column, ruleId, message, before, after}
  const [approved, setApproved] = useState(false);
  const [cleanedRows, setCleanedRows] = useState<any[]>([]);
  const [progress, setProgress] = useState(0);
  const [packages, setPackages] = useState(loadPackages());
  const [selection, setSelection] = useState<any>({});
  const [hiddenRuleIds, setHiddenRuleIds] = useState(loadHiddenRuleIds());

  // Seed a few starter packages on first run
  useEffect(() => {
    if (!packages || packages.length === 0) {
      const starters = [
        { name: "Common Text Hygiene", rules: [ { id: "trim" }, { id: "normalizeWhitespace" }, { id: "titlecase" } ] },
        { name: "Email Hygiene", rules: [ { id: "trim" }, { id: "lowercase" }, { id: "emailFormat" }, { id: "unique" } ] },
        { name: "Date Standard", rules: [ { id: "trim" }, { id: "dateParse" } ] },
        { name: "Numeric Standard", rules: [ { id: "trim" }, { id: "numericCast" }, { id: "numberRange", params: {} } ] },
      ];
      setPackages(starters);
      savePackages(starters);
    }
  }, []); // selected columns map

  // --- Parsing ---
  async function handleFile(file: File) {
    if (!file) return;
    setFileMeta({ name: file.name, type: file.type });
    const name = file.name.toLowerCase();
    if (name.endsWith(".csv")) {
      return new Promise((resolve, reject) => {
        Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          complete: (result) => {
            const rows = result.data as any[];
            setRawRows(rows);
            const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r))));
            setColumns(cols);
            // infer types
            const typeMap: any = {};
            cols.forEach((c) => {
              const values = rows.map((r) => r[c]);
              typeMap[c] = detectColumnType(values);
            });
            setColTypes(typeMap);
            // init empty rules for each column
            const rb: any = {};
            cols.forEach((c) => (rb[c] = []));
            setRulesByCol(rb);
            setStep(2);
            resolve(undefined);
          },
          error: (err) => reject(err),
        });
      });
    } else if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: "" }) as any[];
      setRawRows(rows);
      const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r))));
      setColumns(cols);
      const typeMap: any = {};
      cols.forEach((c) => {
        const values = rows.map((r) => r[c]);
        typeMap[c] = detectColumnType(values);
      });
      setColTypes(typeMap);
      const rb: any = {};
      cols.forEach((c) => (rb[c] = []));
      setRulesByCol(rb);
      setStep(2);
    } else {
      alert("Unsupported file type. Please upload CSV or Excel (.xlsx/.xls)");
    }
  }

  // --- Rules: add/remove/edit ---
  function addRule(col: any, ruleId: any) {
    const rule = RULES_REGISTRY.find((r) => r.id === ruleId);
    if (!rule) return;
    setRulesByCol((prev: any) => ({
      ...prev,
      [col]: [...(prev[col] || []), { id: rule.id, params: {} }],
    }));
  }
  function removeRule(col: any, idx: any) {
    setRulesByCol((prev: any) => ({
      ...prev,
      [col]: (prev[col] || []).filter((_: any, i: number) => i !== idx),
    }));
  }
  function updateRuleParams(col: any, idx: any, key: any, value: any) {
    setRulesByCol((prev: any) => {
      const arr = [...(prev[col] || [])];
      arr[idx] = { ...arr[idx], params: { ...(arr[idx].params || {}), [key]: value } };
      return { ...prev, [col]: arr };
    });
  }

  // --- Packages ---
  function createPackageFromSelected(name: string) {
    const colsSelected = Object.keys(selection).filter((c) => selection[c]);
    if (colsSelected.length === 0) return alert("Select columns first.");
    // Merge rules from selected columns into one package (dedupe by id+params JSON)
    const allRules: any[] = [];
    colsSelected.forEach((c) => {
      (rulesByCol[c] || []).forEach((r: any) => allRules.push({ id: r.id, params: r.params || {} }));
    });
    const unique: any[] = [];
    const seen = new Set();
    allRules.forEach((r) => {
      const key = r.id + "::" + JSON.stringify(r.params || {});
      if (!seen.has(key)) { seen.add(key); unique.push(r); }
    });
    const newPkgs = [...packages, { name, rules: unique }];
    setPackages(newPkgs);
    savePackages(newPkgs);
  }
  function applyPackageToSelected(name: string) {
    const pkg = packages.find((p: any) => p.name === name);
    if (!pkg) return;
    const colsSelected = Object.keys(selection).filter((c) => selection[c]);
    if (colsSelected.length === 0) return alert("Select columns first.");
    setRulesByCol((prev: any) => {
      const copy = { ...prev };
      for (const c of colsSelected) {
        const existing = copy[c] || [];
        const merged = [...existing];
        (pkg as any).rules.forEach((r: any) => {
          if (!merged.some((m: any) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) {
            merged.push({ id: r.id, params: { ...(r.params || {}) } });
          }
        });
        copy[c] = merged;
      }
      return copy;
    });
  }
  function applyPackageSubsetToSelected(name: any, ruleIds: any) {
    const pkg = packages.find((p: any) => p.name === name);
    if (!pkg) return;
    const subset = (pkg as any).rules.filter((r: any) => ruleIds.includes(r.id));
    const colsSelected = Object.keys(selection).filter((c) => selection[c]);
    if (colsSelected.length === 0) return alert("Select columns first.");
    setRulesByCol((prev: any) => {
      const copy = { ...prev };
      for (const c of colsSelected) {
        const existing = copy[c] || [];
        const merged = [...existing];
        subset.forEach((r: any) => {
          if (!merged.some((m: any) => m.id === r.id && JSON.stringify(m.params||{}) === JSON.stringify(r.params||{}))) {
            merged.push({ id: r.id, params: { ...(r.params || {}) } });
          }
        });
        copy[c] = merged;
      }
      return copy;
    });
  }
  function deletePackage(name: string) {
    const newPkgs = packages.filter((p: any) => p.name !== name);
    setPackages(newPkgs);
    savePackages(newPkgs);
  }

  // --- Issue detection (preview) ---
  function previewIssues() {
    if (!rawRows.length) return;
    const newIssues: any[] = [];
    // First, per column rule execution (cell-level)
    rawRows.forEach((row, ri) => {
      columns.forEach((col) => {
        const rlist = rulesByCol[col] || [];
        if (!rlist.length) return;
        const { after, cellIssues } = runRulesOnCell(rlist, row[col], col);
        if (cellIssues.length) {
          cellIssues.forEach((ci: any) => newIssues.push({
            rowIndex: ri + 2, // +1 header, +1 1-based row index
            column: col,
            ruleId: ci.ruleId,
            message: ci.message,
            before: ci.before,
            after: ci.after,
          }));
        }
      });
    });
    // Second, unique-in-column rule (needs entire column)
    columns.forEach((col) => {
      const rlist = rulesByCol[col] || [];
      if (!rlist.some((r: any) => r.id === "unique")) return;
      const { isDup } = computeUniqueIssues(rawRows, col);
      rawRows.forEach((row, ri) => {
        if (isDup(row[col])) {
          newIssues.push({
            rowIndex: ri + 2,
            column: col,
            ruleId: "unique",
            message: "Duplicate value in column",
            before: row[col],
            after: row[col],
          });
        }
      });
    });
    setIssues(newIssues);
    setApproved(false);
    setStep(3);
  }

  // --- Cleaning ---
  function cleanData() {
    setProgress(5);
    // Apply transforms only; validations that are not transforms remain as remarks
    const transforms: any = {};
    for (const col of columns) {
      transforms[col] = (rulesByCol[col] || []).filter((r: any) => {
        const def = RULES_REGISTRY.find((d) => d.id === r.id);
        return def?.isTransform;
      });
    }
    const out = rawRows.map((row, ri) => {
      const newRow = { ...row };
      for (const col of columns) {
        let v = newRow[col];
        for (const r of transforms[col]) {
          const res = runRuleOnValue(r, v, col, r.params);
          v = res.after;
        }
        newRow[col] = v;
      }
      return newRow;
    });
    // Simulate progress a bit
    setProgress(70);
    // (Optional) Could re-run validations and warn if unresolved issues remain
    setTimeout(() => {
      setCleanedRows(out);
      setProgress(100);
      setStep(4);
    }, 300);
  }

  // --- Derived stats ---
  const issueCounts = useMemo(() => {
    const byCol: any = {};
    issues.forEach((i) => {
      byCol[i.column] = (byCol[i.column] || 0) + 1;
    });
    return { total: issues.length, byCol };
  }, [issues]);

  // --- UI helpers ---
  const allColumnsSelected = columns.length > 0 && columns.every((c) => selection[c]);
  const toggleSelectAll = (val: boolean) => setSelection(Object.fromEntries(columns.map((c) => [c, val])));

  const importJSON = (file: File, onData: (data: any) => void) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try { const data = JSON.parse(e.target?.result as string); onData(data); }
      catch { alert("Invalid JSON"); }
    };
    reader.readAsText(file);
  }

  const exportIssuesCSV = (issues: any[]) => {
    const rows = issues.map((i) => ({ Row: i.rowIndex, Column: i.column, Rule: i.ruleId, Issue: i.message, Before: i.before, Suggested: i.after }));
    exportAsCSV(rows, "issues.csv");
  }


  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900">
      <header className="sticky top-0 z-20 bg-white/80 backdrop-blur border-b border-gray-200">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-indigo-600 text-white grid place-items-center font-bold">DC</div>
            <div>
              <h1 className="text-xl font-semibold">Data Cleaner (No‑AI)</h1>
              <p className="text-xs text-gray-500">Upload → Map → Review → Clean → Export</p>
            </div>
          </div>
        </div>
        <Stepper steps={STEPS} step={step} setStep={setStep} />
      </header>

      <main className="mx-auto max-w-7xl px-4 py-6">
        {/* Step 1: Upload */}
        {step === 1 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <h2 className="text-lg font-semibold mb-2">1) Upload CSV or Excel</h2>
            <p className="text-sm text-gray-600 mb-4">Your data stays on your device. We process everything in the browser.</p>
            <div className="border-2 border-dashed rounded-xl p-8 grid place-items-center">
              <input
                type="file"
                accept=".csv,.xlsx,.xls"
                onChange={(e) => handleFile(e.target.files?.[0] as File)}
                className="block w-full text-sm text-gray-700 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100"
              />
            </div>
            {fileMeta && (
              <div className="mt-4 text-sm text-gray-700">Loaded: <span className="font-medium">{fileMeta.name}</span> — {rawRows.length} rows</div>
            )}
          </section>
        )}

        {/* Step 2: Mapper & Rules */}
        {step === 2 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">2) Mapper & Rule Selection</h2>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => toggleSelectAll(!allColumnsSelected)}
                  className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50"
                >{allColumnsSelected ? "Unselect all" : "Select all"}</button>
                <PackageControls
                  packages={packages}
                  onCreate={(name) => createPackageFromSelected(name)}
                  onApply={(name) => applyPackageToSelected(name)}
                  onApplySubset={(name, ids) => applyPackageSubsetToSelected(name, ids)}
                  onDelete={(name) => deletePackage(name)}
                  onManage={() => setStep(5)}
                />
                <button
                  onClick={() => previewIssues()}
                  className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700"
                >Preview Detected Issues</button>
              </div>
            </div>

            <div className="overflow-auto border rounded-xl">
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
                      <td className="p-3 border-b align-top">
                        <input
                          type="checkbox"
                          checked={!!selection[col]}
                          onChange={(e) => setSelection((s: any) => ({ ...s, [col]: e.target.checked }))}
                        />
                      </td>
                      <td className="p-3 border-b align-top font-medium">{col}</td>
                      <td className="p-3 border-b align-top text-gray-600">{colTypes[col]}</td>
                      <td className="p-3 border-b align-top">
                        <select
                          value={colTypes[col]}
                          onChange={(e) => setColTypes((t: any) => ({ ...t, [col]: e.target.value }))}
                          className="border rounded-lg px-2 py-1"
                        >
                          {DATA_TYPES.map((t) => (
                            <option key={t} value={t}>{t}</option>
                          ))}
                        </select>
                      </td>
                      <td className="p-3 border-b align-top">
                        <div className="flex flex-wrap gap-2">
                          {(rulesByCol[col] || []).map((r: any, idx: number) => (
                            <RulePill
                              key={col+idx}
                              rule={r}
                              onRemove={() => removeRule(col, idx)}
                              onParamChange={(key, val) => updateRuleParams(col, idx, key, val)}
                            />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <RuleAdder
                          colType={colTypes[col]}
                          hiddenRuleIds={hiddenRuleIds}
                          onAdd={(ruleId) => addRule(col, ruleId)}
                        />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Tip: Build a package from selected columns, then apply it elsewhere.</div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => setStep(1)}
                  className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50"
                >Back</button>
                <button
                  onClick={() => previewIssues()}
                  className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700"
                >Preview Detected Issues</button>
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
                <button
                  onClick={() => setStep(2)}
                  className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50"
                >Back to Mapper</button>
                <button
                  onClick={() => { setApproved(true); }}
                  className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700"
                >Approve</button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-xl">
                <div className="text-sm text-gray-500">Total issues</div>
                <div className="text-2xl font-semibold">{issueCounts.total}</div>
              </div>
              <div className="p-4 border rounded-xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">Issues by column</div>
                <div className="flex flex-wrap gap-2">
                  {columns.map((c) => (
                    <span key={c} className="px-2 py-1 rounded-full bg-gray-100 text-xs">{c}: {issueCounts.byCol[c] || 0}</span>
                  ))}
                </div>
              </div>
            </div>

            <IssuesTable issues={issues} />

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">We only apply transformations (e.g., trim, case, parse). Validation-only rules (e.g., required, email format) are reported but not auto-fixed.</div>
              <div className="flex items-center gap-2">
                <button
                  disabled={!approved}
                  onClick={cleanData}
                  className={`px-4 py-2 rounded-2xl font-medium shadow ${approved?"bg-indigo-600 text-white hover:bg-indigo-700":"bg-gray-200 text-gray-500 cursor-not-allowed"}`}
                >Start Cleaning</button>
                <button
                  onClick={() => exportIssuesCSV(issues)}
                  className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50"
                >Export Issue Report (CSV)</button>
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
              <div className="h-3 bg-gray-200 rounded-full overflow-hidden">
                <div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} />
              </div>
              <div className="text-xs text-gray-500 mt-1">Progress: {progress}%</div>
            </div>

            <div className="flex flex-wrap gap-2 mb-4">
              <button
                onClick={() => exportAsCSV(cleanedRows)}
                className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700"
              >Export Cleaned CSV</button>
              <button
                onClick={() => exportAsXLSX(cleanedRows)}
                className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700"
              >Export Cleaned Excel</button>
              <button
                onClick={() => exportIssuesCSV(issues)}
                className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50"
              >Export Issue Report (CSV)</button>
            </div>

            <div className="overflow-auto border rounded-xl max-h-[50vh]">
              <table className="min-w-full text-xs">
                <thead className="bg-gray-50 sticky top-0">
                  <tr>
                    {columns.map((c) => (
                      <th key={c} className="text-left p-2 border-b">{c}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {cleanedRows.slice(0, 200).map((row, idx) => (
                    <tr key={idx} className="odd:bg-white even:bg-gray-50">
                      {columns.map((c) => (
                        <td key={c} className="p-2 border-b">{String(row[c] ?? "")}</td>
                      ))}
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
              <button onClick={() => setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
            </div>
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Packages</div>
                <div className="flex items-center gap-2 mb-2">
                  <button onClick={() => downloadBlob(JSON.stringify(packages, null, 2), "packages.json", "application/json")} className="px-3 py-1.5 rounded-xl border">Export JSON</button>
                  <label className="px-3 py-1.5 rounded-xl border cursor-pointer">
                    Import JSON
                    <input type="file" accept="application/json" className="hidden" onChange={(e) => e.target.files?.[0] && importJSON(e.target.files[0], (data) => { if (Array.isArray(data)) { setPackages(data); savePackages(data); } else { alert('Invalid package file'); } })} />
                  </label>
                </div>
                <ul className="space-y-2 max-h-72 overflow-auto">
                  {packages.map((p: any) => (
                    <li key={p.name} className="p-2 border rounded-xl flex items-center gap-2">
                      <input defaultValue={p.name} onBlur={(e) => { const nn = e.target.value.trim(); if (nn && nn !== p.name) { const next = packages.map((x: any) => x.name === p.name ? { ...x, name: nn } : x); setPackages(next); savePackages(next); } }} className="border rounded px-2 py-1 text-sm flex-1" />
                      <button onClick={() => { const next = packages.filter((x: any) => x.name !== p.name); setPackages(next); savePackages(next); }} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
                    </li>
                  ))}
                </ul>
              </div>

              <div className="border rounded-2xl p-4">
                <div className="font-medium mb-2">Rule visibility (components)</div>
                <div className="text-xs text-gray-500 mb-2">Toggle which rules appear in the "+ Add rule" menu.</div>
                <div className="flex flex-col gap-1 max-h-72 overflow-auto">
                  {RULES_REGISTRY.map((r) => (
                    <label key={r.id} className="flex items-center gap-2 text-sm">
                      <input type="checkbox" checked={!hiddenRuleIds.includes(r.id)} onChange={(e) => {
                        const next = e.target.checked ? hiddenRuleIds.filter((id) => id !== r.id) : [...new Set([...hiddenRuleIds, r.id])];
                        setHiddenRuleIds(next); saveHiddenRuleIds(next);
                      }} />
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

function RuleAdder({ colType, hiddenRuleIds = [], onAdd }: { colType: any, hiddenRuleIds: any[], onAdd: (ruleId: string) => void }) {
  const options = RULES_REGISTRY.filter((r) => r.appliesTo.includes(colType) && !hiddenRuleIds.includes(r.id));
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const filtered = options.filter((o) => o.name.toLowerCase().includes(search.toLowerCase()));
  return (
    <div className="relative inline-block">
      <button onClick={() => setOpen((v) => !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">+ Add rule</button>
      {open && (
        <div className="absolute right-0 mt-2 w-72 bg-white border rounded-xl shadow-lg z-10 p-2">
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search rules..."
            className="w-full border rounded-lg px-2 py-1 text-sm mb-2"
          />
          <div className="max-h-64 overflow-auto">
            {filtered.map((o) => (
              <button
                key={o.id}
                onClick={() => { onAdd(o.id); setOpen(false); }}
                className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-gray-100"
              >{o.name}</button>
            ))}
            {filtered.length === 0 && (
              <div className="text-xs text-gray-500 px-2 py-1">No rules for '{colType}'</div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

function PackageControls({ packages, onCreate, onApply, onApplySubset, onDelete, onManage }: { packages: any[], onCreate: (name: string) => void, onApply: (name: string) => void, onApplySubset: (name: string, ids: string[]) => void, onDelete: (name: string) => void, onManage: () => void }) {
  const [pkgName, setPkgName] = useState("");
  const [selected, setSelected] = useState("");
  const [showSubset, setShowSubset] = useState(false);
  const pkg = packages.find((p) => p.name === selected);
  const [subset, setSubset] = useState(new Set());
  useEffect(() => { if (pkg) setSubset(new Set((pkg as any).rules.map((r: any) => r.id))); }, [pkg]);
  const toggleSubset = (id: string) => setSubset((prev) => { const next = new Set(Array.from(prev)); if (next.has(id)) next.delete(id); else next.add(id); return next; });

  return (
    <div className="flex items-center gap-2">
      <input value={pkgName} onChange={(e) => setPkgName(e.target.value)} placeholder="New package name" className="border rounded-lg px-2 py-1 text-sm" />
      <button onClick={() => { if (pkgName.trim()) { onCreate(pkgName.trim()); setPkgName(""); } }} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Save as Package</button>

      <select value={selected} onChange={(e) => setSelected(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
        <option value="">Select package</option>
        {packages.map((p: any) => (<option key={p.name} value={p.name}>{p.name}</option>))}
      </select>
      <button onClick={() => selected && onApply(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply</button>
      <button onClick={() => selected && setShowSubset(true)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply some…</button>
      <button onClick={() => selected && onDelete(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50 text-red-600">Delete</button>
      <button onClick={onManage} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Manage</button>

      {showSubset && pkg && (
        <div className="fixed inset-0 z-30 bg-black/30 grid place-items-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg p-4">
            <div className="flex items-center justify-between mb-2">
              <div className="font-semibold">Apply some rules from: {pkg.name}</div>
              <button onClick={() => setShowSubset(false)} className="px-2 py-1 rounded-lg border">Close</button>
            </div>
            <div className="max-h-80 overflow-auto space-y-1">
              {(pkg as any).rules.map((r: any) => (
                <label key={r.id} className="flex items-center gap-2 text-sm">
                  <input type="checkbox" checked={subset.has(r.id)} onChange={() => toggleSubset(r.id)} />
                  <span className="font-medium">{r.id}</span>
                </label>
              ))}
            </div>
            <div className="mt-3 flex items-center justify-end gap-2">
              <button onClick={() => { onApplySubset && onApplySubset(pkg.name, Array.from(subset) as string[]); setShowSubset(false); }} className="px-3 py-1.5 rounded-xl bg-indigo-600 text-white">Apply selected</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function Th({ children }: {children: React.ReactNode}) { 
  return <th className="text-left p-3 border-b border-gray-200 dark:border-gray-800 font-medium text-gray-700 dark:text-gray-200">{children}</th>; 
}


export function RulePill({ rule, onRemove, onParamChange }: { rule: any, onRemove: ()=>void, onParamChange: (key: string, value: any)=>void }) {
  const def = (typeof RULES_REGISTRY !== 'undefined') ? RULES_REGISTRY.find((r) => r.id === rule.id) : null;
  return (
    <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 dark:bg-indigo-900/30 text-indigo-800 dark:text-indigo-200 border border-indigo-200 dark:border-indigo-800">
      <span className="text-xs font-medium">{def?.name || rule.id}</span>
      {def?.params?.length ? (
        <div className="flex items-center gap-1">
          {def.params.map((p: any) => (
            <label key={p.key} className="text-[10px] text-indigo-900/80 dark:text-indigo-200/80">
              {p.label}:{" "}
              <input
                className="border rounded px-1 py-0.5 text-[10px] w-20 bg-white dark:bg-gray-950 border-indigo-200/60 dark:border-indigo-800/60"
                type={p.type === "number" ? "number" : "text"}
                value={rule.params?.[p.key] ?? ""}
                onChange={(e) => onParamChange?.(p.key, e.target.value)}
                placeholder={p.optional ? "(opt)" : ""}
              />
            </label>
          ))}
        </div>
      ) : null}
      <button
        onClick={onRemove}
        aria-label="Remove rule"
        className="text-xs px-1.5 py-0.5 rounded-md bg-white/50 dark:bg-gray-900/60 hover:bg-red-50 dark:hover:bg-red-900/30 text-indigo-900/60 dark:text-indigo-200/70 border border-indigo-200/60 dark:border-indigo-800/60"
      >×</button>
    </div>
  );
}

export function IssuesTable({ issues, t = (s:string)=>s, compact = false }: {issues: any[], t?: (s:string)=>string, compact?: boolean}) {
  const [q, setQ] = useState("");
  const [col, setCol] = useState("");
  const [rule, setRule] = useState("");

  const filtered = useMemo(() => {
    const Q = q.trim().toLowerCase();
    return (issues || []).filter((i) => {
      if (Q && !String(i.before ?? "").toLowerCase().includes(Q) && !String(i.after ?? "").toLowerCase().includes(Q) && !String(i.message ?? "").toLowerCase().includes(Q)) return false;
      if (col && i.column !== col) return false;
      if (rule && i.ruleId !== rule) return false;
      return true;
    });
  }, [issues, q, col, rule]);

  const uniqueCols = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.column))).sort(), [issues]);
  const uniqueRules = useMemo(() => Array.from(new Set((issues||[]).map(i=>i.ruleId))).sort(), [issues]);

  return (
    <div>
      <div className="flex flex-wrap items-center gap-2 mb-2">
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder={t('searchValue')} className="border rounded-lg px-2 py-1 text-sm bg-white dark:bg-gray-950" />
        <select value={col} onChange={(e) => setCol(e.target.value)} className="border rounded-lg px-2 py-1 text-sm bg-white dark:bg-gray-950">
          <option value="">{t('filterByColumn')}</option>
          {uniqueCols.map((c) => (<option key={c} value={c}>{c}</option>))}
        </select>
        <select value={rule} onChange={(e) => setRule(e.target.value)} className="border rounded-lg px-2 py-1 text-sm bg-white dark:bg-gray-950">
          <option value="">{t('filterByRule')}</option>
          {uniqueRules.map((r) => (<option key={r} value={r}>{r}</option>))}
        </select>
        <span className="text-sm text-gray-500 dark:text-gray-400">{t('showing')} {filtered.length} {t('of')} {(issues||[]).length}</span>
      </div>

      <div className="overflow-auto border rounded-2xl bg-white dark:bg-gray-900 max-h-[50vh]">
        <table className={`min-w-full ${compact ? 'text-xs' : 'text-sm'}`}>
          <thead className="bg-gray-50 dark:bg-gray-800 sticky top-0">
            <tr>
              <Th>Row</Th>
              <Th>{t('column')}</Th>
              <Th>Rule</Th>
              <Th>Issue</Th>
              <Th>Before</Th>
              <Th>Suggested</Th>
            </tr>
          </thead>
          <tbody>
            {filtered.slice(0, 2000).map((i, idx) => (
              <tr key={idx} className={idx % 2 ? 'bg-gray-50/70 dark:bg-gray-900/40' : 'bg-white dark:bg-gray-900'}>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{i.rowIndex}</td>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{i.column}</td>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{i.ruleId}</td>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{i.message}</td>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{String(i.before ?? "")}</td>
                <td className="p-2 border-b border-gray-200 dark:border-gray-800">{String(i.after ?? "")}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="text-xs text-gray-500 dark:text-gray-400 mt-2">Showing up to 2,000 rows for performance. Export for the full report.</div>
    </div>
  );
}

export function Stepper({ steps, step, setStep }: {steps: {id: number, name: string}[], step: number, setStep: (step: number)=>void}) {
  const pct = steps.length > 1 ? ((step - 1) / (steps.length - 1)) * 100 : 0;
  return (
    <div className="px-4 border-t border-gray-200/70 dark:border-gray-800/70">
      <div className="mx-auto max-w-7xl py-2">
        <div className="relative h-2 bg-gray-200 dark:bg-gray-800 rounded-full overflow-hidden">
          <motion.div className="absolute left-0 top-0 h-full bg-gradient-to-r from-indigo-600 to-violet-600" initial={{ width: 0 }} animate={{ width: `${pct}%` }} />
        </div>
        <div className="mt-3 grid" style={{ gridTemplateColumns: `repeat(${steps.length}, minmax(0,1fr))` }}>
          {steps.map((s) => (
            <button
              key={s.id}
              onClick={() => setStep?.(s.id)}
              className={`group flex items-center gap-2 text-xs sm:text-sm ${step === s.id ? 'text-indigo-600 dark:text-indigo-300' : 'text-gray-600 dark:text-gray-300'}`}
              aria-current={step === s.id ? 'step' : undefined}
            >
              <span className={`grid place-items-center h-6 w-6 rounded-full border ${step >= s.id ? 'bg-indigo-600 text-white border-indigo-600' : 'bg-white dark:bg-gray-900 border-gray-300 dark:border-gray-700 text-gray-600'}`}>{s.id}</span>
              <span className="truncate">{s.name}</span>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
