'use client';

import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";

/**
 * Data Cleaner App — Package‑First Mapper UI
 * -----------------------------------------
 * This version reorders the Mapper & Rules toolbar to put **Packages first**
 * and introduces a **package components (rules) checklist** inline, plus a
 * single consolidated **Packages…** button for creating/managing packages.
 * When a package is chosen and applied, the rules are **filled into each
 * selected column** immediately so the table shows exactly what will run.
 *
 * No Firebase/GenKit. Tailwind only.
 */

// ===== Steps =====
const STEPS = [
  { id: 1, name: "Upload" },
  { id: 2, name: "Mapper & Rules" },
  { id: 3, name: "Review Issues" },
  { id: 4, name: "Clean & Export" },
  { id: 5, name: "Manage" },
];

// ===== Data types =====
const DATA_TYPES: string[] = ["string", "number", "integer", "date", "boolean", "email", "url"];

interface RuleParam {
  key: string;
  label: string;
  type: string;
  optional?: boolean;
}

interface RuleDef {
  id: string;
  name: string;
  appliesTo: string[];
  params: RuleParam[];
  isTransform: boolean;
}

interface RuleInstance {
    id: string;
    params: any;
}

interface Package {
    name: string;
    rules: RuleInstance[];
}


// ===== Rule registry =====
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
  { id: "unique", name: "Unique in column", appliesTo: ["string", "number", "integer", "email", "url"], params: [], isTransform: false },
  { id: "regex", name: "Match regex (validate)", appliesTo: DATA_TYPES, params: [
    { key: "pattern", label: "Pattern", type: "string", optional: false },
    { key: "flags", label: "Flags", type: "string", optional: true },
  ], isTransform: false },
];

// ===== Utils =====
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));
const looksLikeEmail = (s: any) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(asString(s).trim());
const looksLikeURL = (s: any) => { try { const u = new URL(asString(s).trim()); return !!u.hostname; } catch { return false; } };
const looksLikeBoolean = (s: any) => ["true","false","yes","no","y","n","1","0"].includes(asString(s).trim().toLowerCase());
const numericish = (s: any) => { if (typeof s === "number") return true; const v = asString(s); if (!v) return false; return !isNaN(Number(v.replace(/,/g, ""))); };
const integerish = (s: any) => { if (!numericish(s)) return false; const n = Number(asString(s).replace(/,/g, "")); return Number.isInteger(n); };
const dateish = (s: any) => { if (s instanceof Date) return true; const str = asString(s).trim(); if (!str) return false; const d = dayjs(str); return d.isValid(); };
const titleCase = (str: any) => asString(str).toLowerCase().replace(/\b([a-z])(\w*)/g, (_: any, a: string, b: string) => a.toUpperCase() + b);

function detectColumnType(values: any[]){ const sample=values.filter((v)=>!isEmpty(v)).slice(0,200); if(!sample.length) return "string"; const t:any={ email:sample.filter(looksLikeEmail).length/sample.length, url:sample.filter(looksLikeURL).length/sample.length, boolean:sample.filter(looksLikeBoolean).length/sample.length, integer:sample.filter(integerish).length/sample.length, number:sample.filter(numericish).length/sample.length, date:sample.filter(dateish).length/sample.length}; if(t.email>0.8) return "email"; if(t.url>0.8) return "url"; if(t.boolean>0.8) return "boolean"; if(t.integer>0.8) return "integer"; if(t.number>0.8) return "number"; if(t.date>0.6) return "date"; return "string"; }

function downloadBlob(content: any, filename: string, contentType: string){ const blob = new Blob([content], {type: contentType}); const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); URL.revokeObjectURL(url); }
function exportAsCSV(rows: any[], filename = 'cleaned.csv'){ const csv = Papa.unparse(rows, {quotes:false}); downloadBlob(csv, filename, 'text/csv;charset=utf-8;'); }
function exportAsXLSX(rows: any[], filename = 'cleaned.xlsx'){ const ws = XLSX.utils.json_to_sheet(rows); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Sheet1'); XLSX.writeFile(wb, filename); }
function importJSON(file: File, onData: (data: any) => void){ const reader = new FileReader(); reader.onload = (e) => { try { const data = JSON.parse(e.target!.result as string); onData(data); } catch { alert('Invalid JSON'); } }; reader.readAsText(file); }

function runRuleOnValue(rule: RuleInstance, value: any, column: string, params: any){ const v0=value; const vStr=asString(value); switch(rule.id){
  case 'required': { if(isEmpty(v0)) return {issue:'Empty required value', after:v0}; return {ok:true, after:v0}; }
  case 'trim': { const after=vStr.trim(); if(after!==v0) return {issue:'Trimmed whitespace', after}; return {ok:true, after}; }
  case 'normalizeWhitespace': { const after=vStr.replace(/\s+/g,' '); if(after!==v0) return {issue:'Normalized inner whitespace', after}; return {ok:true, after}; }
  case 'lowercase': { const after=vStr.toLowerCase(); if(after!==v0) return {issue:'Lowercased', after}; return {ok:true, after}; }
  case 'uppercase': { const after=vStr.toUpperCase(); if(after!==v0) return {issue:'Uppercased', after}; return {ok:true, after}; }
  case 'titlecase': { const after=titleCase(vStr); if(after!==v0) return {issue:'Title-cased', after}; return {ok:true, after}; }
  case 'emailFormat': { if(!isEmpty(v0) && !looksLikeEmail(v0)) return {issue:'Invalid email format', after:v0}; return {ok:true, after:v0}; }
  case 'urlFormat': { if(!isEmpty(v0) && !looksLikeURL(v0)) return {issue:'Invalid URL format', after:v0}; return {ok:true, after:v0}; }
  case 'numericCast': { if(isEmpty(v0)) return {ok:true, after:v0}; const s=vStr.replace(/,/g,''); const n=Number(s); if(Number.isNaN(n)) return {issue:'Cannot cast to number', after:v0}; return {issue:v0!==n?'Casted to number':undefined, after:n}; }
  case 'numberRange': { if(isEmpty(v0)) return {ok:true, after:v0}; const n=typeof v0==='number'? v0 : Number(vStr.replace(/,/g,'')); if(Number.isNaN(n)) return {issue:'Not a number', after:v0}; const {min,max}=params||{}; if(min!==undefined && n<Number(min)) return {issue:`Below min ${min}`, after:v0}; if(max!==undefined && n>Number(max)) return {issue:`Above max ${max}`, after:v0}; return {ok:true, after:v0}; }
  case 'dateParse': { if(isEmpty(v0)) return {ok:true, after:v0}; const d=dayjs(v0); if(!d.isValid()) return {issue:'Unparseable date', after:v0}; const after=d.format('YYYY-MM-DD'); if(after!==v0) return {issue:'Reformatted date', after}; return {ok:true, after}; }
  case 'unique': { return {ok:true, after:v0}; }
  case 'regex': { const {pattern,flags}=params||{}; if(!pattern) return {ok:true, after:v0}; try{ const re=new RegExp(pattern, flags||undefined); if(!isEmpty(v0) && !re.test(asString(v0))) return {issue:`Does not match /${pattern}/${flags||''}`, after:v0}; return {ok:true, after:v0}; } catch { return {issue:'Bad regex pattern', after:v0}; } }
  default: return {ok:true, after:v0}; }
}

function runRulesOnCell(rulesForCol: RuleInstance[], value: any, column: string){ let after=value; const cellIssues: any[]=[]; for(const r of rulesForCol){ const res=runRuleOnValue(r, after, column, r.params); if(res.issue) cellIssues.push({ ruleId:r.id, message:res.issue, before:after, after:res.after }); after=res.after; } return { after, cellIssues }; }
function computeUniqueIssues(data: any[], column: string){ const seen=new Set(); const dups=new Set(); data.forEach((row)=>{ const key=JSON.stringify(row[column]); if(seen.has(key)) dups.add(key); else seen.add(key); }); return { isDup:(v: any)=> dups.has(JSON.stringify(v)) }; }

// ===== LocalStorage =====
const PKG_KEY = 'dataCleaner_rulePackages_v2';
const loadPackages = (): Package[] => { try { return JSON.parse(localStorage.getItem(PKG_KEY)||'[]'); } catch { return []; } };
const savePackages = (pkgs: Package[]) => localStorage.setItem(PKG_KEY, JSON.stringify(pkgs));

// ===== Starter packages =====
const STARTERS: Package[] = [
  { name: 'Common Text Hygiene', rules:[ {id:'trim', params: {}}, {id:'normalizeWhitespace', params: {}}, {id:'titlecase', params: {}} ] },
  { name: 'Email Hygiene', rules:[ {id:'trim', params: {}}, {id:'lowercase', params: {}}, {id:'emailFormat', params: {}}, {id:'unique', params: {}} ] },
  { name: 'Date Standard', rules:[ {id:'trim', params: {}}, {id:'dateParse', params: {}} ] },
  { name: 'Numeric Standard', rules:[ {id:'trim', params: {}}, {id:'numericCast', params: {}}, {id:'numberRange', params:{} } ] },
];

// ===== Main App =====
export default function DataCleaner_PackageFirst(){
  const [step,setStep]=useState(1);
  const [fileMeta,setFileMeta]=useState<any>(null);
  const [rawRows,setRawRows]=useState<any[]>([]);
  const [columns,setColumns]=useState<string[]>([]);
  const [colTypes,setColTypes]=useState<any>({});
  const [rulesByCol,setRulesByCol]=useState<any>({});
  const [issues,setIssues]=useState<any[]>([]);
  const [approved,setApproved]=useState(false);
  const [cleanedRows,setCleanedRows]=useState<any[]>([]);
  const [progress,setProgress]=useState(0);
  const [packages,setPackages]=useState<Package[]>([]);
  const [selection,setSelection]=useState<any>({});

  // Seed starters if storage empty
  useEffect(()=>{
    const loaded = loadPackages();
    if(!loaded || loaded.length===0){
        setPackages(STARTERS);
        savePackages(STARTERS);
    } else {
        setPackages(loaded);
    }
  },[]);

  // Upload/parse
  async function handleFile(file: File | undefined){ if(!file) return; setFileMeta({name:file.name,type:file.type}); const name=file.name.toLowerCase();
    if(name.endsWith('.csv')){ return new Promise((resolve,reject)=>{ Papa.parse(file,{ header:true, skipEmptyLines:true, complete:(result: any)=>{ const rows=result.data.map((r: any)=> ({...r})); setRawRows(rows); const cols=Array.from(new Set(rows.flatMap((r: any)=> Object.keys(r)))); setColumns(cols); const typeMap: any={}; cols.forEach((c: any)=>{ const values=rows.map((r: any)=> r[c]); typeMap[c]=detectColumnType(values); }); setColTypes(typeMap); const rb: any={}; cols.forEach((c: any)=> rb[c]=[]); setRulesByCol(rb); setStep(2); resolve(); }, error:(err: any)=> reject(err) }); }); }
    else if(name.endsWith('.xlsx')||name.endsWith('.xls')){ const buf=await file.arrayBuffer(); const wb=XLSX.read(buf,{type:'array'}); const ws=wb.Sheets[wb.SheetNames[0]]; const rows=XLSX.utils.sheet_to_json(ws,{defval:''}); setRawRows(rows); const cols=Array.from(new Set(rows.flatMap((r: any)=> Object.keys(r)))); setColumns(cols); const typeMap: any={}; cols.forEach((c: any)=>{ const values=rows.map((r: any)=> r[c]); typeMap[c]=detectColumnType(values); }); setColTypes(typeMap); const rb: any={}; cols.forEach((c: any)=> rb[c]=[]); setRulesByCol(rb); setStep(2); }
    else { alert('Unsupported file type. Upload CSV/XLSX'); }
  }

  // Rules CRUD
  function addRule(col: string,ruleId: string){ const rule=RULES_REGISTRY.find((r)=> r.id===ruleId); if(!rule) return; setRulesByCol((prev: any)=> ({ ...prev, [col]: [...(prev[col]||[]), {id:rule.id, params:{}} ] })); }
  function removeRule(col: string,idx: number){ setRulesByCol((prev: any)=> ({ ...prev, [col]: (prev[col]||[]).filter((_: any,i: number)=> i!==idx) })); }
  function updateRuleParams(col: string,idx: number,key: string,value: any){ setRulesByCol((prev: any)=>{ const arr=[...(prev[col]||[])]; arr[idx]={ ...arr[idx], params:{ ...(arr[idx].params||{}), [key]: value } }; return { ...prev, [col]: arr }; }); }

  // Package application helpers
  const selectedCols = useMemo(()=> Object.keys(selection).filter((c)=> selection[c]), [selection]);
  function applyPackageSubsetToSelected(pkg: Package, ruleIds: string[]){ if(!pkg || !ruleIds?.length) return; if(selectedCols.length===0) return alert('Select columns first.'); setRulesByCol((prev: any)=>{ const copy={...prev}; for(const c of selectedCols){ const existing=copy[c]||[]; const merged=[...existing]; pkg.rules.filter((r)=> ruleIds.includes(r.id)).forEach((r)=>{ if(!merged.some((m)=> m.id===r.id && JSON.stringify(m.params||{})===JSON.stringify(r.params||{}))) merged.push({id:r.id, params:{...(r.params||{})}}); }); copy[c]=merged; } return copy; }); }

  // Preview issues
  function previewIssues(){ if(!rawRows.length) return; const newIssues: any[]=[]; rawRows.forEach((row: any,ri: number)=>{ columns.forEach((col)=>{ const rlist=rulesByCol[col]||[]; if(!rlist.length) return; const {cellIssues}=runRulesOnCell(rlist,row[col],col); if(cellIssues.length) cellIssues.forEach((ci)=> newIssues.push({ rowIndex:ri+2, column:col, ruleId:ci.ruleId, message:ci.message, before:ci.before, after:ci.after })); }); }); columns.forEach((col)=>{ const rlist=rulesByCol[col]||[]; if(!rlist.some((r)=> r.id==='unique')) return; const {isDup}=computeUniqueIssues(rawRows,col); rawRows.forEach((row,ri)=>{ if(isDup(row[col])) newIssues.push({ rowIndex:ri+2, column:col, ruleId:'unique', message:'Duplicate value in column', before:row[col], after:row[col] }); }); }); setIssues(newIssues); setApproved(false); setStep(3); }

  // Cleaning (transforms only)
  function cleanData(){ setProgress(5); const transformsByCol: any={}; for(const col of columns){ transformsByCol[col]=(rulesByCol[col]||[]).filter((r: any)=> RULES_REGISTRY.find((d)=> d.id===r.id)?.isTransform); } const out=rawRows.map((row: any)=>{ const newRow={...row}; for(const col of columns){ let v=newRow[col]; for(const r of (transformsByCol[col]||[])){ const res=runRuleOnValue(r,v,col,r.params); v=res.after; } newRow[col]=v; } return newRow; }); setProgress(90); setTimeout(()=>{ setCleanedRows(out); setProgress(100); setStep(4); }, 200); }

  const issueCounts=useMemo(()=>{ const byCol: any={}; issues.forEach((i)=>{ byCol[i.column]=(byCol[i.column]||0)+1; }); return { total: issues.length, byCol }; },[issues]);
  const allColumnsSelected = columns.length > 0 && columns.every((c)=> selection[c]);
  const toggleSelectAll=(val: boolean)=> setSelection(Object.fromEntries(columns.map((c)=> [c,val])));

  // ===== UI =====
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
          <nav className="flex items-center gap-4 text-sm">
            {STEPS.map((s)=> (
              <button key={s.id} onClick={()=> setStep(s.id)} className={`px-3 py-1.5 rounded-xl border ${step===s.id? 'bg-indigo-600 text-white border-indigo-600':'bg-white text-gray-700 border-gray-300 hover:bg-gray-100'}`}>{s.id}. {s.name}</button>
            ))}
          </nav>
        </div>
      </header>

      <main className="mx-auto max-w-7xl px-4 py-6">
        {/* Step 1 */}
        {step===1 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <h2 className="text-lg font-semibold mb-2">1) Upload CSV or Excel</h2>
            <p className="text-sm text-gray-600 mb-4">Local‑only processing in your browser.</p>
            <div className="border-2 border-dashed rounded-2xl p-8 grid place-items-center">
              <input type="file" accept=".csv,.xlsx,.xls" onChange={(e)=> handleFile(e.target.files?.[0])} className="block w-full text-sm text-gray-700 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100" />
            </div>
            {fileMeta && (<div className="mt-4 text-sm text-gray-700">Loaded: <span className="font-medium">{fileMeta.name}</span> — {rawRows.length} rows</div>)}
          </section>
        )}

        {/* Step 2 */}
        {step===2 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-3">
              <h2 className="text-lg font-semibold">2) Mapper & Rule Selection</h2>
              <div className="flex items-center gap-2 flex-wrap">
                <button onClick={()=> toggleSelectAll(!allColumnsSelected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{allColumnsSelected? 'Unselect all':'Select all'}</button>
                <PackagesManageButton packages={packages} setPackages={setPackages} />
                <button onClick={previewIssues} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
              </div>
            </div>

            {/* Package applies FIRST */}
            <PackageApplyBar packages={packages} selectedCols={selectedCols} onApply={(pkg: Package, ruleIds: string[])=> applyPackageSubsetToSelected(pkg, ruleIds)} />

            <div className="mt-4 overflow-auto border rounded-2xl">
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
                  {columns.map((col)=> (
                    <tr key={col} className="odd:bg-white even:bg-gray-50">
                      <td className="p-3 border-b align-top"><input type="checkbox" checked={!!selection[col]} onChange={(e)=> setSelection((s: any)=> ({...s,[col]: e.target.checked}))} /></td>
                      <td className="p-3 border-b align-top font-medium">{col}</td>
                      <td className="p-3 border-b align-top text-gray-600">{colTypes[col]}</td>
                      <td className="p-3 border-b align-top">
                        <select value={colTypes[col]} onChange={(e)=> setColTypes((t: any)=> ({...t,[col]: e.target.value}))} className="border rounded-lg px-2 py-1">
                          {DATA_TYPES.map((t)=> (<option key={t} value={t}>{t}</option>))}
                        </select>
                      </td>
                      <td className="p-3 border-b align-top">
                        <div className="flex flex-wrap gap-2">
                          {(rulesByCol[col]||[]).map((r: any,idx: number)=> (
                            <RulePill key={col+idx} rule={r} onRemove={()=> removeRule(col,idx)} onParamChange={(key,val)=> updateRuleParams(col,idx,key,val)} />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <RuleAdder colType={colTypes[col]} onAdd={(ruleId)=> addRule(col,ruleId)} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-3 text-xs text-gray-500">Selecting a package above will **fill these rule chips** on each selected column so you can see exactly what will run.</div>
          </section>
        )}

        {/* Step 3 */}
        {step===3 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">3) Detected Issues Before Cleaning</h2>
              <div className="flex items-center gap-2">
                <button onClick={()=> setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
                <button onClick={()=> setApproved(true)} className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700">Approve</button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-2xl"><div className="text-sm text-gray-500">Total issues</div><div className="text-2xl font-semibold">{issueCounts.total}</div></div>
              <div className="p-4 border rounded-2xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">Issues by column</div>
                <div className="flex flex-wrap gap-2">{columns.map((c)=> (<span key={c} className="px-2 py-1 rounded-full bg-gray-100 text-xs">{c}: {issueCounts.byCol[c]||0}</span>))}</div>
              </div>
            </div>

            <IssuesTable issues={issues} />

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">We apply transforms (trim/case/parse/cast). Format validations are reported but not auto‑fixed.</div>
              <div className="flex items-center gap-2">
                <button disabled={!approved} onClick={cleanData} className={`px-4 py-2 rounded-2xl font-medium shadow ${approved? 'bg-indigo-600 text-white hover:bg-indigo-700':'bg-gray-200 text-gray-500 cursor-not-allowed'}`}>Start Cleaning</button>
                <button onClick={()=> exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 4 */}
        {step===4 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">4) Cleaned Data & Export</h2>
              <button onClick={()=> setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
            </div>

            <div className="mb-4">
              <div className="h-3 bg-gray-200 rounded-full overflow-hidden"><div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} /></div>
              <div className="text-xs text-gray-500 mt-1">Progress: {progress}%</div>
            </div>

            <div className="flex flex-wrap gap-2 mb-4">
              <button onClick={()=> exportAsCSV(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned CSV</button>
              <button onClick={()=> exportAsXLSX(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned Excel</button>
              <button onClick={()=> exportIssuesCSV(issues)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export Issue Report (CSV)</button>
            </div>

            <div className="overflow-auto border rounded-2xl max-h-[50vh]">
              <table className="min-w-full text-xs">
                <thead className="bg-gray-50 sticky top-0"><tr>{columns.map((c)=> (<th key={c} className="text-left p-2 border-b">{c}</th>))}</tr></thead>
                <tbody>
                  {cleanedRows.slice(0,200).map((row,idx)=> (
                    <tr key={idx} className="odd:bg-white even:bg-gray-50">
                      {columns.map((c)=> (<td key={c} className="p-2 border-b">{String(row[c] ?? "")}</td>))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="text-xs text-gray-500 mt-2">Showing first 200 cleaned rows.</div>
          </section>
        )}

        {/* Step 5 (optional legacy manage kept in consolidated button as well) */}
        {step===5 && (
          <LegacyManage packages={packages} setPackages={setPackages} />
        )}
      </main>
    </div>
  );
}

// ===== Mapper helpers =====
function RuleAdder({ colType, onAdd }: { colType: string, onAdd: (id: string) => void }){ const options=RULES_REGISTRY.filter((r)=> r.appliesTo.includes(colType)); const [value,setValue]=useState(""); return (
  <select value={value} onChange={(e)=>{ const id=e.target.value; if(!id) return; onAdd?.(id); setValue(""); }} className="border rounded-lg px-2 py-1 text-sm min-w-[14rem] bg-white hover:bg-gray-50">
    <option value="">+ Add rule…</option>
    {options.map((o)=> (<option key={o.id} value={o.id}>{o.name}</option>))}
  </select>
); }

function RulePill({ rule, onRemove, onParamChange }: { rule: RuleInstance, onRemove: () => void, onParamChange: (key: string, value: any) => void }){ const def=RULES_REGISTRY.find((r)=> r.id===rule.id); return (
  <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
    <span className="text-xs font-medium">{def?.name || rule.id}</span>
    {def?.params?.length? (
      <div className="flex items-center gap-1">
        {def.params.map((p)=> (
          <label key={p.key} className="text-[10px] text-indigo-900/80">
            {p.label}:{' '}<input className="border rounded px-1 py-0.5 text-[10px] w-20" type={p.type==='number'? 'number':'text'} value={rule.params?.[p.key] ?? ''} onChange={(e)=> onParamChange?.(p.key, e.target.value)} placeholder={p.optional? '(opt)':''} />
          </label>
        ))}
      </div>
    ): null}
    <button onClick={onRemove} className="text-xs text-indigo-900/60 hover:text-red-600">×</button>
  </div>
); }

// ===== New: PackageApplyBar =====
function PackageApplyBar({ packages, selectedCols, onApply }: { packages: Package[], selectedCols: string[], onApply: (pkg: Package, ruleIds: string[]) => void}){
  const [selected, setSelected] = useState("");
  const [open, setOpen] = useState(false);
  const [check, setCheck] = useState(new Set<string>());

  const pkg = packages.find((p)=> p.name===selected);
  useEffect(()=>{ if(pkg){ setCheck(new Set(pkg.rules.map((r)=> r.id))); } else { setCheck(new Set()); } }, [selected, pkg]);

  const toggle = (id: string) => setCheck((prev)=>{ const n=new Set(prev); if(n.has(id)) n.delete(id); else n.add(id); return n; });

  return (
    <div className="border rounded-2xl p-3 bg-indigo-50/40">
      <div className="flex items-center flex-wrap gap-2">
        <label className="text-sm font-medium">Apply package:</label>
        <select value={selected} onChange={(e)=> setSelected(e.target.value)} className="border rounded-lg px-2 py-1 text-sm min-w-[16rem]">
          <option value="">Select package</option>
          {packages.map((p)=> (<option key={p.name} value={p.name}>{p.name}</option>))}
        </select>
        <button disabled={!pkg} onClick={()=> setOpen((v)=> !v)} className={`px-3 py-1.5 rounded-xl border ${pkg? 'bg-white hover:bg-gray-50':'bg-gray-100 text-gray-400 cursor-not-allowed'}`}>View components</button>
        <button disabled={!pkg || selectedCols.length===0} onClick={()=> pkg && onApply(pkg, Array.from(check))} className={`px-4 py-1.5 rounded-xl ${(!pkg||selectedCols.length===0)?'bg-gray-200 text-gray-500':'bg-indigo-600 text-white hover:bg-indigo-700'}`}>Apply to selected columns</button>
        <span className="text-xs text-gray-500">({selectedCols.length} column{selectedCols.length!==1?'s':''} selected)</span>
      </div>

      {open && pkg && (
        <div className="mt-3 bg-white border rounded-2xl p-3 max-h-56 overflow-auto">
          <div className="text-sm font-medium mb-2">Components in “{pkg.name}”</div>
          <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-2">
            {pkg.rules.map((r)=> (
              <label key={r.id} className="flex items-center gap-2 text-sm">
                <input type="checkbox" checked={check.has(r.id)} onChange={()=> toggle(r.id)} />
                <span>{r.id}</span>
              </label>
            ))}
          </div>
          <div className="text-xs text-gray-500 mt-2">Checked items will be applied; you can uncheck to apply only part of the package.</div>
        </div>
      )}
    </div>
  );
}

// ===== New: Single consolidated Packages… button (create/manage)
function PackagesManageButton({ packages, setPackages }: { packages: Package[], setPackages: (pkgs: Package[]) => void }){
  const [open,setOpen]=useState(false);
  const [pkgName,setPkgName]=useState("");

  function savePackagesLS(next: Package[]){ setPackages(next); savePackages(next); }

  return (
    <>
      <button onClick={()=> setOpen(true)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Packages…</button>
      {open && (
        <div className="fixed inset-0 z-40 bg-black/30 grid place-items-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-3xl p-4">
            <div className="flex items-center justify-between mb-3">
              <div className="text-lg font-semibold">Packages</div>
              <button onClick={()=> setOpen(false)} className="px-3 py-1.5 rounded-xl border">Close</button>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              <div className="border rounded-xl p-3">
                <div className="font-medium mb-2">Create / Rename / Delete</div>
                <div className="flex items-center gap-2 mb-2">
                  <input value={pkgName} onChange={(e)=> setPkgName(e.target.value)} placeholder="New package name" className="border rounded-lg px-2 py-1 text-sm" />
                  <button onClick={()=>{ if(!pkgName.trim()) return; const next=[...packages,{name:pkgName.trim(), rules:[]}]; savePackagesLS(next); setPkgName(""); }} className="px-3 py-1.5 rounded-xl border bg-indigo-50 text-indigo-700">Create empty</button>
                </div>
                <ul className="space-y-2 max-h-64 overflow-auto">
                  {packages.map((p,idx)=> (
                    <li key={p.name+idx} className="p-2 border rounded-xl flex items-center gap-2">
                      <input defaultValue={p.name} onBlur={(e)=>{ const nn=e.target.value.trim(); if(nn && nn!==p.name){ const next=packages.map((x)=> x.name===p.name? {...x, name: nn}: x); savePackagesLS(next); } }} className="border rounded px-2 py-1 text-sm flex-1" />
                      <button onClick={()=>{ const next=packages.filter((x)=> x.name!==p.name); savePackagesLS(next); }} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
                    </li>
                  ))}
                </ul>
              </div>

              <div className="border rounded-xl p-3">
                <div className="font-medium mb-2">Import / Export / Restore</div>
                <div className="flex items-center gap-2 mb-2">
                  <button onClick={()=> downloadBlob(JSON.stringify(packages,null,2),'packages.json','application/json')} className="px-3 py-1.5 rounded-xl border">Export JSON</button>
                  <label className="px-3 py-1.5 rounded-xl border cursor-pointer">Import JSON
                    <input type="file" accept="application/json" className="hidden" onChange={(e)=> e.target.files?.[0] && importJSON(e.target.files[0], (data)=>{ if(Array.isArray(data)){ savePackagesLS(data);} else { alert('Invalid package file'); } })} />
                  </label>
                  <button onClick={()=> savePackagesLS(STARTERS)} className="px-3 py-1.5 rounded-xl border bg-indigo-50 text-indigo-700">Restore Starters</button>
                </div>
                <div className="text-xs text-gray-500">Export lets you share presets; restore re-seeds the common starters.</div>
              </div>
            </div>

          </div>
        </div>
      )}
    </>
  );
}

// ===== Legacy manage (optional) =====
function LegacyManage({ packages, setPackages }: { packages: Package[], setPackages: (pkgs: Package[]) => void }){
  return (
    <section className="bg-white rounded-2xl shadow p-6">
      <div className="flex items-center justify-between mb-4">
        <h2 className="text-lg font-semibold">5) Manage Packages (Legacy)</h2>
      </div>
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="border rounded-2xl p-4">
          <div className="font-medium mb-2">Packages</div>
          <ul className="space-y-2 max-h-72 overflow-auto">
            {packages.map((p)=> (
              <li key={p.name} className="p-2 border rounded-xl flex items-center gap-2">
                <span className="text-sm">{p.name}</span>
              </li>
            ))}
          </ul>
        </div>
        <div className="border rounded-2xl p-4 text-sm text-gray-500">
          This page is kept for compatibility; prefer using the **Packages…** button on the Mapper page.
        </div>
      </div>
    </section>
  );
}

// ===== Issues table & exports =====
function IssuesTable({ issues }: { issues: any[] }){ const [q,setQ]=useState(""); const [col,setCol]=useState(""); const [rule,setRule]=useState(""); const filtered=useMemo(()=> (issues||[]).filter((i)=>{ const Q=q.trim().toLowerCase(); if(Q && !String(i.before??"").toLowerCase().includes(Q) && !String(i.after??"").toLowerCase().includes(Q) && !String(i.message??"").toLowerCase().includes(Q)) return false; if(col && i.column!==col) return false; if(rule && i.ruleId!==rule) return false; return true; }),[issues,q,col,rule]); return (
  <div>
    <div className="flex flex-wrap gap-2 mb-2">
      <input value={q} onChange={(e)=> setQ(e.target.value)} placeholder="Search value…" className="border rounded-lg px-2 py-1 text-sm" />
      <input value={col} onChange={(e)=> setCol(e.target.value)} placeholder="Filter by column" className="border rounded-lg px-2 py-1 text-sm" />
      <input value={rule} onChange={(e)=> setRule(e.target.value)} placeholder="Filter by rule id" className="border rounded-lg px-2 py-1 text-sm" />
      <span className="text-sm text-gray-500 self-center">Showing {filtered.length} of {(issues||[]).length}</span>
    </div>
    <div className="overflow-auto border rounded-2xl max-h-[50vh]">
      <table className="min-w-full text-xs">
        <thead className="bg-gray-50 sticky top-0"><tr>
          <th className="text-left p-2 border-b">Row</th>
          <th className="text-left p-2 border-b">Column</th>
          <th className="text-left p-2 border-b">Rule</th>
          <th className="text-left p-2 border-b">Issue</th>
          <th className="text-left p-2 border-b">Before</th>
          <th className="text-left p-2 border-b">Suggested</th>
        </tr></thead>
        <tbody>
          {filtered.slice(0,2000).map((i,idx)=> (
            <tr key={idx} className={idx%2? 'bg-gray-50':'bg-white'}>
              <td className="p-2 border-b">{i.rowIndex}</td>
              <td className="p-2 border-b">{i.column}</td>
              <td className="p-2 border-b">{i.ruleId}</td>
              <td className="p-2 border-b">{i.message}</td>
              <td className="p-2 border-b">{String(i.before??"")}</td>
              <td className="p-2 border-b">{String(i.after??"")}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
    <div className="text-xs text-gray-500 mt-2">Showing up to 2,000 issues. Export for full list.</div>
  </div>
); }

function exportIssuesCSV(issues: any[]){ const rows=(issues||[]).map((i)=> ({ Row:i.rowIndex, Column:i.column, Rule:i.ruleId, Issue:i.message, Before:i.before, Suggested:i.after })); exportAsCSV(rows, 'issues.csv'); }