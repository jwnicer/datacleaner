'use client';
import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";

/**
 * Data Cleaner App (No‑AI)
 * Row Rejection Before Cleaning + Full Export (original order)
 * ------------------------------------------------------------
 * - NEW: In Review Issues (Step 3) you can select one or multiple rows to "Reject".
 *        Rejected rows are **excluded from transformations** and exported as originally uploaded.
 * - Preserves original row order. Exports ALL rows (CSV/XLSX).
 * - Keeps your Mapper & Packages UI and issue preview.
 */

const STEPS = [
  { id: 1, name: "Upload" },
  { id: 2, name: "Mapper & Rules" },
  { id: 3, name: "Review Issues" },
  { id: 4, name: "Clean & Export" },
  { id: 5, name: "Manage" },
];

const DATA_TYPES = ["string","number","integer","date","boolean","email","url"];

const RULES_REGISTRY = [
  { id: "required", name: "Required (non-empty)", appliesTo: DATA_TYPES, params: [], isTransform: false },
  { id: "trim", name: "Trim whitespace", appliesTo: ["string","email","url"], params: [], isTransform: true },
  { id: "normalizeWhitespace", name: "Normalize inner whitespace", appliesTo: ["string"], params: [], isTransform: true },
  { id: "lowercase", name: "Lowercase", appliesTo: ["string","email","url"], params: [], isTransform: true },
  { id: "uppercase", name: "Uppercase", appliesTo: ["string"], params: [], isTransform: true },
  { id: "titlecase", name: "Title Case", appliesTo: ["string"], params: [], isTransform: true },
  { id: "emailFormat", name: "Valid email format", appliesTo: ["string","email"], params: [], isTransform: false },
  { id: "urlFormat", name: "Valid URL format", appliesTo: ["string","url"], params: [], isTransform: false },
  { id: "numericCast", name: "Cast to number", appliesTo: ["string","number","integer"], params: [], isTransform: true },
  { id: "numberRange", name: "Number in range", appliesTo: ["number","integer"], params: [
    { key: "min", label: "Min", type: "number", optional: true },
    { key: "max", label: "Max", type: "number", optional: true },
  ], isTransform: false },
  { id: "dateParse", name: "Parse date → YYYY-MM-DD", appliesTo: ["string","date"], params: [], isTransform: true },
  { id: "unique", name: "Unique in column", appliesTo: ["string","number","integer","email","url"], params: [], isTransform: false },
  { id: "regex", name: "Match regex (validate)", appliesTo: DATA_TYPES, params: [
    { key: "pattern", label: "Pattern", type: "string", optional: false },
    { key: "flags", label: "Flags", type: "string", optional: true },
  ], isTransform: false },
];

// ===== Utilities =====
const isEmpty = (v) => v === null || v === undefined || String(v).trim() === "";
const asString = (v) => (v === null || v === undefined ? "" : String(v));
const looksLikeEmail = (s) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(asString(s).trim());
const looksLikeURL = (s) => { try { const u = new URL(asString(s).trim()); return !!u.hostname; } catch { return false; } };
const looksLikeBoolean = (s) => ["true","false","yes","no","y","n","1","0"].includes(asString(s).trim().toLowerCase());
const numericish = (s) => { if (typeof s === "number") return true; const v = asString(s); if (!v) return false; return !isNaN(Number(v.replace(/,/g, ""))); };
const integerish = (s) => { if (!numericish(s)) return false; const n = Number(asString(s).replace(/,/g, "")); return Number.isInteger(n); };
const dateish = (s) => { if (s instanceof Date) return true; const str = asString(s).trim(); if (!str) return false; const d = dayjs(str); return d.isValid(); };
const titleCase = (str) => asString(str).toLowerCase().replace(/\b([a-z])(\w*)/g, (_, a, b) => a.toUpperCase() + b);

function detectColumnType(values){ const sample=values.filter((v)=>!isEmpty(v)).slice(0,200); if(!sample.length) return "string"; const t={ email:sample.filter(looksLikeEmail).length/sample.length, url:sample.filter(looksLikeURL).length/sample.length, boolean:sample.filter(looksLikeBoolean).length/sample.length, integer:sample.filter(integerish).length/sample.length, number:sample.filter(numericish).length/sample.length, date:sample.filter(dateish).length/sample.length}; if(t.email>0.8) return "email"; if(t.url>0.8) return "url"; if(t.boolean>0.8) return "boolean"; if(t.integer>0.8) return "integer"; if(t.number>0.8) return "number"; if(t.date>0.6) return "date"; return "string"; }

// ===== Downloads =====
function downloadBlob(content, filename, contentType){ const blob=new Blob([content],{type:contentType}); const url=URL.createObjectURL(blob); const a=document.createElement("a"); a.href=url; a.download=filename; a.click(); URL.revokeObjectURL(url); }
function exportAsCSV(rows, filename="cleaned.csv"){ const csv=Papa.unparse(rows,{quotes:false}); downloadBlob(csv,filename,"text/csv;charset=utf-8;"); }
function exportAsXLSX(rows, filename="cleaned.xlsx"){ const ws=XLSX.utils.json_to_sheet(rows); const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Sheet1"); XLSX.writeFile(wb,filename); }

// ===== Rules engine =====
function runRuleOnValue(rule, value, column, params){ const v0=value; const vStr=asString(value); switch(rule.id){
  case 'required': { if(isEmpty(v0)) return {issue:'Empty required value', after:v0}; return {ok:true, after:v0}; }
  case 'trim': { const after=vStr.trim(); return { issue: after!==v0? 'Trimmed whitespace': undefined, after }; }
  case 'normalizeWhitespace': { const after=vStr.replace(/\s+/g,' '); return { issue: after!==v0? 'Normalized inner whitespace': undefined, after }; }
  case 'lowercase': { const after=vStr.toLowerCase(); return { issue: after!==v0? 'Lowercased': undefined, after }; }
  case 'uppercase': { const after=vStr.toUpperCase(); return { issue: after!==v0? 'Uppercased': undefined, after }; }
  case 'titlecase': { const after=titleCase(vStr); return { issue: after!==v0? 'Title-cased': undefined, after }; }
  case 'emailFormat': { if(!isEmpty(v0) && !looksLikeEmail(v0)) return {issue:'Invalid email format', after:v0}; return {ok:true, after:v0}; }
  case 'urlFormat': { if(!isEmpty(v0) && !looksLikeURL(v0)) return {issue:'Invalid URL format', after:v0}; return {ok:true, after:v0}; }
  case 'numericCast': { if(isEmpty(v0)) return {ok:true, after:v0}; const s=vStr.replace(/,/g,''); const n=Number(s); if(Number.isNaN(n)) return {issue:'Cannot cast to number', after:v0}; return { issue: v0!==n? 'Casted to number': undefined, after:n}; }
  case 'numberRange': { if(isEmpty(v0)) return {ok:true, after:v0}; const n=typeof v0==='number'? v0 : Number(vStr.replace(/,/g,'')); if(Number.isNaN(n)) return {issue:'Not a number', after:v0}; const {min,max}=params||{}; if(min!==undefined && n<Number(min)) return {issue:`Below min ${min}`, after:v0}; if(max!==undefined && n>Number(max)) return {issue:`Above max ${max}`, after:v0}; return {ok:true, after:v0}; }
  case 'dateParse': { if(isEmpty(v0)) return {ok:true, after:v0}; const d=dayjs(v0); if(!d.isValid()) return {issue:'Unparseable date', after:v0}; const after=d.format('YYYY-MM-DD'); return { issue: after!==v0? 'Reformatted date': undefined, after }; }
  case 'unique': { return {ok:true, after:v0}; }
  case 'regex': { const {pattern,flags}=params||{}; if(!pattern) return {ok:true, after:v0}; try{ const re=new RegExp(pattern,flags||undefined); if(!isEmpty(v0) && !re.test(asString(v0))) return {issue:`Does not match /${pattern}/${flags||''}`, after:v0}; return {ok:true, after:v0}; }catch{ return {issue:'Bad regex pattern', after:v0}; }}
  default: return {ok:true, after:v0}; }
}

function runRulesOnCell(rulesForCol, value, column){ let after=value; const cellIssues=[]; for(const r of rulesForCol){ const res=runRuleOnValue(r,after,column,r.params); if(res.issue) cellIssues.push({ruleId:r.id, message:res.issue, before:after, after:res.after}); after=res.after; } return { after, cellIssues }; }
function computeUniqueIssues(data,column){ const seen=new Set(); const dups=new Set(); data.forEach((row)=>{ const key=JSON.stringify(row[column]); if(seen.has(key)) dups.add(key); else seen.add(key); }); return { isDup:(v)=> dups.has(JSON.stringify(v)) }; }

// ===== Local storage (packages + rule visibility) =====
const PKG_KEY = "dataCleaner_rulePackages_v1";
const loadPackages = () => { try { return JSON.parse(localStorage.getItem(PKG_KEY) || "[]"); } catch { return []; } };
const savePackages = (pkgs) => localStorage.setItem(PKG_KEY, JSON.stringify(pkgs));
const HIDDEN_RULES_KEY = "dataCleaner_hiddenRules_v1";
const loadHiddenRuleIds = () => { try { return JSON.parse(localStorage.getItem(HIDDEN_RULES_KEY) || "[]"); } catch { return []; } };
const saveHiddenRuleIds = (ids) => localStorage.setItem(HIDDEN_RULES_KEY, JSON.stringify(ids));

export default function DataCleanerApp_RowReject(){
  const [step,setStep]=useState(1);
  const [fileMeta,setFileMeta]=useState(null);
  const [rawRows,setRawRows]=useState([]);
  const [columns,setColumns]=useState([]);
  const [colTypes,setColTypes]=useState({});
  const [rulesByCol,setRulesByCol]=useState({});
  const [selection,setSelection]=useState({});
  const [packages,setPackages]=useState([]);
  const [hiddenRuleIds,setHiddenRuleIds]=useState([]);

  const [issues,setIssues]=useState([]);
  const [approved,setApproved]=useState(false);
  const [progress,setProgress]=useState(0);

  // NEW: row rejection + outputs
  const [rejectedRows,setRejectedRows]=useState(new Set()); // stores 0-based row indices
  const [cleanedRows,setCleanedRows]=useState([]);
  const [changedOnlyRows,setChangedOnlyRows]=useState([]);
  const [changedStats,setChangedStats]=useState({rows:0,cells:0});

  useEffect(()=> {
    setPackages(loadPackages());
    setHiddenRuleIds(loadHiddenRuleIds());
    if(!packages || packages.length===0){ const starters=[
    { name: "Common Text Hygiene", rules:[{id:'trim'},{id:'normalizeWhitespace'},{id:'titlecase'}]},
    { name: "Email Hygiene", rules:[{id:'trim'},{id:'lowercase'},{id:'emailFormat'},{id:'unique'}]},
    { name: "Date Standard", rules:[{id:'trim'},{id:'dateParse'}]},
    { name: "Numeric Standard", rules:[{id:'trim'},{id:'numericCast'},{id:'numberRange', params:{}}]},
  ]; setPackages(starters); savePackages(starters); } },[]);

  // ===== Upload & parse =====
  async function handleFile(file){ if(!file) return; setFileMeta({name:file.name,type:file.type}); const name=file.name.toLowerCase();
    if(name.endsWith('.csv')){ return new Promise((resolve,reject)=>{ Papa.parse(file,{ header:true, skipEmptyLines:true, complete:(result)=>{ const rows=result.data.map((r)=>({...r})); setRawRows(rows); const cols=Array.from(new Set(rows.flatMap((r)=> Object.keys(r)))); setColumns(cols); const typeMap={}; cols.forEach((c)=>{ const values=rows.map((r)=> r[c]); typeMap[c]=detectColumnType(values); }); setColTypes(typeMap); const rb={}; cols.forEach((c)=> rb[c]=[]); setRulesByCol(rb); setStep(2); resolve(); }, error:(err)=> reject(err) }); }); }
    else if(name.endsWith('.xlsx')||name.endsWith('.xls')){ const buf=await file.arrayBuffer(); const wb=XLSX.read(buf,{type:'array'}); const ws=wb.Sheets[wb.SheetNames[0]]; const rows=XLSX.utils.sheet_to_json(ws,{defval:''}); setRawRows(rows); const cols=Array.from(new Set(rows.flatMap((r)=> Object.keys(r)))); setColumns(cols); const typeMap={}; cols.forEach((c)=>{ const values=rows.map((r)=> r[c]); typeMap[c]=detectColumnType(values); }); setColTypes(typeMap); const rb={}; cols.forEach((c)=> rb[c]=[]); setRulesByCol(rb); setStep(2); }
    else { alert('Unsupported file type. Upload CSV/XLSX'); }
  }

  // ===== Rules CRUD =====
  function addRule(col,ruleId){ const rule=RULES_REGISTRY.find((r)=> r.id===ruleId); if(!rule) return; setRulesByCol((prev)=> ({ ...prev, [col]: [...(prev[col]||[]), {id:rule.id, params:{}} ] })); }
  function removeRule(col,idx){ setRulesByCol((prev)=> ({ ...prev, [col]: (prev[col]||[]).filter((_,i)=> i!==idx) })); }
  function updateRuleParams(col,idx,key,value){ setRulesByCol((prev)=>{ const arr=[...(prev[col]||[])]; arr[idx]={ ...arr[idx], params:{ ...(arr[idx].params||{}), [key]: value } }; return { ...prev, [col]: arr }; }); }

  // ===== Packages =====
  function createPackageFromSelected(name){ const colsSelected=Object.keys(selection).filter((c)=> selection[c]); if(colsSelected.length===0) return alert('Select columns first.'); const allRules=[]; colsSelected.forEach((c)=> (rulesByCol[c]||[]).forEach((r)=> allRules.push({id:r.id, params:r.params||{}}))); const unique=[]; const seen=new Set(); allRules.forEach((r)=>{ const key=r.id+"::"+JSON.stringify(r.params||{}); if(!seen.has(key)){ seen.add(key); unique.push(r);} }); const newPkgs=[...packages,{name, rules:unique}]; setPackages(newPkgs); savePackages(newPkgs); }
  function applyPackageToSelected(name){ const pkg=packages.find((p)=> p.name===name); if(!pkg) return; const colsSelected=Object.keys(selection).filter((c)=> selection[c]); if(colsSelected.length===0) return alert('Select columns first.'); setRulesByCol((prev)=>{ const copy={...prev}; for(const c of colsSelected){ const existing=copy[c]||[]; const merged=[...existing]; pkg.rules.forEach((r)=>{ if(!merged.some((m)=> m.id===r.id && JSON.stringify(m.params||{})===JSON.stringify(r.params||{}))){ merged.push({id:r.id, params:{...(r.params||{})}});} }); copy[c]=merged; } return copy; }); }
  function applyPackageSubsetToSelected(name, ruleIds){ const pkg=packages.find((p)=> p.name===name); if(!pkg) return; const subset=pkg.rules.filter((r)=> ruleIds.includes(r.id)); const colsSelected=Object.keys(selection).filter((c)=> selection[c]); if(colsSelected.length===0) return alert('Select columns first.'); setRulesByCol((prev)=>{ const copy={...prev}; for(const c of colsSelected){ const existing=copy[c]||[]; const merged=[...existing]; subset.forEach((r)=>{ if(!merged.some((m)=> m.id===r.id && JSON.stringify(m.params||{})===JSON.stringify(r.params||{}))){ merged.push({id:r.id, params:{...(r.params||{})}});} }); copy[c]=merged; } return copy; }); }
  function deletePackage(name){ const next=packages.filter((p)=> p.name!==name); setPackages(next); savePackages(next); }

  // ===== Issues preview =====
  function previewIssues(){ if(!rawRows.length) return; const newIssues=[]; rawRows.forEach((row,ri)=>{ columns.forEach((col)=>{ const rlist=rulesByCol[col]||[]; if(!rlist.length) return; const {cellIssues}=runRulesOnCell(rlist,row[col],col); if(cellIssues.length) cellIssues.forEach((ci)=> newIssues.push({ rowIndex: ri+2, column: col, ruleId: ci.ruleId, message: ci.message, before: ci.before, after: ci.after })); }); }); columns.forEach((col)=>{ const rlist=rulesByCol[col]||[]; if(!rlist.some((r)=> r.id==='unique')) return; const {isDup}=computeUniqueIssues(rawRows,col); rawRows.forEach((row,ri)=>{ if(isDup(row[col])) newIssues.push({ rowIndex: ri+2, column: col, ruleId:'unique', message:'Duplicate value in column', before: row[col], after: row[col] }); }); }); setIssues(newIssues); setApproved(false); setRejectedRows(new Set()); setStep(3); }

  // ===== Row rejection helpers =====
  const uniqueIssueRowIndices2 = useMemo(()=> Array.from(new Set(issues.map(i=> i.rowIndex))).sort((a,b)=> a-b), [issues]);
  function toggleRejectRow(rowIndex2){ const idx=rowIndex2-2; setRejectedRows(prev=>{ const next=new Set(prev); if(next.has(idx)) next.delete(idx); else next.add(idx); return next; }); }
  function rejectAllIssueRows(){ const all = new Set(uniqueIssueRowIndices2.map(r2=> r2-2)); setRejectedRows(all); }
  function clearRejectedRows(){ setRejectedRows(new Set()); }

  // ===== CLEAN (ALL rows, preserve order; skip rejected) =====
  function cleanData(){ setProgress(5); const transforms={}; for(const col of columns){ transforms[col]=(rulesByCol[col]||[]).filter((r)=> RULES_REGISTRY.find((d)=> d.id===r.id)?.isTransform); }
    const full=[]; const changedOnly=[]; let rChanged=0, cChanged=0;
    for(let ri=0; ri<rawRows.length; ri++){
      const src=rawRows[ri];
      if(rejectedRows.has(ri)){ // keep original row untouched
        full.push({...src});
        continue;
      }
      const dst={...src}; let any=false;
      for(const col of columns){ let v=dst[col]; for(const r of (transforms[col]||[])){ const res=runRuleOnValue(r,v,col,r.params); if(res.after!==v){ any=true; cChanged++; } v=res.after; } dst[col]=v; }
      full.push(dst); if(any){ rChanged++; changedOnly.push(dst); }
    }
    setProgress(85); setCleanedRows(full); setChangedOnlyRows(changedOnly); setChangedStats({rows:rChanged,cells:cChanged}); setTimeout(()=>{ setProgress(100); setStep(4); },120); }

  // ===== Derived issue counts =====
  const issueCounts=useMemo(()=>{ const byCol={}; issues.forEach((i)=>{ byCol[i.column]=(byCol[i.column]||0)+1; }); return { total: issues.length, byCol }; },[issues]);

  const allColumnsSelected = columns.length > 0 && columns.every((c)=> selection[c]);
  const toggleSelectAll = (val) => setSelection(Object.fromEntries(columns.map((c)=> [c,val])));

  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900">
      <header className="sticky top-0 z-20 bg-white/80 backdrop-blur border-b border-gray-200">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-indigo-600 text-white grid place-items-center font-bold">DC</div>
            <div>
              <h1 className="text-xl font-semibold">Data Cleaner — Row Rejection</h1>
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
            <div className="border-2 border-dashed rounded-xl p-8 grid place-items-center">
              <input type="file" accept=".csv,.xlsx,.xls" onChange={(e)=> handleFile(e.target.files?.[0])} className="block w-full text-sm text-gray-700 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100" />
            </div>
            {fileMeta && (<div className="mt-4 text-sm text-gray-700">Loaded: <span className="font-medium">{fileMeta.name}</span> — {rawRows.length} rows</div>)}
          </section>
        )}

        {/* Step 2 */}
        {step===2 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">2) Mapper & Rule Selection</h2>
              <div className="flex items-center gap-2">
                <button onClick={()=> toggleSelectAll(!allColumnsSelected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">{allColumnsSelected? 'Unselect all':'Select all'}</button>
                <PackageControls
                  packages={packages}
                  onCreate={(name)=> createPackageFromSelected(name)}
                  onApply={(name)=> applyPackageToSelected(name)}
                  onApplySubset={(name,ids)=> applyPackageSubsetToSelected(name,ids)}
                  onDelete={(name)=> deletePackage(name)}
                  onManage={()=> setStep(5)}
                />
                <button onClick={()=> previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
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
                  {columns.map((col)=> (
                    <tr key={col} className="odd:bg-white even:bg-gray-50">
                      <td className="p-3 border-b align-top"><input type="checkbox" checked={!!selection[col]} onChange={(e)=> setSelection((s)=> ({...s, [col]: e.target.checked}))} /></td>
                      <td className="p-3 border-b align-top font-medium">{col}</td>
                      <td className="p-3 border-b align-top text-gray-600">{colTypes[col]}</td>
                      <td className="p-3 border-b align-top">
                        <select value={colTypes[col]} onChange={(e)=> setColTypes((t)=> ({...t, [col]: e.target.value}))} className="border rounded-lg px-2 py-1">
                          {DATA_TYPES.map((t)=> (<option key={t} value={t}>{t}</option>))}
                        </select>
                      </td>
                      <td className="p-3 border-b align-top">
                        <div className="flex flex-wrap gap-2">
                          {(rulesByCol[col]||[]).map((r,idx)=> (
                            <RulePill key={col+idx} rule={r} onRemove={()=> removeRule(col,idx)} onParamChange={(key,val)=> updateRuleParams(col,idx,key,val)} />
                          ))}
                        </div>
                      </td>
                      <td className="p-3 border-b align-top whitespace-nowrap">
                        <RuleAdder colType={colTypes[col]} hiddenRuleIds={hiddenRuleIds} onAdd={(id)=> addRule(col,id)} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Tip: Build a package from selected columns, then apply it elsewhere.</div>
              <div className="flex items-center gap-2">
                <button onClick={()=> setStep(1)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back</button>
                <button onClick={()=> previewIssues()} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Preview Detected Issues</button>
              </div>
            </div>
          </section>
        )}

        {/* Step 3 */}
        {step===3 && (
          <section className="bg-white rounded-2xl shadow p-6">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-lg font-semibold">3) Detected Issues Before Cleaning</h2>
              <div className="flex items-center gap-2">
                <div className="px-2 py-1 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs">Rejected rows: {rejectedRows.size}</div>
                <button onClick={rejectAllIssueRows} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Reject all rows with issues</button>
                <button onClick={clearRejectedRows} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Clear rejections</button>
                <button onClick={()=> setStep(2)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Back to Mapper</button>
                <button onClick={()=> setApproved(true)} className="px-4 py-2 rounded-2xl bg-green-600 text-white font-medium shadow hover:bg-green-700">Approve</button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div className="p-4 border rounded-xl"><div className="text-sm text-gray-500">Total issues</div><div className="text-2xl font-semibold">{issueCounts.total}</div></div>
              <div className="p-4 border rounded-xl col-span-2">
                <div className="text-sm text-gray-500 mb-2">Issues by column</div>
                <div className="flex flex-wrap gap-2">{columns.map((c)=> (<span key={c} className="px-2 py-1 rounded-full bg-gray-100 text-xs">{c}: {issueCounts.byCol[c]||0}</span>))}</div>
              </div>
            </div>

            <IssuesTable
              issues={issues}
              rejectedRows={rejectedRows}
              onToggleRow={toggleRejectRow}
            />

            <div className="mt-4 flex items-center justify-between">
              <div className="text-xs text-gray-500">Only transform rules change data; validations are reported. Rejected rows will be exported untouched.</div>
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

            {rejectedRows.size>0 && (
              <div className="mb-3 px-3 py-2 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-sm">
                Note: <b>{rejectedRows.size}</b> row(s) were rejected and exported unchanged.
              </div>
            )}

            <div className="grid grid-cols-1 md:grid-cols-3 gap-3 mb-4">
              <div className="p-3 border rounded-2xl text-sm"><div className="text-gray-500">Rows (total)</div><div className="text-xl font-semibold">{cleanedRows.length}</div></div>
              <div className="p-3 border rounded-2xl text-sm"><div className="text-gray-500">Rows changed</div><div className="text-xl font-semibold">{changedStats.rows}</div></div>
              <div className="p-3 border rounded-2xl text-sm"><div className="text-gray-500">Cells changed</div><div className="text-xl font-semibold">{changedStats.cells}</div></div>
            </div>

            <div className="mb-3">
              <div className="h-3 bg-gray-200 rounded-full overflow-hidden"><div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} /></div>
              <div className="text-xs text-gray-500 mt-1">Progress: {progress}%</div>
            </div>

            <div className="flex flex-wrap gap-2 mb-4">
              <button onClick={()=> exportAsCSV(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned CSV (ALL rows)</button>
              <button onClick={()=> exportAsXLSX(cleanedRows)} className="px-4 py-2 rounded-2xl bg-indigo-600 text-white font-medium shadow hover:bg-indigo-700">Export Cleaned Excel (ALL rows)</button>
              <button onClick={()=> exportAsCSV(changedOnlyRows,'changed_rows.csv')} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Export CHANGED rows (CSV)</button>
            </div>

            <div className="overflow-auto border rounded-xl max-h-[50vh]">
              <table className="min-w-full text-xs">
                <thead className="bg-gray-50 sticky top-0"><tr>{columns.map((c)=> (<th key={c} className="text-left p-2 border-b">{c}</th>))}</tr></thead>
                <tbody>
                  {cleanedRows.slice(0,200).map((row,idx)=> (
                    <tr key={idx} className={idx%2? 'bg-gray-50':'bg-white'}>
                      {columns.map((c)=> (<td key={c} className="p-2 border-b">{String(row[c] ?? "")}</td>))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="text-xs text-gray-500 mt-2">Preview shows first 200 cleaned rows. Exports include ALL rows, in the original order.</div>
          </section>
        )}

        {/* Step 5 */}
        {step===5 && (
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
                    <input type="file" accept="application/json" className="hidden" onChange={(e)=> e.target.files?.[0] && importJSON(e.target.files[0], (data)=>{ if(Array.isArray(data)){ setPackages(data); savePackages(data);} else { alert('Invalid package file'); }})} />
                  </label>
                </div>
                <ul className="space-y-2 max-h-72 overflow-auto">
                  {packages.map((p)=> (
                    <li key={p.name} className="p-2 border rounded-xl flex items-center gap-2">
                      <input defaultValue={p.name} onBlur={(e)=>{ const nn=e.target.value.trim(); if(nn && nn!==p.name){ const next=packages.map((x)=> x.name===p.name? {...x, name: nn}: x); setPackages(next); savePackages(next);} }} className="border rounded px-2 py-1 text-sm flex-1" />
                      <button onClick={()=>{ const next=packages.filter((x)=> x.name!==p.name); setPackages(next); savePackages(next); }} className="px-2 py-1 text-xs rounded-lg border text-red-600">Delete</button>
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
                      <input type="checkbox" checked={!hiddenRuleIds.includes(r.id)} onChange={(e)=>{ const next=e.target.checked? hiddenRuleIds.filter((id)=> id!==r.id): [...new Set([...hiddenRuleIds, r.id])]; setHiddenRuleIds(next); saveHiddenRuleIds(next); }} />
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

function RuleAdder({ colType, hiddenRuleIds=[], onAdd }){ const options=RULES_REGISTRY.filter((r)=> r.appliesTo.includes(colType) && !hiddenRuleIds.includes(r.id)); const [open,setOpen]=useState(false); const [search,setSearch]=useState(""); const filtered=options.filter((o)=> o.name.toLowerCase().includes(search.toLowerCase())); return (
  <div className="relative inline-block">
    <button onClick={()=> setOpen((v)=> !v)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">+ Add rule</button>
    {open && (
      <div className="absolute right-0 mt-2 w-72 bg-white border rounded-xl shadow-lg z-10 p-2">
        <input value={search} onChange={(e)=> setSearch(e.target.value)} placeholder="Search rules..." className="w-full border rounded-lg px-2 py-1 text-sm mb-2" />
        <div className="max-h-64 overflow-auto">
          {filtered.map((o)=> (<button key={o.id} onClick={()=> { onAdd(o.id); setOpen(false); }} className="w-full text-left px-2 py-1.5 rounded-lg hover:bg-gray-100">{o.name}</button>))}
          {filtered.length===0 && (<div className="text-xs text-gray-500 px-2 py-1">No rules for '{colType}'</div>)}
        </div>
      </div>
    )}
  </div>
); }

function RulePill({ rule, onRemove, onParamChange }){ const def=RULES_REGISTRY.find((r)=> r.id===rule.id); return (
  <div className="flex items-center gap-2 px-2 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
    <span className="text-xs font-medium">{def?.name || rule.id}</span>
    {def?.params?.length? (
      <div className="flex items-center gap-1">
        {def.params.map((p)=> (
          <label key={p.key} className="text-[10px] text-indigo-900/80">
            {p.label}:{' '}
            <input className="border rounded px-1 py-0.5 text-[10px] w-20" type={p.type==='number'? 'number':'text'} value={rule.params?.[p.key] ?? ''} onChange={(e)=> onParamChange?.(p.key, e.target.value)} placeholder={p.optional? '(opt)':''} />
          </label>
        ))}
      </div>
    ): null}
    <button onClick={onRemove} className="text-xs text-indigo-900/60 hover:text-red-600">×</button>
  </div>
); }

function PackageControls({ packages, onCreate, onApply, onApplySubset, onDelete, onManage }){
  const [pkgName,setPkgName]=useState("");
  const [selected,setSelected]=useState("");
  const [showSubset,setShowSubset]=useState(false);
  const pkg = packages.find((p)=> p.name===selected);
  const [subset,setSubset]=useState(new Set());
  useEffect(()=>{ if(pkg) setSubset(new Set(pkg.rules.map((r)=> r.id))); },[selected]);
  const toggleSubset=(id)=> setSubset((prev)=>{ const next=new Set(prev); if(next.has(id)) next.delete(id); else next.add(id); return next; });

  return (
    <div className="flex items-center gap-2">
      <input value={pkgName} onChange={(e)=> setPkgName(e.target.value)} placeholder="New package name" className="border rounded-lg px-2 py-1 text-sm" />
      <button onClick={()=> { if(pkgName.trim()){ onCreate(pkgName.trim()); setPkgName(""); } }} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Save as Package</button>

      <select value={selected} onChange={(e)=> setSelected(e.target.value)} className="border rounded-lg px-2 py-1 text-sm">
        <option value="">Select package</option>
        {packages.map((p)=> (<option key={p.name} value={p.name}>{p.name}</option>))}
      </select>
      <button onClick={()=> selected && onApply(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply</button>
      <button onClick={()=> selected && setShowSubset(true)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Apply some…</button>
      <button onClick={()=> selected && onDelete(selected)} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50 text-red-600">Delete</button>
      {onManage && <button onClick={onManage} className="px-3 py-1.5 rounded-xl border bg-white hover:bg-gray-50">Manage</button>}

      {showSubset && pkg && (
        <div className="fixed inset-0 z-30 bg-black/30 grid place-items-center p-4">
          <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg p-4">
            <div className="flex items-center justify-between mb-2">
              <div className="font-semibold">Apply some rules from: {pkg.name}</div>
              <button onClick={()=> setShowSubset(false)} className="px-2 py-1 rounded-lg border">Close</button>
            </div>
            <div className="max-h-80 overflow-auto space-y-1">
              {pkg.rules.map((r)=> (
                <label key={r.id} className="flex items-center gap-2 text-sm">
                  <input type="checkbox" checked={subset.has(r.id)} onChange={()=> toggleSubset(r.id)} />
                  <span className="font-medium">{r.id}</span>
                </label>
              ))}
            </div>
            <div className="mt-3 flex items-center justify-end gap-2">
              <button onClick={()=> { onApplySubset && onApplySubset(pkg.name, Array.from(subset)); setShowSubset(false); }} className="px-3 py-1.5 rounded-xl bg-indigo-600 text-white">Apply selected</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function IssuesTable({ issues, rejectedRows, onToggleRow }){
  const [q,setQ]=useState("");
  const [col,setCol]=useState("");
  const [rule,setRule]=useState("");
  const filtered=useMemo(()=> (issues||[]).filter((i)=>{ const Q=q.trim().toLowerCase(); if(Q && !String(i.before??"").toLowerCase().includes(Q) && !String(i.after??"").toLowerCase().includes(Q) && !String(i.message??"").toLowerCase().includes(Q)) return false; if(col && i.column!==col) return false; if(rule && i.ruleId!==rule) return false; return true; }),[issues,q,col,rule]);

  return (
    <div>
      <div className="flex flex-wrap gap-2 mb-2">
        <input value={q} onChange={(e)=> setQ(e.target.value)} placeholder="Search value…" className="border rounded-lg px-2 py-1 text-sm" />
        <input value={col} onChange={(e)=> setCol(e.target.value)} placeholder="Filter by column" className="border rounded-lg px-2 py-1 text-sm" />
        <input value={rule} onChange={(e)=> setRule(e.target.value)} placeholder="Filter by rule id" className="border rounded-lg px-2 py-1 text-sm" />
        <span className="text-sm text-gray-500 self-center">Showing {filtered.length} of {(issues||[]).length}</span>
      </div>
      <div className="overflow-auto border rounded-xl max-h-[50vh]">
        <table className="min-w-full text-xs">
          <thead className="bg-gray-50 sticky top-0"><tr>
            <th className="text-left p-2 border-b">Reject</th>
            <th className="text-left p-2 border-b">Row</th>
            <th className="text-left p-2 border-b">Column</th>
            <th className="text-left p-2 border-b">Rule</th>
            <th className="text-left p-2 border-b">Issue</th>
            <th className="text-left p-2 border-b">Before</th>
            <th className="text-left p-2 border-b">Suggested</th>
          </tr></thead>
          <tbody>
            {filtered.slice(0,2000).map((i,idx)=> { const zeroIdx=i.rowIndex-2; const rejected=rejectedRows?.has?.(zeroIdx); return (
              <tr key={idx} className={`${idx%2? 'bg-gray-50':'bg-white'} ${rejected? 'opacity-70':''}`}>
                <td className="p-2 border-b align-middle">
                  <input type="checkbox" checked={!!rejected} onChange={()=> onToggleRow?.(i.rowIndex)} />
                </td>
                <td className="p-2 border-b">{i.rowIndex}</td>
                <td className="p-2 border-b">{i.column}</td>
                <td className="p-2 border-b">{i.ruleId}</td>
                <td className="p-2 border-b">{i.message}</td>
                <td className="p-2 border-b">{String(i.before??"")}</td>
                <td className="p-2 border-b">{String(i.after??"")}</td>
              </tr>
            ); })}
          </tbody>
        </table>
      </div>
      <div className="text-xs text-gray-500 mt-2">Tip: Check a row to reject it from cleaning. You can approve overall and then start cleaning; rejected rows export unchanged.</div>
    </div>
  );
}

function exportIssuesCSV(issues){ const rows=(issues||[]).map((i)=> ({ Row:i.rowIndex, Column:i.column, Rule:i.ruleId, Issue:i.message, Before:i.before, Suggested:i.after })); const csv=Papa.unparse(rows,{quotes:false}); downloadBlob(csv,'issues.csv','text/csv;charset=utf-8;'); }

function importJSON(file, onData){ const reader=new FileReader(); reader.onload=(e)=>{ try{ const data=JSON.parse(e.target.result); onData(data);} catch{ alert('Invalid JSON'); } }; reader.readAsText(file); }