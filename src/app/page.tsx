
"use client";

import React, { useEffect, useMemo, useState } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import dayjs from "dayjs";
import { motion, AnimatePresence } from "framer-motion";
import { UploadCloud, Settings, ShieldCheck, FileSpreadsheet, Sun, Moon, Languages } from "lucide-react";


/**
 * Revised UI – Batch 2 (Parsing & Inference)
 * -------------------------------------------------------------
 * This batch wires up:
 *  - CSV/XLS/XLSX parsing (client-side)
 *  - Column detection & type inference
 *  - Type override controls
 *  - Preview table & dataset summary
 *  - Modern stepper + i18n + theme toggle, ready for next batches
 */

// ================= i18n strings =================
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

    mapperHeader: "2) Mapper & Type Inference",
    datasetSummary: "Dataset summary",
    rows: "rows",
    columns: "columns",
    column: "Column",
    inferredType: "Inferred Type",
    override: "Override",
    previewFirst: "Preview: first 30 rows",
    back: "Back",
    continue: "Continue",

    lang: "Language",
    theme: "Theme",
    system: "System",
    light: "Light",
    dark: "Dark",
  },
  es: {
    title: "Limpiador de Datos (Sin IA)",
    subtitle: "Subir → Mapear → Revisar → Limpiar → Exportar",
    step1: "Subir",
    step2: "Mapeador y Reglas",
    step3: "Revisar Problemas",
    step4: "Limpiar y Exportar",
    step5: "Gestionar",

    uploadHeader: "1) Subir CSV o Excel",
    uploadSub: "Tus datos permanecen en tu dispositivo. Procesado en el navegador.",

    mapperHeader: "2) Mapeador e Inferencia de Tipo",
    datasetSummary: "Resumen del conjunto de datos",
    rows: "filas",
    columns: "columnas",
    column: "Columna",
    inferredType: "Tipo inferido",
    override: "Anular",
    previewFirst: "Vista previa: primeras 30 filas",
    back: "Volver",
    continue: "Continuar",

    lang: "Idioma",
    theme: "Tema",
    system: "Sistema",
    light: "Claro",
    dark: "Oscuro",
  },
  fil: {
    title: "Data Cleaner (Walang AI)",
    subtitle: "Upload → Map → Review → Clean → Export",
    step1: "Upload",
    step2: "Mapper at Rules",
    step3: "Suriin ang Issues",
    step4: "Clean at Export",
    step5: "Manage",

    uploadHeader: "1) Mag‑upload ng CSV o Excel",
    uploadSub: "Sa device mo lang ang data. Sa browser lang pino‑proseso.",

    mapperHeader: "2) Mapper at Type Inference",
    datasetSummary: "Buod ng dataset",
    rows: "rows",
    columns: "columns",
    column: "Column",
    inferredType: "Inferred Type",
    override: "Override",
    previewFirst: "Preview: unang 30 rows",
    back: "Bumalik",
    continue: "Magpatuloy",

    lang: "Wika",
    theme: "Tema",
    system: "System",
    light: "Light",
    dark: "Dark",
  },
  da: {
    title: "Datarenser (Ingen AI)",
    subtitle: "Upload → Kortlæg → Gennemse → Rens → Eksporter",
    step1: "Upload",
    step2: "Kortlægger & Regler",
    step3: "Gennemse Problemer",
    step4: "Rens & Eksporter",
    step5: "Administrer",

    uploadHeader: "1) Upload CSV eller Excel",
    uploadSub: "Dine data forbliver på din enhed. Behandles lokalt i browseren.",

    mapperHeader: "2) Kortlægger & Typeinferens",
    datasetSummary: "Datasæt oversigt",
    rows: "rækker",
    columns: "kolonner",
    column: "Kolonne",
    inferredType: "Infereret Type",
    override: "Tilsidesæt",
    previewFirst: "Forhåndsvisning: første 30 rækker",
    back: "Tilbage",
    continue: "Fortsæt",

    lang: "Sprog",
    theme: "Tema",
    system: "System",
    light: "Lys",
    dark: "Mørk",
  },
};

// ================= Types & Detection =================
const DATA_TYPES = ["string", "number", "integer", "date", "boolean", "email", "url"];
const asString = (v: any) => (v === null || v === undefined ? "" : String(v));
const isEmpty = (v: any) => v === null || v === undefined || String(v).trim() === "";
const looksLikeEmail = (s: any) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(asString(s).trim());
const looksLikeURL = (s: any) => { try { const u = new URL(asString(s).trim()); return !!u.hostname; } catch { return false; } };
const looksLikeBoolean = (s: any) => ["true","false","yes","no","y","n","1","0"].includes(asString(s).trim().toLowerCase());
const numericish = (s: any) => { if (typeof s === "number") return true; const v = asString(s); if (!v) return false; return !isNaN(Number(v.replace(/,/g, ""))); };
const integerish = (s: any) => { if (!numericish(s)) return false; const n = Number(asString(s).replace(/,/g, "")); return Number.isInteger(n); };
const dateish = (s: any) => { if (s instanceof Date) return true; const str = asString(s).trim(); if (!str) return false; const d = dayjs(str); return d.isValid(); };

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
  if (tests.date > 0.6) return "date"; // date is fuzzy
  return "string";
}

// ================= UI Primitives =================
function Button({ children, onClick, variant = "primary", disabled = false }: {children: React.ReactNode, onClick?: () => void, variant?: "primary" | "outline" | "ghost", disabled?: boolean}) {
  const base =
    "inline-flex items-center justify-center gap-2 px-4 py-2 rounded-2xl font-medium focus:outline-none focus:ring-2 focus:ring-offset-2 transition disabled:opacity-50 disabled:cursor-not-allowed";
  const variants = {
    primary:
      "bg-indigo-600 text-white hover:bg-indigo-700 focus:ring-indigo-500 dark:focus:ring-indigo-400",
    outline:
      "bg-white dark:bg-gray-900 text-gray-800 dark:text-gray-100 border border-gray-300 dark:border-gray-700 hover:bg-gray-50 dark:hover:bg-gray-800",
    ghost:
      "bg-transparent text-gray-700 dark:text-gray-200 hover:bg-gray-100/60 dark:hover:bg-gray-800/60",
  };
  return (
    <button onClick={onClick} className={`${base} ${variants[variant]}`} disabled={disabled}>
      {children}
    </button>
  );
}

function Card({ children }: { children: React.ReactNode }) {
  return (
    <section className="rounded-2xl shadow bg-white dark:bg-gray-900 border border-gray-200 dark:border-gray-800 p-6">
      {children}
    </section>
  );
}

function SectionHeader({ icon: Icon, title, subtitle }: { icon: React.ElementType, title: string, subtitle?: string }) {
  return (
    <div className="mb-4 flex items-center justify-between">
      <div className="flex items-center gap-3">
        <div className="h-10 w-10 rounded-2xl bg-gradient-to-br from-indigo-600 to-violet-600 text-white grid place-items-center shadow">
          <Icon className="h-5 w-5" />
        </div>
        <div>
          <div className="text-lg font-semibold">{title}</div>
          {subtitle && (
            <div className="text-sm text-gray-500 dark:text-gray-400">{subtitle}</div>
          )}
        </div>
      </div>
    </div>
  );
}

function Stepper({ steps, step, setStep }: { steps: {id: number, name: string}[], step: number, setStep: (s: number) => void}) {
  const pct = steps.length > 1 ? ((step - 1) / (steps.length - 1)) * 100 : 0;
  return (
    <div className="px-4 border-t border-gray-200/70 dark:border-gray-800/70">
      <div className="mx-auto max-w-7xl py-2">
        <div className="relative h-2 bg-gray-200 dark:bg-gray-800 rounded-full overflow-hidden">
          <motion.div className="absolute left-0 top-0 h-full bg-gradient-to-r from-indigo-600 to-violet-600" style={{ width: `${pct}%` }} />
        </div>
        <div className="mt-3 grid" style={{ gridTemplateColumns: `repeat(${steps.length}, minmax(0, 1fr))` }}>
          {steps.map((s) => (
            <button
              key={s.id}
              onClick={() => setStep(s.id)}
              className={`group flex items-center gap-2 text-xs sm:text-sm ${step === s.id ? "text-indigo-600 dark:text-indigo-300" : "text-gray-600 dark:text-gray-300"}`}
              aria-current={step === s.id ? "step" : undefined}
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

function ThemeToggle({ theme, setTheme, t }: { theme: string, setTheme: (t: string) => void, t: (k: string) => string}) {
  return (
    <label className="inline-flex items-center gap-2 text-sm">
      <span className="sr-only">{t("theme")}</span>
      <select
        value={theme}
        onChange={(e) => setTheme(e.target.value)}
        className="border rounded-xl px-2 py-1 bg-white dark:bg-gray-900"
      >
        <option value="system">{t("system")}</option>
        <option value="light">{t("light")}</option>
        <option value="dark">{t("dark")}</option>
      </select>
    </label>
  );
}

function LangSelect({ lang, setLang }: { lang: string, setLang: (l: string) => void }) {
  const t = (k: string) => (STRINGS as any)[lang][k] ?? (STRINGS as any).en[k] ?? k;
  return (
    <label className="inline-flex items-center gap-2 text-sm">
      <span className="sr-only">{t("lang")}</span>
      <select
        value={lang}
        onChange={(e) => setLang(e.target.value)}
        className="border rounded-xl px-2 py-1 bg-white dark:bg-gray-900"
      >
        <option value="en">EN</option>
        <option value="es">ES</option>
        <option value="fil">FIL</option>
        <option value="da">DA</option>
      </select>
    </label>
  );
}

// ================= Main Component =================
export default function DataCleaner_Batch2() {
  const [lang, setLang] = useState("en");
  const [theme, setTheme] = useState("system");
  const [step, setStep] = useState(1);

  const [fileMeta, setFileMeta] = useState<{name: string, type: string} | null>(null); // {name, type}
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [colTypes, setColTypes] = useState<{[key: string]: string}>({}); // {col: type}

  const t = (k: string) => (STRINGS as any)[lang]?.[k] ?? (STRINGS as any).en[k] ?? k;

  // theme application
  useEffect(() => {
    const root = document.documentElement;
    const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
    const dark = theme === 'dark' || (theme === 'system' && prefersDark);
    root.classList.toggle('dark', dark);
  }, [theme]);

  const STEPS = [
    { id: 1, name: t("step1") },
    { id: 2, name: t("step2") },
    { id: 3, name: t("step3") },
    { id: 4, name: t("step4") },
    { id: 5, name: t("step5") },
  ];

  // Parsing
  async function handleFile(file: File | undefined) {
    if (!file) return;
    setFileMeta({ name: file.name, type: file.type });
    const name = file.name.toLowerCase();
    if (name.endsWith('.csv')) {
      return new Promise<void>((resolve, reject) => {
        Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          complete: (result) => {
            const rows = result.data as any[];
            setRawRows(rows);
            const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r))));
            setColumns(cols);
            const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
            setStep(2);
            resolve();
          },
          error: (err: any) => { alert(err?.message || 'Parse error'); reject(err); },
        });
      });
    } else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
      const buf = await file.arrayBuffer(); const wb = XLSX.read(buf, { type: 'array' }); const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: '' }) as any[]; setRawRows(rows);
      const cols = Array.from(new Set(rows.flatMap((r) => Object.keys(r)))); setColumns(cols);
      const typeMap: {[key: string]: string} = {}; cols.forEach((c) => { const values = rows.map((r) => r[c]); typeMap[c] = detectColumnType(values); }); setColTypes(typeMap);
      setStep(2);
    } else {
      alert('Unsupported file type. Upload CSV or Excel');
    }
  }

  const summary = useMemo(() => ({ rows: rawRows.length, cols: columns.length }), [rawRows, columns]);

  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900 dark:bg-gray-950 dark:text-gray-100 transition-colors">
      {/* Header */}
      <header className="sticky top-0 z-30 border-b border-gray-200/70 dark:border-gray-800/70 bg-white/60 dark:bg-gray-950/60 backdrop-blur">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-gradient-to-br from-indigo-600 to-violet-600 text-white grid place-items-center font-bold shadow-sm">DC</div>
            <div>
              <h1 className="text-xl font-semibold">{t('title')}</h1>
              <p className="text-xs text-gray-500 dark:text-gray-400">{t('subtitle')}</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <LangSelect lang={lang} setLang={setLang} />
            <ThemeToggle theme={theme} setTheme={setTheme} t={t} />
          </div>
        </div>
        <Stepper steps={[...STEPS]} step={step} setStep={setStep} />
      </header>

      {/* Main */}
      <main className="mx-auto max-w-7xl px-4 py-6 space-y-6">
        {step === 1 && (
          <Card>
            <SectionHeader title={t('uploadHeader')} subtitle={t('uploadSub')} icon={() => <span className="font-bold">1</span>} />
            <div className="border-2 border-dashed rounded-2xl p-10 grid place-items-center bg-white/50 dark:bg-gray-900/30">
              <input
                type="file"
                accept=".csv,.xlsx,.xls"
                onChange={(e) => handleFile(e.target.files?.[0])}
                className="block w-full text-sm text-gray-700 dark:text-gray-300 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-medium file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100 dark:file:bg-indigo-900/30 dark:file:text-indigo-200"
                aria-label="Upload CSV or Excel"
              />
            </div>
            {fileMeta && (
              <div className="mt-4 text-sm text-gray-700 dark:text-gray-300">
                <span className="font-medium">{fileMeta.name}</span> — {summary.rows} {t('rows')}
              </div>
            )}
          </Card>
        )}

        {step === 2 && (
          <>
            <Card>
              <SectionHeader title={t('mapperHeader')} icon={() => <span className="font-bold">2</span>} />
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
                <div className="p-4 border rounded-2xl bg-white dark:bg-gray-900 border-gray-200 dark:border-gray-800">
                  <div className="text-sm text-gray-500 dark:text-gray-400">{t('datasetSummary')}</div>
                  <div className="text-2xl font-semibold">{summary.rows} {t('rows')}</div>
                  <div className="text-sm text-gray-500 dark:text-gray-400 mt-1">{summary.cols} {t('columns')}</div>
                </div>
              </div>

              <div className="overflow-auto border rounded-2xl bg-white dark:bg-gray-900">
                <table className="min-w-full text-sm">
                  <thead className="bg-gray-50 dark:bg-gray-800 sticky top-0 z-10">
                    <tr>
                      <Th>{t('column')}</Th>
                      <Th>{t('inferredType')}</Th>
                      <Th>{t('override')}</Th>
                    </tr>
                  </thead>
                  <tbody>
                    {columns.map((col, idx) => (
                      <tr key={col} className={idx % 2 ? 'bg-gray-50/70 dark:bg-gray-900/40' : 'bg-white dark:bg-gray-900'}>
                        <td className="p-3 border-b border-gray-200 dark:border-gray-800 align-top font-medium">{col}</td>
                        <td className="p-3 border-b border-gray-200 dark:border-gray-800 align-top text-gray-600 dark:text-gray-300">{colTypes[col]}</td>
                        <td className="p-3 border-b border-gray-200 dark:border-gray-800 align-top">
                          <select value={colTypes[col]} onChange={(e) => setColTypes((t) => ({ ...t, [col]: e.target.value }))} className="border rounded-lg px-2 py-1 bg-white dark:bg-gray-900">
                            {DATA_TYPES.map((t) => (<option key={t} value={t}>{t}</option>))}
                          </select>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="mt-4 flex items-center justify-between">
                <Button variant="outline" onClick={() => setStep(1)}>{t('back')}</Button>
                <Button onClick={() => setStep(3)}>{t('continue')}</Button>
              </div>
            </Card>

            <Card>
              <div className="text-sm text-gray-600 dark:text-gray-300 mb-2">{t('previewFirst')}</div>
              <div className="overflow-auto border rounded-2xl bg-white dark:bg-gray-900 max-h-[50vh]">
                <table className="min-w-full text-xs">
                  <thead className="bg-gray-50 dark:bg-gray-800 sticky top-0">
                    <tr>
                      {columns.map((c) => (<Th key={c}>{c}</Th>))}
                    </tr>
                  </thead>
                  <tbody>
                    {rawRows.slice(0, 30).map((row, idx) => (
                      <tr key={idx} className={idx % 2 ? 'bg-gray-50/70 dark:bg-gray-900/40' : 'bg-white dark:bg-gray-900'}>
                        {columns.map((c) => (<td key={c} className="p-2 border-b border-gray-200 dark:border-gray-800">{String(row[c] ?? '')}</td>))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </Card>
          </>
        )}

        {step > 2 && (
          <Card>
            <div className="text-sm text-gray-600 dark:text-gray-300">Next batches will enable rules, issue preview, cleaning, and export.</div>
          </Card>
        )}
      </main>
    </div>
  );
}

function Th({ children }: { children: React.ReactNode }) { return <th className="text-left p-3 border-b border-gray-200 dark:border-gray-800 font-medium text-gray-700 dark:text-gray-200">{children}</th>; }

    