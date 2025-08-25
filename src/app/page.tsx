
"use client";

import React, { useEffect, useState } from "react";
import { motion, AnimatePresence } from "framer-motion";
import { UploadCloud, Settings, ShieldCheck, FileSpreadsheet, Sun, Moon, Languages } from "lucide-react";

/**
 * Revised UI – Batch 1 (Foundation)
 * -------------------------------------------------------------
 * What this batch delivers (international-standard, modern shell):
 *  - App shell + header
 *  - Animated stepper
 *  - Light/Dark/System theme toggle
 *  - Internationalization (EN, ES, FIL) + language switcher
 *  - Reusable UI primitives (Button, Card, SectionHeader)
 *  - Accessibility-first, keyboard-friendly controls
 *
 * Not wired yet (planned for next batches):
 *  - File parsing & mapper
 *  - Rules registry, packages, partial apply
 *  - Issues preview & cleaning engine
 *  - Export (CSV/XLSX) & issue report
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

    mapperHeader: "2) Mapper & Rule Selection",
    reviewHeader: "3) Detected Issues Before Cleaning",
    cleanedHeader: "4) Cleaned Data & Export",
    manageHeader: "5) Manage Packages & Rule Visibility",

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
    uploadSub: "Los datos permanecen en tu dispositivo. Procesado en el navegador.",

    mapperHeader: "2) Mapeador y Selección de Reglas",
    reviewHeader: "3) Problemas Detectados Antes de Limpiar",
    cleanedHeader: "4) Datos Limpiados y Exportación",
    manageHeader: "5) Gestionar Paquetes y Visibilidad de Reglas",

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

    mapperHeader: "2) Mapper at Pagpili ng Rules",
    reviewHeader: "3) Mga Issue bago Linisin",
    cleanedHeader: "4) Nilinis na Data at Export",
    manageHeader: "5) I‑manage ang Packages at Visibilidad ng Rules",

    lang: "Wika",
    theme: "Tema",
    system: "System",
    light: "Light",
    dark: "Dark",
  },
};

// ================= UI Primitives =================
function Button({ children, onClick, variant = "primary", disabled = false }: { children: React.ReactNode, onClick?: () => void, variant?: "primary" | "outline" | "ghost", disabled?: boolean }) {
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

function Stepper({ steps, step, setStep }: { steps: { id: number; name: string }[], step: number, setStep: (step: number) => void }) {
  const pct = steps.length > 1 ? ((step - 1) / (steps.length - 1)) * 100 : 0;
  return (
    <div className="px-4 border-t border-gray-200/70 dark:border-gray-800/70">
      <div className="mx-auto max-w-7xl py-2">
        <div className="relative h-2 bg-gray-200 dark:bg-gray-800 rounded-full overflow-hidden">
          <motion.div
            className="absolute left-0 top-0 h-full bg-gradient-to-r from-indigo-600 to-violet-600"
            initial={{ width: 0 }}
            animate={{ width: `${pct}%` }}
          />
        </div>
        <div
          className="mt-3 grid"
          style={{ gridTemplateColumns: `repeat(${steps.length}, minmax(0, 1fr))` }}
        >
          {steps.map((s) => (
            <button
              key={s.id}
              onClick={() => setStep(s.id)}
              className={`group flex items-center gap-2 text-xs sm:text-sm ${step === s.id ? "text-indigo-600 dark:text-indigo-300" : "text-gray-600 dark:text-gray-300"}`}
              aria-current={step === s.id ? "step" : undefined}
            >
              <span
                className={`grid place-items-center h-6 w-6 rounded-full border ${
                  step >= s.id
                    ? "bg-indigo-600 text-white border-indigo-600"
                    : "bg-white dark:bg-gray-900 border-gray-300 dark:border-gray-700 text-gray-600"
                }`}
              >
                {s.id}
              </span>
              <span className="truncate">{s.name}</span>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

function ThemeToggle({ theme, setTheme, t }: { theme: string, setTheme: (theme: string) => void, t: (key: string) => string }) {
  return (
    <label className="inline-flex items-center gap-2 text-sm">
      {theme === "dark" ? (
        <Moon className="h-4 w-4" />
      ) : theme === "light" ? (
        <Sun className="h-4 w-4" />
      ) : (
        <>
          <Sun className="h-4 w-4" />
          <Moon className="h-4 w-4 -ml-2 opacity-60" />
        </>
      )}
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

function LangSelect({ lang, setLang }: { lang: string, setLang: (lang: string) => void }) {
  const t = (k: string) => (STRINGS as any)[lang][k] ?? (STRINGS as any).en[k] ?? k;
  return (
    <label className="inline-flex items-center gap-2 text-sm">
      <Languages className="h-4 w-4" />
      <span className="sr-only">{t("lang")}</span>
      <select
        value={lang}
        onChange={(e) => setLang(e.target.value)}
        className="border rounded-xl px-2 py-1 bg-white dark:bg-gray-900"
      >
        <option value="en">EN</option>
        <option value="es">ES</option>
        <option value="fil">FIL</option>
      </select>
    </label>
  );
}

// ================= Main Component =================
export default function DataCleanerAppV2() {
  const [lang, setLang] = useState("en");
  const [theme, setTheme] = useState("system");
  const [step, setStep] = useState(1);

  const t = (k: string) => (STRINGS as any)[lang][k] ?? (STRINGS as any).en[k] ?? k;

  useEffect(() => {
    const root = document.documentElement;
    const prefersDark =
      window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
    const dark = theme === "dark" || (theme === "system" && prefersDark);
    root.classList.toggle("dark", dark);
  }, [theme]);

  const STEPS = [
    { id: 1, name: t("step1") },
    { id: 2, name: t("step2") },
    { id: 3, name: t("step3") },
    { id: 4, name: t("step4") },
    { id: 5, name: t("step5") },
  ];

  return (
    <div className="min-h-screen w-full bg-gray-50 text-gray-900 dark:bg-gray-950 dark:text-gray-100 transition-colors">
      {/* Header */}
      <header className="sticky top-0 z-30 border-b border-gray-200/70 dark:border-gray-800/70 bg-white/60 dark:bg-gray-950/60 backdrop-blur">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded-2xl bg-gradient-to-br from-indigo-600 to-violet-600 text-white grid place-items-center font-bold shadow-sm">
              DC
            </div>
            <div>
              <h1 className="text-xl font-semibold">{t("title")}</h1>
              <p className="text-xs text-gray-500 dark:text-gray-400">{t("subtitle")}</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <LangSelect lang={lang} setLang={setLang} />
            <ThemeToggle theme={theme} setTheme={setTheme} t={t} />
          </div>
        </div>
        <Stepper steps={STEPS} step={step} setStep={setStep} />
      </header>

      {/* Main */}
      <main className="mx-auto max-w-7xl px-4 py-6 space-y-6">
        {step === 1 && (
          <Card>
            <SectionHeader icon={UploadCloud} title={t("uploadHeader")} subtitle={t("uploadSub")} />
            <div className="border-2 border-dashed rounded-2xl p-10 grid place-items-center bg-white/50 dark:bg-gray-900/30">
              <input
                type="file"
                accept=".csv,.xlsx,.xls"
                className="block w-full text-sm text-gray-700 dark:text-gray-300 file:mr-4 file:py-2 file:px-4 file:rounded-xl file:border-0 file:text-sm file:font-medium file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100 dark:file:bg-indigo-900/30 dark:file:text-indigo-200"
                aria-label="Upload CSV or Excel"
                disabled
              />
              <p className="text-xs text-gray-500 dark:text-gray-400 mt-2">(Parsing will be enabled in Batch 2)</p>
            </div>
          </Card>
        )}

        {step === 2 && (
          <Card>
            <SectionHeader icon={Settings} title={t("mapperHeader")} />
            <div className="text-sm text-gray-600 dark:text-gray-300">
              Mapper UI, rule chips, package quick-apply, and column type overrides will be wired in <strong>Batch 2 & 3</strong>.
            </div>
          </Card>
        )}

        {step === 3 && (
          <Card>
            <SectionHeader icon={ShieldCheck} title={t("reviewHeader")} />
            <div className="text-sm text-gray-600 dark:text-gray-300">
              Issues table with filters and summaries arrives in <strong>Batch 3</strong>.
            </div>
          </Card>
        )}

        {step === 4 && (
          <Card>
            <SectionHeader icon={FileSpreadsheet} title={t("cleanedHeader")} />
            <div className="text-sm text-gray-600 dark:text-gray-300">
              Cleaning pipeline & exports will be implemented in <strong>Batch 4</strong>.
            </div>
          </Card>
        )}

        {step === 5 && (
          <Card>
            <SectionHeader icon={Settings} title={t("manageHeader")} />
            <div className="text-sm text-gray-600 dark:text-gray-300">
              Package manager & rule visibility controls ship in <strong>Batch 5</strong>.
            </div>
          </Card>
        )}
      </main>

      {/* Toast area reserved for a future batch */}
      <div className="fixed bottom-4 right-4 z-50 space-y-2 pointer-events-none">
        <AnimatePresence>{/* toasts will appear here in Batch 3/4 */}</AnimatePresence>
      </div>
    </div>
  );
}

    