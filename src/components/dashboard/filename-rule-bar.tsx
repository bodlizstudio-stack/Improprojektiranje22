"use client";

import { RotateCcw, Wand2 } from "lucide-react";
import { useState } from "react";
import { FilenameRuleModal } from "@/components/filename-rule-modal";
import { useDocumentStore } from "@/context/document-store";

export function FilenameRuleBar() {
  const { filenameRule, resetFilenameRule } = useDocumentStore();
  const [modalOpen, setModalOpen] = useState(false);

  const isCustom =
    filenameRule.mode === "custom" && filenameRule.template.trim().length > 0;

  return (
    <>
      <div className="flex flex-col justify-between gap-2.5 rounded-xl border border-slate-200 bg-[#F8FAFC] px-4 py-2.5 dark:border-[#27272A] dark:bg-[#18181B] sm:flex-row sm:items-center">
        <div className="flex min-w-0 items-center gap-3">
          <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
            <Wand2 className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                Poimenovanje datotek:
              </span>
              {isCustom ? (
                <>
                  <span className="rounded-full bg-[#0F766E]/15 px-2 py-0.5 text-[10px] font-semibold text-[#0F766E] dark:bg-[#14B8A6]/20 dark:text-[#2DD4BF]">
                    Po meri
                  </span>
                  <span className="truncate rounded bg-white px-2 py-0.5 font-mono text-[11px] font-medium text-[#0F172A] ring-1 ring-slate-200 dark:bg-[#09090B] dark:text-zinc-200 dark:ring-[#27272A]">
                    {filenameRule.template}.pdf
                  </span>
                </>
              ) : (
                <span className="text-xs font-medium text-slate-600 dark:text-zinc-300">
                  Privzeto (INPRO GROUP)
                </span>
              )}
            </div>
            {isCustom && filenameRule.summary && (
              <p className="mt-0.5 truncate text-[11px] text-slate-500 dark:text-zinc-400">
                {filenameRule.summary}
              </p>
            )}
          </div>
        </div>

        <div className="flex shrink-0 items-center gap-2">
          <button
            type="button"
            onClick={() => setModalOpen(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] shadow-sm transition-colors hover:border-[#0F766E]/60 hover:text-[#0F766E] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:hover:border-[#14B8A6]/60 dark:hover:text-[#2DD4BF]"
          >
            <Wand2 className="h-3.5 w-3.5" />
            <span>
              {isCustom ? "Uredi pravilo" : "Po meri (tekstovno navodilo)"}
            </span>
          </button>

          {isCustom && (
            <button
              type="button"
              onClick={resetFilenameRule}
              title="Preklopi nazaj na privzeto pravilo INPRO GROUP"
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 transition-colors hover:border-slate-300 hover:bg-slate-50 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-300 dark:hover:bg-zinc-800"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Nazaj na privzeto</span>
            </button>
          )}
        </div>
      </div>

      <FilenameRuleModal
        open={modalOpen}
        onClose={() => setModalOpen(false)}
      />
    </>
  );
}
