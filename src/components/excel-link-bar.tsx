"use client";

import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  Loader2,
  RefreshCw,
  Upload,
  X,
} from "lucide-react";
import { useRef } from "react";
import { useDocumentStore } from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import { formatExcelSizeMb } from "@/lib/client-excel";

export function ExcelLinkBar({
  variant = "banner",
  onImported,
}: {
  variant?: "banner" | "compact";
  onImported?: (nextId: number) => void;
}) {
  const { showToast } = useToast();
  const {
    linkedExcel,
    linkingExcel,
    linkedExcelError,
    setLinkedExcelError,
    importExistingExcel,
    clearLinkedExcel,
    appendingToLinkedExcel,
    excelOperationLabel,
    appendConfirmedRowsToLinkedExcel,
    confirmedDocuments,
  } = useDocumentStore();

  const inputRef = useRef<HTMLInputElement | null>(null);

  const handleAppendClick = async () => {
    const res = await appendConfirmedRowsToLinkedExcel();
    if (res.ok) {
      if (res.warning) {
        showToast({
          title: "Prenesene nove vrstice (.xlsx)",
          description: res.warning,
          tone: "info",
          durationMs: 7000,
        });
      } else {
        showToast({
          title: "Dodano v obstoječi Excel",
          description: `${res.fileName || "Excel"} · ${res.count ?? 0} vrstic dopisanih.`,
          tone: "success",
        });
      }
    } else if (res.error) {
      showToast({
        title: "Dodajanje v Excel ni uspelo",
        description: res.error,
        tone: "error",
      });
    }
  };

  const handleFileSelected = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    const nextId = await importExistingExcel(file);
    if (nextId !== null && onImported) {
      onImported(nextId);
    }
  };

  const hiddenInput = (
    <input
      ref={inputRef}
      type="file"
      accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
      className="sr-only"
      tabIndex={-1}
      onChange={handleFileSelected}
    />
  );

  if (variant === "compact") {
    return (
      <div className="space-y-2">
        {hiddenInput}
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={linkingExcel}
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-[#F8FAFC] px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] disabled:opacity-50 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-200 dark:hover:border-[#14B8A6]/50 dark:hover:text-[#2DD4BF]"
          >
            {linkingExcel ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <Upload className="h-3.5 w-3.5" />
            )}
            <span>
              {linkingExcel
                ? excelOperationLabel || "Berem Excel ..."
                : "Naloži obstoječi Excel (.xlsx)"}
            </span>
          </button>

          {linkedExcel && (
            <button
              type="button"
              disabled={appendingToLinkedExcel || confirmedDocuments.length === 0}
              onClick={() => void handleAppendClick()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
            >
              {appendingToLinkedExcel ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <FileSpreadsheet className="h-3.5 w-3.5" />
              )}
              {appendingToLinkedExcel
                ? excelOperationLabel || "Dopisujem v Excel ..."
                : "Dodaj podatke v obstoječi Excel"}
            </button>
          )}

          {linkedExcel && (
            <button
              type="button"
              onClick={clearLinkedExcel}
              title="Odstrani povezani Excel"
              className="inline-flex items-center gap-1 rounded-lg px-2 py-1 text-[11px] font-medium text-slate-500 hover:bg-red-50 hover:text-red-600 dark:text-zinc-400 dark:hover:bg-red-950/40 dark:hover:text-red-400"
            >
              <X className="h-3 w-3" />
              Odstrani
            </button>
          )}
        </div>

        {linkedExcel && (
          <div className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50/80 px-2.5 py-1.5 text-[11px] font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-300">
            <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
            <span>
              Povezan Excel: {linkedExcel.existingRows} obstoječih vrstic, naslednji ID:{" "}
              <strong className="font-mono">{linkedExcel.nextId}</strong>
              {linkedExcel.issueDateColumnLetter && (
                <>
                  {" "}
                  ·{" "}
                  {linkedExcel.willAddIssueDateColumn
                    ? `Nov stolpec: ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} (${linkedExcel.issueDateColumnLetter})`
                    : `Stolpec: ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} (${linkedExcel.issueDateColumnLetter})`}
                </>
              )}
            </span>
          </div>
        )}

        {linkedExcelError && (
          <p className="flex items-center gap-1.5 text-[11px] font-medium text-red-600 dark:text-red-400">
            <AlertCircle className="h-3.5 w-3.5 shrink-0" />
            <span>{linkedExcelError}</span>
          </p>
        )}
      </div>
    );
  }

  return (
    <div className="space-y-2">
      {hiddenInput}
      <div className="flex flex-col justify-between gap-3 rounded-xl border border-slate-200 bg-[#F8FAFC] px-4 py-3 dark:border-[#27272A] dark:bg-[#18181B] sm:flex-row sm:items-center">
        <div className="flex items-center gap-3">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
            <FileSpreadsheet className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            {linkedExcel ? (
              <>
                <div className="flex flex-wrap items-center gap-2">
                  <span className="inline-flex items-center gap-1.5 rounded-md border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-xs font-semibold text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-300">
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    Povezan Excel: {linkedExcel.existingRows} obstoječih vrstic, naslednji ID:{" "}
                    <span className="font-mono">{linkedExcel.nextId}</span>
                  </span>
                  {linkedExcel.issueDateColumnLetter && (
                    <span className="inline-flex items-center rounded-md border border-teal-200 bg-teal-50 px-2 py-0.5 text-[11px] font-medium text-teal-800 dark:border-teal-900/60 dark:bg-teal-950/40 dark:text-teal-300">
                      {linkedExcel.willAddIssueDateColumn
                        ? `Dodan bo nov stolpec: ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} (${linkedExcel.issueDateColumnLetter})`
                        : `Stolpec najden: ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} (${linkedExcel.issueDateColumnLetter})`}
                    </span>
                  )}
                </div>
                <p className="mt-1 truncate text-[11px] text-slate-500 dark:text-zinc-400">
                  Datoteka: <span className="font-mono">{linkedExcel.fileName}</span> (
                  {formatExcelSizeMb(linkedExcel.fileSizeBytes)}, list: {linkedExcel.sheetName})
                </p>
              </>
            ) : (
              <>
                <p className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  Dodaj v obstoječi Excel (opcijsko)
                </p>
                <p className="text-[11px] text-slate-500 dark:text-zinc-400">
                  Naložite obstoječo evidenco (.xlsx) za samodejno nadaljevanje ID-ja in dodajanje novih vrstic na konec tabele.
                </p>
              </>
            )}
          </div>
        </div>

        <div className="flex shrink-0 flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={linkingExcel}
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-[#0F172A] shadow-sm transition-colors hover:border-[#0F766E]/60 hover:text-[#0F766E] disabled:opacity-50 dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:hover:border-[#14B8A6]/60 dark:hover:text-[#2DD4BF]"
          >
            {linkingExcel ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : linkedExcel ? (
              <RefreshCw className="h-3.5 w-3.5" />
            ) : (
              <Upload className="h-3.5 w-3.5" />
            )}
            <span>
              {linkingExcel
                ? excelOperationLabel || "Berem Excel ..."
                : linkedExcel
                ? "Zamenjaj Excel"
                : "Naloži obstoječi Excel (.xlsx)"}
            </span>
          </button>

          {linkedExcel && (
            <button
              type="button"
              disabled={appendingToLinkedExcel || confirmedDocuments.length === 0}
              onClick={() => void handleAppendClick()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-2 text-xs font-semibold text-white shadow-sm transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
            >
              {appendingToLinkedExcel ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <FileSpreadsheet className="h-3.5 w-3.5" />
              )}
              <span>
                {appendingToLinkedExcel
                  ? excelOperationLabel || "Dopisujem v Excel ..."
                  : "Dodaj podatke v obstoječi Excel"}
              </span>
            </button>
          )}

          {linkedExcel && (
            <button
              type="button"
              onClick={clearLinkedExcel}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:border-red-200 hover:bg-red-50 hover:text-red-700 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-300 dark:hover:border-red-900/60 dark:hover:bg-red-950/40 dark:hover:text-red-400"
            >
              <X className="h-3.5 w-3.5" />
              <span>Odstrani</span>
            </button>
          )}
        </div>
      </div>

      {linkedExcelError && (
        <div
          role="alert"
          className="flex items-center justify-between gap-3 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
        >
          <div className="flex items-center gap-2">
            <AlertCircle className="h-4 w-4 shrink-0" />
            <span>{linkedExcelError}</span>
          </div>
          <button
            type="button"
            onClick={() => setLinkedExcelError(null)}
            aria-label="Zapri opozorilo"
            className="rounded p-0.5 hover:bg-red-100 dark:hover:bg-red-900/40"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}
    </div>
  );
}
