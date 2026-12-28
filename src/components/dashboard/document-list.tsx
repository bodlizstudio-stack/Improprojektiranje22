"use client";

import { CalendarClock, Clock, FileText, Loader2, Trash2 } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { ClearDeskModal } from "@/components/dashboard/clear-desk-modal";
import {
  formatElapsedSeconds,
  useDocumentStore,
  type DocumentStatus,
} from "@/context/document-store";
import {
  formatCurrencyAmount,
  type VrstaDokumenta,
} from "@/lib/schemas/document";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";

const DOC_TYPE_BADGE: Record<VrstaDokumenta, string> = {
  P_RAČUN:
    "bg-teal-50 text-teal-800 ring-1 ring-teal-200/70 dark:bg-teal-950/50 dark:text-teal-300 dark:ring-teal-800/50",
  I_RAČUN:
    "bg-emerald-50 text-emerald-800 ring-1 ring-emerald-200/70 dark:bg-emerald-950/50 dark:text-emerald-300 dark:ring-emerald-800/50",
  DOPIS:
    "bg-indigo-50 text-indigo-800 ring-1 ring-indigo-200/70 dark:bg-indigo-950/50 dark:text-indigo-300 dark:ring-indigo-800/50",
  POŠTA:
    "bg-slate-100 text-slate-700 ring-1 ring-slate-200/80 dark:bg-zinc-800 dark:text-zinc-300 dark:ring-zinc-700/70",
};

const STATUS_DOT: Record<
  DocumentStatus,
  { label: string; dotClass: string }
> = {
  queued: {
    label: "V čakalni vrsti",
    dotClass: "bg-sky-400 animate-pulse",
  },
  processing: {
    label: "V obdelavi",
    dotClass: "bg-sky-500 animate-pulse",
  },
  review: {
    label: "Za pregled",
    dotClass: "bg-blue-500",
  },
  warning: {
    label: "Opozorilo – potreben pregled",
    dotClass: "bg-amber-500",
  },
  error: {
    label: "Napaka pri AI branju",
    dotClass: "bg-red-500",
  },
  manual: {
    label: "Ročni vnos",
    dotClass: "bg-violet-500",
  },
  confirmed: {
    label: "Potrjeno",
    dotClass: "bg-emerald-500",
  },
};

export function DocumentList() {
  const {
    documents,
    selectedUid,
    selectDocument,
    removeDocument,
  } = useDocumentStore();
  const [clearModalOpen, setClearModalOpen] = useState(false);
  const [nowMs, setNowMs] = useState(() => Date.now());
  const itemRefs = useRef<Map<string, HTMLDivElement>>(new Map());

  useEffect(() => {
    if (!selectedUid) return;
    const node = itemRefs.current.get(selectedUid);
    if (node) {
      node.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
  }, [selectedUid]);

  const hasProcessing = documents.some((d) => d.status === "processing");
  useEffect(() => {
    if (!hasProcessing) return;
    setNowMs(Date.now());
    const id = setInterval(() => {
      setNowMs(Date.now());
    }, 1000);
    return () => clearInterval(id);
  }, [hasProcessing]);

  const confirmedCount = documents.filter(
    (d) => d.status === "confirmed"
  ).length;

  return (
    <div className="flex h-full flex-col rounded-xl border border-slate-200/80 bg-white dark:border-slate-800 dark:bg-[#111113]">
      <div className="flex items-center justify-between border-b border-slate-200/80 px-3 py-2 dark:border-slate-800">
        <div className="flex items-center gap-2">
          <h2 className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
            Dokumenti
          </h2>
          <span className="rounded bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-medium text-slate-600 dark:bg-zinc-800 dark:text-zinc-300">
            {confirmedCount}/{documents.length}
          </span>
        </div>

        {documents.length > 0 && (
          <button
            type="button"
            onClick={() => setClearModalOpen(true)}
            title="Počisti dokumente z Delovne mize in sprosti pomnilnik"
            className="rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-400 transition-colors hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40 dark:hover:text-red-400"
          >
            Počisti
          </button>
        )}
      </div>

      <div className="quiet-scroll flex-1 space-y-1 overflow-y-auto p-1.5">
        {documents.length === 0 ? (
          <div className="flex h-full min-h-[200px] flex-col items-center justify-center px-4 text-center">
            <FileText className="mb-2 h-7 w-7 text-slate-300 dark:text-zinc-700" />
            <p className="text-xs font-medium text-slate-500 dark:text-zinc-400">
              Ni naloženih dokumentov — povlecite jih zgoraj
            </p>
          </div>
        ) : (
          documents.map((doc) => {
            const isSelected = doc.uid === selectedUid;
            const statusDot = STATUS_DOT[doc.status];
            const displayTitle =
              doc.metadata.naslovnik.trim() || doc.originalFileName;
            const ext = extractSafeFileExtension(
              doc.originalFileName || doc.metadata.fileExtension
            );
            const showExtBadge = Boolean(ext && ext !== ".pdf");

            return (
              <div
                key={doc.uid}
                ref={(el) => {
                  if (el) itemRefs.current.set(doc.uid, el);
                  else itemRefs.current.delete(doc.uid);
                }}
                role="button"
                tabIndex={0}
                onClick={() => selectDocument(doc.uid)}
                onKeyDown={(e) => {
                  if (e.key === "Enter" || e.key === " ") {
                    e.preventDefault();
                    selectDocument(doc.uid);
                  }
                }}
                className={`group relative cursor-pointer overflow-hidden rounded-lg border px-2.5 py-2 transition-all duration-200 ease-out ${
                  isSelected
                    ? "border-[#0F766E]/45 bg-[#0F766E]/[0.055] pl-3 shadow-sm dark:border-[#14B8A6]/45 dark:bg-[#14B8A6]/[0.09]"
                    : "border-transparent hover:border-slate-200/80 hover:bg-slate-50/80 dark:hover:border-slate-800 dark:hover:bg-zinc-900/60"
                }`}
              >
                {isSelected && (
                  <span
                    aria-hidden="true"
                    className="absolute bottom-1.5 left-0 top-1.5 w-[3px] rounded-r-full bg-[#0F766E] dark:bg-[#14B8A6]"
                  />
                )}
                <div className="flex items-center justify-between gap-2">
                  <div className="flex min-w-0 items-center gap-1.5">
                    <span
                      title={statusDot.label}
                      className={`h-2 w-2 shrink-0 rounded-full ${statusDot.dotClass}`}
                    />
                    <span className="font-mono text-[11px] font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                      #{doc.metadata.id}
                    </span>
                    <span
                      className={`rounded px-1.5 py-0.5 font-mono text-[10px] font-semibold ${
                        DOC_TYPE_BADGE[doc.metadata.vrstaDokumenta]
                      }`}
                    >
                      {doc.metadata.vrstaDokumenta}
                    </span>
                    {Boolean(doc.metadata.vkljuciVTerminskiPlan) && (
                      <span
                        title="Vključeno v terminski plan"
                        className="inline-flex items-center justify-center rounded bg-[#0F766E]/10 p-0.5 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                      >
                        <CalendarClock className="h-3 w-3" />
                      </span>
                    )}
                    {showExtBadge && (
                      <span className="rounded bg-slate-200/70 px-1 py-0.5 font-mono text-[9px] font-semibold uppercase text-slate-600 dark:bg-zinc-700/70 dark:text-zinc-300">
                        {ext.slice(1)}
                      </span>
                    )}
                    {doc.status === "processing" && (
                      <span
                        title={doc.processingLabel || "Čas AI pregleda"}
                        className="inline-flex items-center gap-1 rounded bg-sky-100 px-1.5 py-0.5 font-mono text-[9px] font-semibold tabular-nums text-sky-700 dark:bg-sky-950/60 dark:text-sky-300"
                      >
                        <Loader2 className="h-2.5 w-2.5 animate-spin" />
                        <span>
                          {formatElapsedSeconds(
                            doc.processingStartedAt ?? nowMs,
                            nowMs
                          )}
                        </span>
                      </span>
                    )}
                    {doc.status === "queued" && (
                      <span className="inline-flex items-center gap-1 rounded bg-slate-100 px-1.5 py-0.5 text-[9px] font-medium text-slate-500 dark:bg-zinc-800 dark:text-zinc-400">
                        <Clock className="h-2.5 w-2.5" />
                        <span>Čaka</span>
                      </span>
                    )}
                    {doc.status === "manual" && (
                      <span className="rounded bg-violet-100 px-1.5 py-0.5 text-[9px] font-semibold text-violet-700 dark:bg-violet-950/60 dark:text-violet-300">
                        Ročni vnos
                      </span>
                    )}
                    {doc.status === "error" && (
                      <span className="rounded bg-red-100 px-1.5 py-0.5 text-[9px] font-semibold text-red-700 dark:bg-red-950/60 dark:text-red-300">
                        Napaka
                      </span>
                    )}
                  </div>

                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      removeDocument(doc.uid);
                    }}
                    title="Odstrani dokument"
                    className="rounded p-0.5 text-slate-400 opacity-0 transition-opacity hover:text-red-600 group-hover:opacity-100 dark:hover:text-red-400"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>

                <div className="mt-1 flex items-center justify-between gap-2">
                  <p
                    title={
                      doc.status === "processing" && doc.processingLabel
                        ? doc.processingLabel
                        : displayTitle
                    }
                    className="min-w-0 truncate text-xs text-slate-600 dark:text-zinc-300"
                  >
                    {doc.status === "processing" && doc.processingLabel
                      ? doc.processingLabel
                      : displayTitle}
                  </p>
                  {doc.metadata.bruto !== null && (
                    <span className="shrink-0 font-mono text-[11px] font-medium text-[#0F172A] dark:text-zinc-200">
                      {formatCurrencyAmount(
                        doc.metadata.bruto,
                        doc.metadata.valuta
                      )}
                    </span>
                  )}
                </div>
              </div>
            );
          })
        )}
      </div>

      <ClearDeskModal
        open={clearModalOpen}
        onClose={() => setClearModalOpen(false)}
      />
    </div>
  );
}
