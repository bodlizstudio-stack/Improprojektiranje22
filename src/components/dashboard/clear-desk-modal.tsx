"use client";

import { AlertTriangle, Check, CheckCircle2, Trash2, X } from "lucide-react";
import { useDocumentStore } from "@/context/document-store";

export function ClearDeskModal({
  open,
  onClose,
}: {
  open: boolean;
  onClose: () => void;
}) {
  const {
    documents,
    storageMode,
    clearConfirmedFromDesk,
    clearAllDocuments,
  } = useDocumentStore();

  if (!open || documents.length === 0) return null;

  const confirmedCount = documents.filter(
    (d) => d.status === "confirmed"
  ).length;
  const unconfirmedDocs = documents.filter((d) => d.status !== "confirmed");
  const unconfirmedCount = unconfirmedDocs.length;

  const inProgressCount = unconfirmedDocs.filter(
    (d) => d.status === "queued" || d.status === "processing"
  ).length;
  const manualCount = unconfirmedDocs.filter(
    (d) => d.status === "manual"
  ).length;
  const warningOrErrorCount = unconfirmedDocs.filter(
    (d) => d.status === "warning" || d.status === "error" || Boolean(d.error)
  ).length;
  const reviewUnconfirmedCount = unconfirmedDocs.filter(
    (d) => d.status === "review" && !d.error
  ).length;

  const isAllConfirmed = unconfirmedCount === 0 && confirmedCount > 0;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="clear-desk-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]"
    >
      <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-5 shadow-xl dark:border-slate-800 dark:bg-[#111113]">
        {isAllConfirmed ? (
          <>
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <div className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-emerald-100 text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
                  <CheckCircle2 className="h-4 w-4" />
                </div>
                <div>
                  <h3
                    id="clear-desk-modal-title"
                    className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                  >
                    Počisti Delovno mizo
                  </h3>
                  <p className="mt-1.5 text-xs leading-relaxed text-slate-600 dark:text-zinc-300">
                    {storageMode === "browser" ? (
                      <>
                        Vseh <strong>{confirmedCount} dokumentov</strong> je
                        potrjenih in shranjenih v seznamu v brskalniku do izvoza
                        ali čiščenja. Pred čiščenjem preverite, ali ste po želji
                        že prenesli ZIP arhiv ali Excel v mapo{" "}
                        <strong>Prenosi (Downloads)</strong>.
                      </>
                    ) : (
                      <>
                        Vseh <strong>{confirmedCount} dokumentov</strong> je že
                        potrjenih in shranjenih v lokalnem arhivu. Pred
                        čiščenjem preverite, ali ste po želji že prenesli ZIP
                        arhiv.
                      </>
                    )}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={onClose}
                aria-label="Zapri okno"
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-zinc-800"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-5 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                onClick={onClose}
                className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 dark:border-slate-800 dark:text-zinc-300 dark:hover:bg-zinc-900"
              >
                Prekliči
              </button>
              <button
                type="button"
                onClick={() => {
                  clearConfirmedFromDesk();
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                <Check className="h-3.5 w-3.5" />
                <span>Počisti mizo</span>
              </button>
            </div>
          </>
        ) : (
          <>
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <div className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-red-100 text-red-700 dark:bg-red-950/60 dark:text-red-300">
                  <AlertTriangle className="h-4 w-4" />
                </div>
                <div>
                  <h3
                    id="clear-desk-modal-title"
                    className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                  >
                    Opozorilo pred čiščenjem Delovne mize
                  </h3>
                  <p className="mt-1.5 rounded-lg border border-amber-200/90 bg-amber-50/80 px-3 py-2 text-xs leading-relaxed text-amber-950 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200">
                    {storageMode === "browser" ? (
                      <>
                        Pozor! Na delovni mizi imate še{" "}
                        <strong>{unconfirmedCount} nepotrjenih dokumentov</strong>
                        , ki še NISO shranjeni v seznam v brskalniku. Če mizo
                        počistite zdaj, bodo ti osnutki izgubljeni (potrjeni
                        dokumenti ostanejo na voljo za prenos v mapo{" "}
                        <strong>Prenosi (Downloads)</strong>).
                      </>
                    ) : (
                      <>
                        Pozor! Na delovni mizi imate še{" "}
                        <strong>{unconfirmedCount} nepotrjenih dokumentov</strong>
                        , ki še NISO shranjeni v evidenco in lokalni arhiv. Če
                        mizo počistite zdaj, bodo ti dokumenti izgubljeni.
                      </>
                    )}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={onClose}
                aria-label="Zapri okno"
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-zinc-800"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-3 rounded-lg border border-slate-200/80 bg-[#F8FAFC] px-3 py-2.5 text-[11px] dark:border-slate-800 dark:bg-[#09090B]">
              <p className="mb-1.5 font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
                Stanje dokumentov na mizi
              </p>
              <div className="grid grid-cols-2 gap-x-4 gap-y-1 text-slate-700 dark:text-zinc-300">
                {reviewUnconfirmedCount > 0 && (
                  <div>
                    Za pregled (nepotrjeni):{" "}
                    <strong className="font-mono">
                      {reviewUnconfirmedCount}
                    </strong>
                  </div>
                )}
                {manualCount > 0 && (
                  <div className="text-violet-700 dark:text-violet-300">
                    Ročni vnos:{" "}
                    <strong className="font-mono">{manualCount}</strong>
                  </div>
                )}
                {warningOrErrorCount > 0 && (
                  <div className="text-amber-700 dark:text-amber-300">
                    Z opozorilom / napako:{" "}
                    <strong className="font-mono">{warningOrErrorCount}</strong>
                  </div>
                )}
                {inProgressCount > 0 && (
                  <div className="text-sky-700 dark:text-sky-300">
                    V obdelavi / čakalni vrsti:{" "}
                    <strong className="font-mono">{inProgressCount}</strong>
                  </div>
                )}
                <div className="text-emerald-700 dark:text-emerald-300">
                  Že potrjeni (varno shranjeni):{" "}
                  <strong className="font-mono">{confirmedCount}</strong>
                </div>
              </div>
            </div>

            <div className="mt-4 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                onClick={onClose}
                autoFocus
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                <span>Prekliči in preglej</span>
              </button>

              <button
                type="button"
                disabled={confirmedCount === 0}
                onClick={() => {
                  clearConfirmedFromDesk();
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300/90 bg-emerald-50 px-3.5 py-2 text-xs font-semibold text-emerald-800 transition-colors hover:bg-emerald-100 disabled:cursor-not-allowed disabled:opacity-45 dark:border-emerald-800/60 dark:bg-emerald-950/35 dark:text-emerald-300 dark:hover:bg-emerald-950/60"
              >
                <Check className="h-3.5 w-3.5" />
                <span>Počisti samo potrjene ({confirmedCount})</span>
              </button>
            </div>

            <div className="mt-4 flex items-center justify-between border-t border-slate-200/80 pt-3 dark:border-slate-800">
              <span className="text-[11px] text-slate-400 dark:text-zinc-500">
                Nepovratno zavrže le nepotrjene osnutke z mize.
              </span>
              <button
                type="button"
                onClick={() => {
                  clearAllDocuments();
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-red-300 bg-red-600 px-3 py-1.5 text-[11px] font-semibold text-white transition-colors hover:bg-red-700 dark:border-red-800 dark:bg-red-700 dark:hover:bg-red-600"
              >
                <Trash2 className="h-3 w-3" />
                <span>Vseeno počisti celotno mizo</span>
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
