"use client";

import {
  AlertCircle,
  AlertTriangle,
  Archive,
  Calendar,
  Check,
  CheckCheck,
  CheckCircle2,
  FileSpreadsheet,
  Loader2,
  RefreshCw,
  RotateCcw,
  Trash2,
  Upload,
  Wand2,
  X,
} from "lucide-react";
import { useRef, useState } from "react";
import { ClearDeskModal } from "@/components/dashboard/clear-desk-modal";
import { FilenameRuleModal } from "@/components/filename-rule-modal";
import {
  getDocumentAttentionReason,
  useDocumentStore,
} from "@/context/document-store";
import { useToast } from "@/context/toast-store";

export function BatchDateBar() {
  const { showToast } = useToast();
  const {
    documents,
    companies,
    batchReceiptDateIso,
    useUniformBatchDate,
    setBatchReceiptDateIso,
    setUseUniformBatchDate,
    applyBatchDateToUnconfirmed,
    linkedExcel,
    linkingExcel,
    linkedExcelError,
    setLinkedExcelError,
    importExistingExcel,
    clearLinkedExcel,
    appendingToLinkedExcel,
    appendConfirmedRowsToLinkedExcel,
    confirmedDocuments,
    filenameRule,
    storageMode,
    resetFilenameRule,
    bulkConfirmState,
    confirmAllDocuments,
    dismissBulkConfirmSummary,
    zipExporting,
    zipExportError,
    setZipExportError,
    downloadWorkspaceZip,
    clearConfirmedFromDesk,
    selectDocument,
  } = useDocumentStore();

  const [appliedCount, setAppliedCount] = useState<number | null>(null);
  const [ruleModalOpen, setRuleModalOpen] = useState(false);
  const [clearModalOpen, setClearModalOpen] = useState(false);
  const [confirmAllWarningOpen, setConfirmAllWarningOpen] = useState(false);
  const excelInputRef = useRef<HTMLInputElement | null>(null);

  const unconfirmedCount = documents.filter(
    (d) => d.status !== "confirmed"
  ).length;
  const confirmedOnDeskCount = documents.length - unconfirmedCount;
  const readyUnconfirmedDocs = documents.filter(
    (d) =>
      d.status !== "confirmed" &&
      d.status !== "queued" &&
      d.status !== "processing"
  );
  const readyToConfirmCount = readyUnconfirmedDocs.length;
  const attentionDocs = readyUnconfirmedDocs.filter(
    (d) => getDocumentAttentionReason(d, companies) !== null
  );
  const completeDocs = readyUnconfirmedDocs.filter(
    (d) => getDocumentAttentionReason(d, companies) === null
  );
  const exportableCount = documents.filter(
    (d) => d.status !== "queued" && d.status !== "processing"
  ).length;

  const handleClearDeskClick = () => {
    if (documents.length === 0 || bulkConfirmState?.running) return;
    setClearModalOpen(true);
  };

  const handleConfirmAllClick = () => {
    if (readyToConfirmCount === 0 || bulkConfirmState?.running) return;
    if (attentionDocs.length > 0) {
      setConfirmAllWarningOpen(true);
      return;
    }
    void confirmAllDocuments();
  };

  const isCustomRule =
    filenameRule.mode === "custom" && filenameRule.template.trim().length > 0;

  const handleApplyAll = () => {
    const count = applyBatchDateToUnconfirmed();
    setAppliedCount(count);
    setTimeout(() => setAppliedCount(null), 1800);
    if (count > 0) {
      showToast({
        title: "Datum paketa posodobljen",
        description: `Uporabljen na ${count} nepotrjenih dokumentih.`,
        tone: "info",
        durationMs: 2400,
      });
    }
  };

  const handleExcelSelected = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    const nextId = await importExistingExcel(file);
    if (nextId !== null) {
      showToast({
        title: "Excel evidenca povezana",
        description: `${file.name} · naslednji ID #${nextId}`,
        tone: "success",
      });
    }
  };

  return (
    <div className="space-y-1.5">
      <input
        ref={excelInputRef}
        type="file"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        className="sr-only"
        tabIndex={-1}
        onChange={handleExcelSelected}
      />

      <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-2 rounded-lg border border-slate-200/80 bg-white px-3 py-1.5 dark:border-slate-800 dark:bg-[#111113]">
        <div className="flex flex-wrap items-center gap-2.5">
          {/* 1. Datum prejema paketa */}
          <div className="flex flex-wrap items-center gap-2">
            <Calendar className="h-3.5 w-3.5 text-slate-400 dark:text-zinc-500" />
            <label
              htmlFor="batch-receipt-date"
              className="text-xs font-medium text-slate-600 dark:text-zinc-300"
            >
              Datum paketa
            </label>
            <input
              id="batch-receipt-date"
              type="date"
              value={batchReceiptDateIso}
              onChange={(e) => setBatchReceiptDateIso(e.target.value)}
              className="rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2 py-1 font-mono text-[11px] font-medium text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
            />
            <label className="flex cursor-pointer items-center gap-1.5 text-[11px] text-slate-600 dark:text-zinc-400">
              <input
                type="checkbox"
                checked={useUniformBatchDate}
                onChange={(e) => setUseUniformBatchDate(e.target.checked)}
                className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
              />
              <span>Enoten datum</span>
            </label>
            <button
              type="button"
              disabled={unconfirmedCount === 0}
              onClick={handleApplyAll}
              title="Uporabi izbrani datum na vseh nepotrjenih dokumentih"
              className="inline-flex items-center gap-1 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] disabled:cursor-not-allowed disabled:opacity-40 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:text-[#2DD4BF]"
            >
              {appliedCount !== null ? (
                <>
                  <Check className="h-3 w-3 text-emerald-600 dark:text-emerald-400" />
                  <span>({appliedCount})</span>
                </>
              ) : (
                <span>Uporabi</span>
              )}
            </button>
          </div>

          <span className="hidden h-4 w-px bg-slate-200/80 dark:bg-slate-800 sm:inline-block" />

          {/* 2. Uvoz obstoječega Excela */}
          <div className="flex items-center gap-1.5">
            {linkedExcel ? (
              <>
              <div className="inline-flex items-center gap-1.5 rounded-md border border-emerald-200/80 bg-emerald-50/70 px-2 py-1 text-[11px] font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-300">
                <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                <span
                  className="max-w-[260px] truncate"
                  title={
                    linkedExcel.issueDateColumnLetter
                      ? `${linkedExcel.fileName} — ${
                          linkedExcel.willAddIssueDateColumn
                            ? `Dodan bo nov stolpec ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} (${linkedExcel.issueDateColumnLetter})`
                            : `Stolpec ${linkedExcel.issueDateColumnHeader || "DATUM DOKUMENTA"} najden (${linkedExcel.issueDateColumnLetter})`
                        }`
                      : linkedExcel.fileName
                  }
                >
                  {linkedExcel.existingRows} vrstic · ID{" "}
                  <strong className="font-mono">{linkedExcel.nextId}</strong>
                  {linkedExcel.issueDateColumnLetter && (
                    <span className="ml-1 font-mono text-[10px] opacity-85">
                      {linkedExcel.willAddIssueDateColumn
                        ? `· +${linkedExcel.issueDateColumnLetter}`
                        : `· ${linkedExcel.issueDateColumnLetter}`}
                    </span>
                  )}
                </span>
                <button
                  type="button"
                  disabled={linkingExcel}
                  onClick={() => excelInputRef.current?.click()}
                  title="Zamenjaj Excel datoteko"
                  className="rounded p-0.5 hover:bg-emerald-100 dark:hover:bg-emerald-900/50"
                >
                  {linkingExcel ? (
                    <Loader2 className="h-3 w-3 animate-spin" />
                  ) : (
                    <RefreshCw className="h-3 w-3" />
                  )}
                </button>
                <button
                  type="button"
                  onClick={clearLinkedExcel}
                  title="Odstrani povezani Excel"
                  className="rounded p-0.5 hover:bg-red-100 hover:text-red-700 dark:hover:bg-red-900/40 dark:hover:text-red-300"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
              <button
                type="button"
                disabled={
                  appendingToLinkedExcel || confirmedDocuments.length === 0
                }
                onClick={async () => {
                  const res = await appendConfirmedRowsToLinkedExcel();
                  if (res.ok) {
                    showToast({
                      title: "Dodano v obstoječi Excel",
                      description: `${res.count ?? 0} vrstic uspešno dopisanih.`,
                      tone: "success",
                    });
                  } else if (res.error) {
                    showToast({
                      title: "Dodajanje v Excel ni uspelo",
                      description: res.error,
                      tone: "error",
                    });
                  }
                }}
                title="Dopiše potrjene vrstice na konec naloženega Excela in ga prenese"
                className="inline-flex items-center gap-1.5 rounded-md border border-[#0F766E]/40 bg-[#0F766E]/10 px-2.5 py-1 text-[11px] font-semibold text-[#0F766E] transition-colors hover:bg-[#0F766E]/15 disabled:cursor-not-allowed disabled:opacity-45 dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF] dark:hover:bg-[#14B8A6]/25"
              >
                {appendingToLinkedExcel ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                )}
                <span>Dodaj podatke v obstoječi Excel</span>
              </button>
              </>
            ) : (
              <button
                type="button"
                disabled={linkingExcel}
                onClick={() => excelInputRef.current?.click()}
                title="Uvozi obstoječo Excel evidenco za nadaljevanje ID-ja"
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] disabled:opacity-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:text-[#2DD4BF]"
              >
                {linkingExcel ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Upload className="h-3.5 w-3.5 text-slate-400" />
                )}
                <span>{linkingExcel ? "Berem Excel..." : "Uvozi Excel"}</span>
              </button>
            )}
          </div>
        </div>

        {/* 3. Skupinski ukazi + Pravilo poimenovanja */}
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            disabled={
              readyToConfirmCount === 0 || Boolean(bulkConfirmState?.running)
            }
            onClick={handleConfirmAllClick}
            title={
              storageMode === "browser"
                ? "Zaporedno shrani vse obdelane nepotrjene dokumente v evidenco v brskalniku (pripravljeno za prenos v Prenosi)"
                : "Zaporedno shrani vse obdelane nepotrjene dokumente v evidenco in lokalni arhiv"
            }
            className="inline-flex items-center gap-1.5 rounded-md bg-[#0F766E] px-3 py-1 text-[11px] font-semibold text-white shadow-sm transition-all duration-200 ease-out hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-45 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
          >
            {bulkConfirmState?.running ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                <span>
                  {bulkConfirmState.current}/{bulkConfirmState.total}
                </span>
              </>
            ) : (
              <>
                <CheckCheck className="h-3.5 w-3.5" />
                <span>Potrdi vse ({readyToConfirmCount})</span>
              </>
            )}
          </button>

          <button
            type="button"
            disabled={exportableCount === 0 || zipExporting}
            onClick={async () => {
              const res = await downloadWorkspaceZip();
              if (res.ok) {
                showToast({
                  title: "ZIP arhiv pripravljen",
                  description: `${res.fileName || "ZIP"} (${res.count ?? exportableCount} datotek)`,
                  tone: "success",
                  durationMs: 3000,
                });
              } else if (res.error) {
                showToast({
                  title: "ZIP prenos ni uspel",
                  description: res.error,
                  tone: "error",
                  durationMs: 4200,
                });
              }
            }}
            title="Prenesi vse pregledane in preimenovane datoteke iz trenutnega paketa v eni ZIP datoteki"
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] disabled:cursor-not-allowed disabled:opacity-45 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:hover:text-[#2DD4BF]"
          >
            {zipExporting ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                <span>Pripravljam ZIP...</span>
              </>
            ) : (
              <>
                <Archive className="h-3.5 w-3.5 text-slate-500 dark:text-zinc-400" />
                <span>Prenesi vse preimenovane (ZIP)</span>
              </>
            )}
          </button>

          <button
            type="button"
            disabled={
              documents.length === 0 || Boolean(bulkConfirmState?.running)
            }
            onClick={handleClearDeskClick}
            title={
              storageMode === "browser"
                ? "Počisti dokumente z Delovne mize (potrjeni dokumenti ostanejo shranjeni v brskalniku do izvoza ali čiščenja)"
                : "Počisti dokumente z Delovne mize in sprosti pomnilnik (datoteke v evidenci in lokalnem arhivu ostanejo nedotaknjene)"
            }
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-slate-600 transition-colors hover:border-red-300 hover:bg-red-50/70 hover:text-red-700 disabled:cursor-not-allowed disabled:opacity-45 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:border-red-900/60 dark:hover:bg-red-950/35 dark:hover:text-red-300"
          >
            <Trash2 className="h-3.5 w-3.5" />
            <span>Počisti mizo</span>
          </button>

          <span
            title={`Trenutno na mizi: ${documents.length} datotek (${confirmedOnDeskCount} potrjenih)`}
            className="rounded-md bg-slate-100 px-2 py-1 font-mono text-[10px] font-medium text-slate-600 dark:bg-zinc-900 dark:text-zinc-400"
          >
            Na mizi: {confirmedOnDeskCount}/{documents.length}
          </span>

          <span className="hidden h-4 w-px bg-slate-200/80 dark:bg-slate-800 sm:inline-block" />

          <button
            type="button"
            onClick={() => setRuleModalOpen(true)}
            title="Pravilo poimenovanja in shranjevanja datotek"
            className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] font-medium transition-colors ${
              isCustomRule
                ? "border-[#0F766E]/40 bg-[#0F766E]/10 text-[#0F766E] dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                : "border-slate-200/80 bg-[#F8FAFC] text-slate-600 hover:border-[#0F766E]/50 hover:text-[#0F766E] dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:text-[#2DD4BF]"
            }`}
          >
            <Wand2 className="h-3 w-3" />
            <span className="max-w-[160px] truncate">
              {isCustomRule ? "Poimenovanje: Po meri" : "Poimenovanje: Privzeto"}
            </span>
          </button>

          {isCustomRule && (
            <button
              type="button"
              onClick={resetFilenameRule}
              title="Ponastavi poimenovanje na privzeto (INPRO GROUP)"
              className="rounded-md border border-slate-200/80 p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:border-slate-800 dark:hover:bg-zinc-800 dark:hover:text-zinc-200"
            >
              <RotateCcw className="h-3 w-3" />
            </button>
          )}
        </div>
      </div>

      {bulkConfirmState && (
        <div
          className={`flex flex-wrap items-center justify-between gap-2 rounded-lg border px-3 py-1.5 text-[11px] font-medium ${
            bulkConfirmState.running
              ? "border-sky-200/80 bg-sky-50/70 text-sky-800 dark:border-sky-900/60 dark:bg-sky-950/35 dark:text-sky-200"
              : bulkConfirmState.failed > 0
              ? "border-amber-200/80 bg-amber-50/80 text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200"
              : "border-emerald-200/80 bg-emerald-50/70 text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-300"
          }`}
        >
          <div className="flex min-w-0 flex-1 flex-col gap-0.5">
            <div className="flex items-center gap-1.5">
              {bulkConfirmState.running ? (
                <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin" />
              ) : bulkConfirmState.failed > 0 ? (
                <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
              ) : (
                <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
              )}
              <span>
                {bulkConfirmState.running
                  ? `Potrjujem ${bulkConfirmState.current} / ${bulkConfirmState.total} ...`
                  : bulkConfirmState.failed > 0
                  ? `Skupinsko potrjevanje končano: potrjenih ${bulkConfirmState.succeeded} / ${bulkConfirmState.total} · napak: ${bulkConfirmState.failed}`
                  : storageMode === "browser"
                  ? `Uspešno potrjenih ${bulkConfirmState.succeeded} / ${bulkConfirmState.total} dokumentov in shranjenih v brskalniku (pripravljeno za prenos v Prenosi).`
                  : `Uspešno potrjenih ${bulkConfirmState.succeeded} / ${bulkConfirmState.total} dokumentov in shranjenih v evidenco ter arhiv.`}
              </span>
            </div>

            {!bulkConfirmState.running && bulkConfirmState.errors.length > 0 && (
              <div className="pl-5 text-[10px] font-normal opacity-90">
                {bulkConfirmState.errors.slice(0, 3).map((errItem) => (
                  <p key={`${errItem.id}-${errItem.fileName}`}>
                    • #{errItem.id} ({errItem.fileName}): {errItem.reason}
                  </p>
                ))}
                {bulkConfirmState.errors.length > 3 && (
                  <p>• ... in še {bulkConfirmState.errors.length - 3} napak.</p>
                )}
              </div>
            )}
          </div>

          {!bulkConfirmState.running && (
            <div className="flex items-center gap-1.5">
              {bulkConfirmState.succeeded > 0 && confirmedOnDeskCount > 0 && (
                <button
                  type="button"
                  onClick={() => clearConfirmedFromDesk()}
                  className="inline-flex items-center gap-1 rounded-md border border-emerald-300/80 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-800 transition-colors hover:bg-emerald-100/70 dark:border-emerald-800/70 dark:bg-[#09090B] dark:text-emerald-300 dark:hover:bg-emerald-950/60"
                >
                  <Trash2 className="h-3 w-3" />
                  <span>Počisti potrjene z mize</span>
                </button>
              )}
              <button
                type="button"
                onClick={dismissBulkConfirmSummary}
                aria-label="Zapri povzetek potrjevanja"
                className="rounded p-0.5 hover:bg-black/5 dark:hover:bg-white/10"
              >
                <X className="h-3 w-3" />
              </button>
            </div>
          )}
        </div>
      )}

      {zipExportError && (
        <div
          role="alert"
          className="flex items-center justify-between gap-2 rounded-lg border border-red-200/80 bg-red-50 px-3 py-1.5 text-[11px] font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
        >
          <div className="flex items-center gap-1.5">
            <AlertCircle className="h-3.5 w-3.5 shrink-0" />
            <span>{zipExportError}</span>
          </div>
          <button
            type="button"
            onClick={() => setZipExportError(null)}
            aria-label="Zapri opozorilo"
            className="rounded p-0.5 hover:bg-red-100 dark:hover:bg-red-900/40"
          >
            <X className="h-3 w-3" />
          </button>
        </div>
      )}

      {linkedExcelError && (
        <div
          role="alert"
          className="flex items-center justify-between gap-2 rounded-lg border border-red-200/80 bg-red-50 px-3 py-1.5 text-[11px] font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
        >
          <div className="flex items-center gap-1.5">
            <AlertCircle className="h-3.5 w-3.5 shrink-0" />
            <span>{linkedExcelError}</span>
          </div>
          <button
            type="button"
            onClick={() => setLinkedExcelError(null)}
            aria-label="Zapri opozorilo"
            className="rounded p-0.5 hover:bg-red-100 dark:hover:bg-red-900/40"
          >
            <X className="h-3 w-3" />
          </button>
        </div>
      )}

      <FilenameRuleModal
        open={ruleModalOpen}
        onClose={() => setRuleModalOpen(false)}
      />

      <ClearDeskModal
        open={clearModalOpen}
        onClose={() => setClearModalOpen(false)}
      />

      {confirmAllWarningOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="confirm-all-warning-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]"
        >
          <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-5 shadow-xl dark:border-slate-800 dark:bg-[#111113]">
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <div className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-amber-100 text-amber-700 dark:bg-amber-950/60 dark:text-amber-300">
                  <AlertTriangle className="h-4 w-4" />
                </div>
                <div>
                  <h3
                    id="confirm-all-warning-title"
                    className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                  >
                    Opozorilo pred skupinskim potrjevanjem
                  </h3>
                  <p className="mt-1.5 text-xs leading-relaxed text-slate-600 dark:text-zinc-300">
                    Pozor:{" "}
                    <strong>{attentionDocs.length} dokumentov</strong> ima
                    oznako <span className="font-mono font-semibold">NEZNANO</span>{" "}
                    ali še čaka na ročni vnos. Ali želite vseeno potrditi
                    pripravljene dokumente ali jih najprej pregledati?
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setConfirmAllWarningOpen(false)}
                aria-label="Zapri opozorilo"
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-zinc-800"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-3 space-y-1 rounded-lg border border-amber-200/80 bg-amber-50/70 px-3 py-2 text-[11px] text-amber-950 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200">
              {attentionDocs.slice(0, 4).map((doc) => (
                <p key={doc.uid} className="truncate">
                  • <strong className="font-mono">#{doc.metadata.id}</strong> ·{" "}
                  {doc.originalFileName} —{" "}
                  <span className="font-semibold">
                    {getDocumentAttentionReason(doc, companies)}
                  </span>
                </p>
              ))}
              {attentionDocs.length > 4 && (
                <p className="opacity-85">
                  • ... in še {attentionDocs.length - 4} dokumentov.
                </p>
              )}
            </div>

            <div className="mt-5 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                autoFocus
                onClick={() => {
                  const firstAttention = attentionDocs[0];
                  if (firstAttention) {
                    selectDocument(firstAttention.uid);
                  }
                  setConfirmAllWarningOpen(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300/90 bg-amber-50 px-3.5 py-2 text-xs font-semibold text-amber-950 transition-colors hover:bg-amber-100 dark:border-amber-800/60 dark:bg-amber-950/40 dark:text-amber-200 dark:hover:bg-amber-950/70"
              >
                <span>Najprej preglej</span>
              </button>

              <button
                type="button"
                disabled={completeDocs.length === 0}
                onClick={() => {
                  setConfirmAllWarningOpen(false);
                  void confirmAllDocuments({ onlyComplete: true });
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-45 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                <CheckCheck className="h-3.5 w-3.5" />
                <span>Potrdi samo popolne ({completeDocs.length})</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
