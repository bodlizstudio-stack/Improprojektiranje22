"use client";

import {
  AlertTriangle,
  Calculator,
  CalendarClock,
  Check,
  CheckCircle2,
  Download,
  FileCheck2,
  Hourglass,
  Loader2,
  Pencil,
  PenTool,
  RefreshCw,
  X,
} from "lucide-react";
import { useEffect, useState } from "react";
import { DocumentFilenameField } from "@/components/document-filename-field";
import { FilenameRuleModal } from "@/components/filename-rule-modal";
import {
  formatElapsedSeconds,
  useDocumentStore,
} from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import { HANDWRITING_PRECISION_MODEL } from "@/lib/ai/types";
import {
  checkInvoiceMath,
  computeDatumA,
  computeMesecObracuna,
  findSuspiciousYearInDescription,
  formatSuspiciousYearWarning,
  GENERIC_HANDWRITING_DESCRIPTION_WARNING,
  generateDocumentFilename,
  getActiveFilenameOptions,
  getCurrencySymbol,
  isGenericHandwritingDescription,
  isInvoiceType,
  isOutgoingDocumentType,
  isOwnCompanyName,
  isValidSlovenianDate,
  normalizeCurrencyCode,
  OWN_COMPANY_RECIPIENT_WARNING,
  VALUTE_DOKUMENTOV,
  VRSTE_DOKUMENTOV,
  type DocumentMetadata,
  type ValutaDokumenta,
  type VrstaDokumenta,
} from "@/lib/schemas/document";
import {
  extractSafeFileExtension,
  getMimeTypeForFileName,
  isCadFileName,
  isImageFileName,
  isTextExtractableFileName,
} from "@/lib/security/pdf-validator";
import { getBrowserFileBytes } from "@/lib/storage/browser-storage";

function parseNumberInput(value: string): number | null {
  const cleaned = value.trim().replace(",", ".");
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? Math.round(num * 100) / 100 : null;
}

export function MetadataEditor() {
  const { showToast } = useToast();
  const {
    selectedDocument,
    companies,
    filenameRule,
    storageMode,
    updateDocumentMetadata,
    confirmDocument,
    saveConfirmedDocumentChanges,
    reanalyzeDocument,
  } = useDocumentStore();

  const [submitError, setSubmitError] = useState<string | null>(null);
  const [confirmFlash, setConfirmFlash] = useState(false);
  const [ruleModalOpen, setRuleModalOpen] = useState(false);
  const [isEditingConfirmed, setIsEditingConfirmed] = useState(false);
  const [confirmedDraft, setConfirmedDraft] = useState<DocumentMetadata | null>(
    null
  );
  const [savingConfirmed, setSavingConfirmed] = useState(false);
  const [saveSuccessMessage, setSaveSuccessMessage] = useState<string | null>(
    null
  );
  const [nowMs, setNowMs] = useState(() => Date.now());

  const isSelectedProcessing = selectedDocument?.status === "processing";
  useEffect(() => {
    if (!isSelectedProcessing) return;
    setNowMs(Date.now());
    const id = setInterval(() => {
      setNowMs(Date.now());
    }, 1000);
    return () => clearInterval(id);
  }, [isSelectedProcessing]);

  useEffect(() => {
    setSubmitError(null);
    setConfirmFlash(false);
    setIsEditingConfirmed(false);
    setConfirmedDraft(null);
    setSavingConfirmed(false);
    setSaveSuccessMessage(null);
  }, [selectedDocument?.uid]);

  useEffect(() => {
    setSubmitError(null);
    if (selectedDocument?.status !== "confirmed") {
      setIsEditingConfirmed(false);
      setConfirmedDraft(null);
    }
  }, [selectedDocument?.status]);

  if (!selectedDocument) {
    return (
      <div className="flex h-full min-h-[360px] flex-col items-center justify-center rounded-xl border border-slate-200/80 bg-white p-6 text-center dark:border-slate-800 dark:bg-[#111113] lg:min-h-0">
        <FileCheck2 className="mb-3 h-9 w-9 text-slate-300 dark:text-zinc-700" />
        <p className="text-sm font-medium text-slate-600 dark:text-zinc-300">
          Urejevalnik metapodatkov
        </p>
        <p className="mt-1 max-w-xs text-xs text-slate-400 dark:text-zinc-500">
          Po nalaganju dokumenta boste tukaj pregledali podatke ter potrdili ali prenesli preimenovano datoteko.
        </p>
      </div>
    );
  }

  const isConfirmed = selectedDocument.status === "confirmed";
  const isConfirmedEditing =
    isConfirmed && isEditingConfirmed && confirmedDraft !== null;
  const isConfirmedLocked = isConfirmed && !isConfirmedEditing;
  const meta = isConfirmedEditing ? confirmedDraft : selectedDocument.metadata;
  const isInvoice = isInvoiceType(meta.vrstaDokumenta);
  const isOutgoing = isOutgoingDocumentType(meta.vrstaDokumenta);
  const currencyCode = normalizeCurrencyCode(meta.valuta);
  const currencySymbol = getCurrencySymbol(currencyCode);
  const mathCheck = checkInvoiceMath(meta.neto, meta.ddv, meta.bruto);
  const dateValid = isValidSlovenianDate(meta.datumPrejema);
  const documentDateValid =
    !meta.datumDokumenta || isValidSlovenianDate(meta.datumDokumenta);
  const naslovnikIsOwnCompany = isOwnCompanyName(meta.naslovnik, companies);
  const suspiciousYear = findSuspiciousYearInDescription(
    meta.vrstaStoritve,
    meta.datumPrejema
  );
  const genericHandwritingDesc = isGenericHandwritingDescription(
    meta.vrstaDokumenta,
    meta.vrstaStoritve
  );
  const activeFilenameOptions = getActiveFilenameOptions(filenameRule);
  const liveFilename = generateDocumentFilename(meta, activeFilenameOptions);

  const isFieldUncertain = (field: keyof DocumentMetadata): boolean => {
    if (field === "id") return meta.id < 1;
    if (field === "datumA") return !dateValid;
    if (
      field === "fileExtension" ||
      field === "imeDatotekePoMeri" ||
      field === "vkljuciVTerminskiPlan"
    ) {
      return false;
    }
    if (field === "datumPrejema" && !dateValid) return true;
    if (field === "datumDokumenta" && !documentDateValid) return true;
    if (field === "naslovnik" && naslovnikIsOwnCompany) return true;
    if (
      field === "vrstaStoritve" &&
      (suspiciousYear !== null || genericHandwritingDesc)
    ) {
      return true;
    }
    if (
      (field === "neto" || field === "ddv" || field === "bruto") &&
      !mathCheck.valid
    ) {
      return true;
    }
    return (
      selectedDocument.missingFields.includes(field) ||
      Boolean(selectedDocument.uncertainFields?.includes(field)) ||
      selectedDocument.confidence[field] === "low"
    );
  };

  const inputClass = (field: keyof DocumentMetadata, extra = "") =>
    `mt-1 w-full rounded-md border px-2.5 py-1.5 text-xs transition-colors focus:outline-none ${
      isConfirmedLocked
        ? "cursor-not-allowed border-slate-200/80 bg-slate-100/70 text-slate-600 dark:border-slate-800 dark:bg-zinc-900/70 dark:text-zinc-400"
        : isFieldUncertain(field)
        ? "border-amber-400 bg-amber-50/70 text-[#0F172A] ring-1 ring-amber-400/25 focus:border-amber-500 dark:border-amber-500/80 dark:bg-amber-950/30 dark:text-[#FAFAFA] dark:ring-amber-500/20"
        : "border-slate-200/80 bg-[#F8FAFC] text-[#0F172A] focus:border-[#0F766E] focus:bg-white dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
    } ${extra}`;

  const FieldLabel = ({
    htmlFor,
    label,
    field,
  }: {
    htmlFor: string;
    label: string;
    field: keyof DocumentMetadata;
  }) => (
    <label
      htmlFor={htmlFor}
      className="flex items-center justify-between text-[11px] font-medium text-slate-500 dark:text-zinc-400"
    >
      <span>{label}</span>
      {isFieldUncertain(field) && (
        <span
          title="Manjkajoče ali negotovo polje"
          className="inline-flex items-center gap-0.5 text-[10px] font-semibold text-amber-600 dark:text-amber-400"
        >
          <AlertTriangle className="h-2.5 w-2.5" />
          Preveri
        </span>
      )}
    </label>
  );

  const applyFieldPatch = (patch: Partial<DocumentMetadata>) => {
    if (isConfirmedLocked) return;
    if (isConfirmedEditing) {
      setConfirmedDraft((prev) => {
        if (!prev) return prev;
        const next: DocumentMetadata = { ...prev, ...patch };
        if (patch.datumPrejema !== undefined) {
          next.datumA = computeDatumA(patch.datumPrejema);
          next.mesecObracuna = computeMesecObracuna(patch.datumPrejema);
        }
        if (patch.podjetje !== undefined && patch.sifraPodjetja === undefined) {
          const matched = companies.find(
            (c) =>
              c.name.trim().toUpperCase() ===
              patch.podjetje!.trim().toUpperCase()
          );
          if (matched) {
            next.sifraPodjetja = matched.code;
          }
        } else if (
          patch.sifraPodjetja !== undefined &&
          patch.podjetje === undefined
        ) {
          next.sifraPodjetja = patch.sifraPodjetja;
          const trimmedCode = patch.sifraPodjetja.trim().toUpperCase();
          if (trimmedCode) {
            const matchedByCode = companies.find(
              (c) => c.code.trim().toUpperCase() === trimmedCode
            );
            if (matchedByCode) {
              next.podjetje = matchedByCode.name;
            }
          }
        }
        if (next.vrstaDokumenta === "POŠTA" || next.vrstaDokumenta === "DOPIS") {
          next.stInterneFakture = "";
          next.stDobaviteljeveFakture = "";
        } else if (
          next.vrstaDokumenta === "P_RAČUN" &&
          (patch.stDobaviteljeveFakture !== undefined ||
            patch.vrstaDokumenta === "P_RAČUN") &&
          (!prev.stInterneFakture.trim() ||
            prev.stInterneFakture === prev.stDobaviteljeveFakture)
        ) {
          next.stInterneFakture = next.stDobaviteljeveFakture;
        }
        return next;
      });
      return;
    }
    updateDocumentMetadata(selectedDocument.uid, patch);
  };

  const handleStartEditingConfirmed = () => {
    setSubmitError(null);
    setSaveSuccessMessage(null);
    setConfirmedDraft({ ...selectedDocument.metadata });
    setIsEditingConfirmed(true);
  };

  const handleCancelEditingConfirmed = () => {
    setSubmitError(null);
    setIsEditingConfirmed(false);
    setConfirmedDraft(null);
  };

  const handleSaveConfirmedChanges = async () => {
    if (!confirmedDraft || savingConfirmed) return;
    setSubmitError(null);
    setSavingConfirmed(true);
    try {
      const res = await saveConfirmedDocumentChanges(
        selectedDocument.uid,
        confirmedDraft
      );
      if (!res.ok) {
        setSubmitError(res.error ?? "Shranjevanje sprememb ni uspelo.");
        return;
      }
      const savedId = confirmedDraft.id;
      setIsEditingConfirmed(false);
      setConfirmedDraft(null);
      setSaveSuccessMessage(`Spremembe za dokument #${savedId} so shranjene.`);
      showToast({
        title: "Spremembe shranjene",
        description: `Dokument #${savedId} je posodobljen.`,
        tone: "success",
      });
    } finally {
      setSavingConfirmed(false);
    }
  };

  const handleConfirm = () => {
    setSubmitError(null);
    const res = confirmDocument(selectedDocument.uid);
    if (!res.ok) {
      const msg = res.error ?? "Preverite vnesene podatke.";
      setSubmitError(msg);
      showToast({
        title: "Potrditev ni mogoča",
        description: msg,
        tone: "warning",
      });
      return;
    }
    setConfirmFlash(true);
    setTimeout(() => setConfirmFlash(false), 1800);
    showToast({
      title: `Dokument #${selectedDocument.metadata.id} potrjen`,
      description: selectedDocument.metadata.naslovnik || selectedDocument.originalFileName,
      tone: "success",
      durationMs: 2600,
    });
  };

  const handleDownloadRenamedPdf = async () => {
    const triggerDownload = (blob: Blob) => {
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = liveFilename;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    };

    if (selectedDocument.file) {
      triggerDownload(selectedDocument.file);
      return;
    }
    if (selectedDocument.fileBytes) {
      triggerDownload(
        new Blob([selectedDocument.fileBytes.slice()], {
          type: getMimeTypeForFileName(liveFilename),
        })
      );
      return;
    }
    if (storageMode === "browser") {
      const stored = await getBrowserFileBytes(selectedDocument.uid);
      if (stored) {
        triggerDownload(
          new Blob([stored.bytes.slice()], {
            type: stored.mimeType || getMimeTypeForFileName(liveFilename),
          })
        );
        return;
      }
      setSubmitError(
        "Datoteka ni več na voljo v pomnilniku brskalnika. Naložite jo znova."
      );
      return;
    }
    if (selectedDocument.dbId) {
      const anchor = document.createElement("a");
      anchor.href = `/api/documents/${encodeURIComponent(
        selectedDocument.dbId
      )}/pdf?download=1`;
      anchor.download = liveFilename;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
    }
  };

  const handleFixBruto = () => {
    if (isConfirmedLocked) return;
    if (meta.neto !== null && meta.ddv !== null) {
      applyFieldPatch({
        bruto: Math.round((meta.neto + meta.ddv) * 100) / 100,
      });
    }
  };

  const fileNameForType =
    selectedDocument.originalFileName || meta.fileExtension || "";
  const docExt = extractSafeFileExtension(fileNameForType);
  const isPdfDoc = !docExt || docExt === ".pdf";
  const isImageDoc = isImageFileName(fileNameForType);
  const isTextExtractableDoc = isTextExtractableFileName(fileNameForType);
  const isCadDoc = isCadFileName(fileNameForType);
  const isDxfDoc = docExt === ".dxf";
  const isEmptyDoc = selectedDocument.fileBytes
    ? selectedDocument.fileBytes.byteLength === 0
    : selectedDocument.file
    ? selectedDocument.file.size === 0
    : selectedDocument.fileSizeBytes === 0;
  const canRunAi =
    !isEmptyDoc && (isPdfDoc || isImageDoc || isTextExtractableDoc);
  const canReanalyzeHandwriting = !isEmptyDoc && (isPdfDoc || isImageDoc);
  const isManualTechnical =
    selectedDocument.provider === "manual" &&
    !isEmptyDoc &&
    !isPdfDoc &&
    !isImageDoc &&
    (isCadDoc || !isTextExtractableDoc);

  const isBusy =
    selectedDocument.status === "queued" ||
    selectedDocument.status === "processing";
  const showReanalyze = canRunAi;
  const processingStatusText =
    selectedDocument.processingLabel ||
    (selectedDocument.status === "processing"
      ? "AI analiza v teku..."
      : "Čaka v čakalni vrsti...");
  const baseVisibleWarnings = isManualTechnical
    ? selectedDocument.warnings.filter(
        (w) =>
          !w.startsWith("Tehnična datoteka") && !w.startsWith("Binarni DXF")
      )
    : selectedDocument.status === "error" && selectedDocument.error
    ? selectedDocument.warnings.filter((w) => w !== selectedDocument.error)
    : selectedDocument.warnings;
  const visibleWarnings = baseVisibleWarnings.filter((w) => {
    if (naslovnikIsOwnCompany && w === OWN_COMPANY_RECIPIENT_WARNING) {
      return false;
    }
    if (
      suspiciousYear !== null &&
      w === formatSuspiciousYearWarning(suspiciousYear)
    ) {
      return false;
    }
    if (genericHandwritingDesc && w === GENERIC_HANDWRITING_DESCRIPTION_WARNING) {
      return false;
    }
    return true;
  });

  return (
    <div className="flex h-full flex-col overflow-hidden rounded-xl border border-slate-200/80 bg-white dark:border-slate-800 dark:bg-[#111113]">
      <div className="flex items-center justify-between gap-2 border-b border-slate-200/80 px-3.5 py-2 dark:border-slate-800">
        <div className="flex min-w-0 items-center gap-2">
          <h2 className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
            Metapodatki
          </h2>
          {selectedDocument.providerLabel && (
            <span className="truncate text-[11px] text-slate-400 dark:text-zinc-500">
              · {selectedDocument.providerLabel}
            </span>
          )}
        </div>

        <div className="flex shrink-0 items-center gap-1.5">
          {!isConfirmedLocked && showReanalyze && (
            <button
              type="button"
              disabled={isBusy}
              onClick={() => reanalyzeDocument(selectedDocument.uid)}
              title="Znova pošlji dokument v AI analizo"
              className="inline-flex items-center gap-1 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] disabled:opacity-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300"
            >
              <RefreshCw
                className={`h-3 w-3 ${isBusy ? "animate-spin" : ""}`}
              />
              <span>{isBusy ? "Berem..." : "Ponovi AI"}</span>
            </button>
          )}
          {!isConfirmedLocked && canReanalyzeHandwriting && (
            <button
              type="button"
              disabled={isBusy}
              onClick={() =>
                reanalyzeDocument(selectedDocument.uid, {
                  modelOverride: HANDWRITING_PRECISION_MODEL,
                  handwritingMode: true,
                  forceVision: true,
                })
              }
              title="Enkratno ponovi analizo za ta dokument z natančnejšim modelom (gemini-2.5-flash) brez spremembe nastavitev"
              className="inline-flex items-center gap-1 rounded-md border border-amber-200/90 bg-amber-50/70 px-2 py-1 text-[11px] font-medium text-amber-800 transition-colors hover:border-amber-300 hover:bg-amber-100/70 disabled:opacity-50 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-300 dark:hover:bg-amber-950/60"
            >
              {isBusy ? (
                <Loader2 className="h-3 w-3 animate-spin" />
              ) : (
                <PenTool className="h-3 w-3" />
              )}
              <span className="hidden sm:inline">
                {isBusy ? "Berem rokopis..." : "Ponovi za rokopis"}
              </span>
            </button>
          )}
          {selectedDocument.status === "error" && (
            <span className="inline-flex items-center gap-1 rounded-full bg-red-50 px-2 py-0.5 text-[10px] font-semibold text-red-700 dark:bg-red-950/50 dark:text-red-300">
              Napaka AI
            </span>
          )}
          {selectedDocument.status === "manual" && (
            <span className="inline-flex items-center gap-1 rounded-full bg-violet-50 px-2 py-0.5 text-[10px] font-semibold text-violet-700 dark:bg-violet-950/50 dark:text-violet-300">
              Ročni vnos
            </span>
          )}
          {selectedDocument.status === "confirmed" && (
            <>
              <span className="inline-flex items-center gap-1 rounded-full bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700 dark:bg-emerald-950/40 dark:text-emerald-300">
                <CheckCircle2 className="h-3 w-3" />
                {isConfirmedEditing ? "Urejanje" : "Potrjeno"}
              </span>
              {isConfirmedLocked && (
                <button
                  type="button"
                  onClick={handleStartEditingConfirmed}
                  title="Odkleni in uredi potrjen dokument"
                  className="inline-flex items-center gap-1 rounded-md border border-[#0F766E]/40 bg-[#0F766E]/10 px-2 py-1 text-[11px] font-semibold text-[#0F766E] transition-colors hover:bg-[#0F766E]/15 dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF] dark:hover:bg-[#14B8A6]/25"
                >
                  <Pencil className="h-3 w-3" />
                  <span>Uredi dokument</span>
                </button>
              )}
            </>
          )}
        </div>
      </div>

      <div className="quiet-scroll flex-1 space-y-2.5 overflow-y-auto px-3.5 py-3">
        {selectedDocument.status === "error" && (
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-red-200/90 bg-red-50/80 px-3 py-2 text-[11px] font-medium text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
            <div className="flex min-w-0 flex-1 items-start gap-2">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-red-600 dark:text-red-400" />
              <span>
                {selectedDocument.error ||
                  "AI analiza dokumenta ni uspela. Poskusite znova."}
              </span>
            </div>
            {canRunAi && (
              <button
                type="button"
                disabled={isBusy}
                onClick={() => reanalyzeDocument(selectedDocument.uid)}
                className="inline-flex shrink-0 items-center gap-1 rounded-md border border-red-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-red-700 transition-colors hover:bg-red-100/70 disabled:opacity-50 dark:border-red-800/70 dark:bg-[#09090B] dark:text-red-200 dark:hover:bg-red-950/60"
              >
                <RefreshCw className={`h-3 w-3 ${isBusy ? "animate-spin" : ""}`} />
                <span>{isBusy ? "Berem..." : "Ponovi AI"}</span>
              </button>
            )}
          </div>
        )}
        {isManualTechnical && (
          <div className="flex items-start gap-2 rounded-lg border border-violet-200/80 bg-violet-50/70 px-3 py-2 text-[11px] font-medium text-violet-900 dark:border-violet-800/60 dark:bg-violet-950/35 dark:text-violet-200">
            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-violet-600 dark:text-violet-400" />
            <span>
              {isDxfDoc
                ? "Binarni DXF načrt – AI branje ni mogoče, vnesite naslovnika in kratek opis."
                : "Tehnična datoteka (npr. DXF/DWG) – AI branje ni mogoče, vnesite naslovnika in kratek opis."}
            </span>
          </div>
        )}
        {selectedDocument.status === "queued" && (
          <div className="flex items-center gap-2 rounded-lg border border-indigo-200/80 bg-indigo-50/70 px-3 py-1.5 text-[11px] font-medium text-indigo-800 dark:border-indigo-900/60 dark:bg-indigo-950/35 dark:text-indigo-200">
            <Hourglass className="h-3.5 w-3.5 shrink-0" />
            <span>{processingStatusText}</span>
          </div>
        )}

        {selectedDocument.status === "processing" && (
          <div className="flex items-center justify-between gap-2 rounded-lg border border-sky-200/80 bg-sky-50/70 px-3 py-1.5 text-[11px] font-medium text-sky-800 dark:border-sky-900/60 dark:bg-sky-950/35 dark:text-sky-200">
            <div className="flex items-center gap-2">
              <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin" />
              <span>{processingStatusText}</span>
            </div>
            <span className="font-mono text-[11px] font-semibold tabular-nums">
              {formatElapsedSeconds(
                selectedDocument.processingStartedAt ?? nowMs,
                nowMs
              )}
            </span>
          </div>
        )}

        {(selectedDocument.hasHandwriting || selectedDocument.handwritingNote) && (
          <div className="flex flex-col gap-2 rounded-lg border border-amber-200/90 bg-amber-50/60 p-2.5 text-[11px] text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/30 dark:text-amber-200">
            <div className="flex items-start gap-2">
              <PenTool className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <div className="min-w-0 flex-1">
                <p className="font-semibold">
                  Zaznan rokopis ali ročni pripisi
                </p>
                {selectedDocument.handwritingNote && (
                  <p className="mt-0.5 leading-snug opacity-90">
                    {selectedDocument.handwritingNote}
                  </p>
                )}
              </div>
            </div>
            {!isConfirmedLocked && (
              <div className="flex items-center justify-end">
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() =>
                    reanalyzeDocument(selectedDocument.uid, {
                      modelOverride: HANDWRITING_PRECISION_MODEL,
                      handwritingMode: true,
                      forceVision: true,
                    })
                  }
                  className="inline-flex items-center gap-1 rounded-md border border-amber-300/80 bg-white px-2 py-1 text-[10px] font-semibold text-amber-900 transition-colors hover:bg-amber-100/60 disabled:opacity-50 dark:border-amber-700/70 dark:bg-[#09090B] dark:text-amber-200 dark:hover:bg-amber-950/60"
                >
                  <RefreshCw className="h-2.5 w-2.5" />
                  <span>Ponovi za rokopis (natančnejši model)</span>
                </button>
              </div>
            )}
          </div>
        )}

        {naslovnikIsOwnCompany && (
          <div
            role="alert"
            className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200"
          >
            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
            <span>{OWN_COMPANY_RECIPIENT_WARNING}</span>
          </div>
        )}

        {suspiciousYear !== null && (
          <div
            role="alert"
            className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200"
          >
            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
            <span>{formatSuspiciousYearWarning(suspiciousYear)}</span>
          </div>
        )}

        {genericHandwritingDesc && (
          <div
            role="alert"
            className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200"
          >
            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
            <span>{GENERIC_HANDWRITING_DESCRIPTION_WARNING}</span>
          </div>
        )}

        {visibleWarnings.length > 0 && (
          <div className="space-y-1.5 rounded-lg border border-amber-200/90 bg-amber-50/70 p-2.5 text-[11px] text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200">
            {visibleWarnings.map((warn, i) => (
              <div key={i} className="flex items-start gap-1.5">
                <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
                <span>{warn}</span>
              </div>
            ))}
            {!mathCheck.valid && meta.neto !== null && meta.ddv !== null && (
              <button
                type="button"
                onClick={handleFixBruto}
                className="inline-flex items-center gap-1 rounded bg-amber-200/80 px-2 py-0.5 text-[10px] font-semibold text-amber-950 hover:bg-amber-300 dark:bg-amber-800/60 dark:text-amber-100"
              >
                <Calculator className="h-3 w-3" />
                Nastavi bruto na {(meta.neto + meta.ddv).toFixed(2)} {currencySymbol}
              </button>
            )}
          </div>
        )}

        {/* Vrstica 1: ID + Datum prejema + Datum izdaje + Mesec */}
        <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-4">
          <div>
            <FieldLabel htmlFor="meta-id" label="ID" field="id" />
            <input
              id="meta-id"
              type="number"
              min={1}
              disabled={isConfirmedLocked}
              value={meta.id}
              onChange={(e) =>
                applyFieldPatch({
                  id: Math.max(1, Number(e.target.value) || 1),
                })
              }
              className={inputClass("id", "font-mono font-semibold")}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-datum"
              label="Datum prejema"
              field="datumPrejema"
            />
            <input
              id="meta-datum"
              type="text"
              disabled={isConfirmedLocked}
              value={meta.datumPrejema}
              placeholder="12.11.2026"
              onChange={(e) =>
                applyFieldPatch({
                  datumPrejema: e.target.value,
                })
              }
              className={inputClass("datumPrejema", "font-mono")}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-datum-dokumenta"
              label={
                isOutgoing ? "Izdano dne (datum izdaje)" : "Datum dokumenta"
              }
              field="datumDokumenta"
            />
            <input
              id="meta-datum-dokumenta"
              type="text"
              disabled={isConfirmedLocked}
              value={meta.datumDokumenta ?? ""}
              placeholder="DD.MM.LLLL"
              title={
                isOutgoing
                  ? "Datum izdaje izhodnega dokumenta (v imenu datoteke: _izdano dne DD.MM.LLLL; v Excelu: DATUM DOKUMENTA)"
                  : "Datum dokumenta oz. izdaje (v Excelu: DATUM DOKUMENTA)"
              }
              onChange={(e) =>
                applyFieldPatch({
                  datumDokumenta: e.target.value,
                })
              }
              className={inputClass("datumDokumenta", "font-mono")}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-mesec"
              label="Mesec"
              field="mesecObracuna"
            />
            <input
              id="meta-mesec"
              type="text"
              readOnly
              title={`DATUM A.: ${
                meta.datumA || computeDatumA(meta.datumPrejema) || "—"
              }`}
              value={meta.mesecObracuna}
              className="mt-1 w-full rounded-md border border-slate-200/80 bg-slate-100/70 px-2.5 py-1.5 font-mono text-xs text-slate-500 dark:border-slate-800 dark:bg-zinc-900 dark:text-zinc-400"
            />
          </div>
        </div>

        {/* Vrstica 2: Vrsta + Podjetje + Šifra */}
        <div className="grid grid-cols-12 gap-2.5">
          <div className="col-span-4">
            <FieldLabel
              htmlFor="meta-vrsta"
              label="Vrsta"
              field="vrstaDokumenta"
            />
            <select
              id="meta-vrsta"
              disabled={isConfirmedLocked}
              value={meta.vrstaDokumenta}
              onChange={(e) =>
                applyFieldPatch({
                  vrstaDokumenta: e.target.value as VrstaDokumenta,
                })
              }
              className={inputClass("vrstaDokumenta", "font-semibold")}
            >
              {VRSTE_DOKUMENTOV.map((vrsta) => (
                <option key={vrsta} value={vrsta}>
                  {vrsta}
                </option>
              ))}
            </select>
          </div>

          <div className="col-span-6">
            <FieldLabel
              htmlFor="meta-podjetje"
              label="Podjetje"
              field="podjetje"
            />
            <select
              id="meta-podjetje"
              disabled={isConfirmedLocked}
              value={meta.podjetje}
              onChange={(e) =>
                applyFieldPatch({
                  podjetje: e.target.value,
                })
              }
              className={inputClass("podjetje")}
            >
              {meta.podjetje &&
                !companies.some(
                  (c) =>
                    c.name.trim().toUpperCase() ===
                    meta.podjetje.trim().toUpperCase()
                ) && (
                  <option value={meta.podjetje}>
                    {meta.sifraPodjetja ? `${meta.sifraPodjetja} — ` : ""}
                    {meta.podjetje}
                  </option>
                )}
              {companies.map((c) => (
                <option key={c.code} value={c.name}>
                  {c.code} — {c.name}
                </option>
              ))}
            </select>
          </div>

          <div className="col-span-2">
            <FieldLabel
              htmlFor="meta-sifra"
              label="Šifra"
              field="sifraPodjetja"
            />
            <input
              id="meta-sifra"
              type="text"
              maxLength={64}
              disabled={isConfirmedLocked}
              value={meta.sifraPodjetja}
              onChange={(e) =>
                applyFieldPatch({ sifraPodjetja: e.target.value })
              }
              className={inputClass("sifraPodjetja", "text-center font-mono font-semibold")}
            />
          </div>
        </div>

        {/* Vrstica 3: Številki faktur */}
        <div className="grid grid-cols-2 gap-2.5">
          <div>
            <FieldLabel
              htmlFor="meta-int-fakt"
              label="Št. interne fakture"
              field="stInterneFakture"
            />
            <input
              id="meta-int-fakt"
              type="text"
              disabled={isConfirmedLocked || !isInvoice}
              value={meta.stInterneFakture}
              placeholder={isInvoice ? "IR-2026-089" : "—"}
              onChange={(e) =>
                applyFieldPatch({
                  stInterneFakture: e.target.value,
                })
              }
              className={inputClass(
                "stInterneFakture",
                !isInvoice ? "cursor-not-allowed opacity-45" : "font-mono"
              )}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-dob-fakt"
              label="Št. dobaviteljeve fakture"
              field="stDobaviteljeveFakture"
            />
            <input
              id="meta-dob-fakt"
              type="text"
              disabled={isConfirmedLocked || !isInvoice}
              value={meta.stDobaviteljeveFakture}
              placeholder={isInvoice ? "412/3" : "—"}
              onChange={(e) =>
                applyFieldPatch({
                  stDobaviteljeveFakture: e.target.value,
                })
              }
              className={inputClass(
                "stDobaviteljeveFakture",
                !isInvoice ? "cursor-not-allowed opacity-45" : "font-mono"
              )}
            />
          </div>
        </div>

        <div>
          <FieldLabel
            htmlFor="meta-naslovnik"
            label="Naslovnik / Pošiljatelj"
            field="naslovnik"
          />
          <input
            id="meta-naslovnik"
            type="text"
            disabled={isConfirmedLocked}
            value={meta.naslovnik}
            placeholder="OBČINA LJUBLJANA ali GEO-MERITVE D.O.O."
            onChange={(e) =>
              applyFieldPatch({
                naslovnik: e.target.value.toUpperCase(),
              })
            }
            className={inputClass("naslovnik", "uppercase")}
          />
        </div>

        <div>
          <FieldLabel
            htmlFor="meta-storitev"
            label="Vrsta storitve / Zadeva"
            field="vrstaStoritve"
          />
          <textarea
            id="meta-storitev"
            rows={2}
            disabled={isConfirmedLocked}
            value={meta.vrstaStoritve}
            placeholder="Kratek opis storitve ali zadeve"
            onChange={(e) =>
              applyFieldPatch({
                vrstaStoritve: e.target.value.toUpperCase(),
              })
            }
            className={inputClass("vrstaStoritve", "resize-none uppercase")}
          />
        </div>

        {/* Vrstica 6: Neto + DDV + Bruto + Valuta */}
        <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-[1fr_1fr_1fr_5.5rem]">
          <div>
            <FieldLabel
              htmlFor="meta-neto"
              label={`Neto (${currencySymbol})`}
              field="neto"
            />
            <input
              id="meta-neto"
              type="number"
              step="0.01"
              min="0"
              disabled={isConfirmedLocked}
              value={meta.neto ?? ""}
              placeholder="0.00"
              onChange={(e) =>
                applyFieldPatch({
                  neto: parseNumberInput(e.target.value),
                })
              }
              className={inputClass("neto", "font-mono")}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-ddv"
              label={`DDV (${currencySymbol})`}
              field="ddv"
            />
            <input
              id="meta-ddv"
              type="number"
              step="0.01"
              min="0"
              disabled={isConfirmedLocked}
              value={meta.ddv ?? ""}
              placeholder="0.00"
              onChange={(e) =>
                applyFieldPatch({
                  ddv: parseNumberInput(e.target.value),
                })
              }
              className={inputClass("ddv", "font-mono")}
            />
          </div>

          <div>
            <FieldLabel
              htmlFor="meta-bruto"
              label={`Bruto (${currencySymbol})`}
              field="bruto"
            />
            <input
              id="meta-bruto"
              type="number"
              step="0.01"
              min="0"
              disabled={isConfirmedLocked}
              value={meta.bruto ?? ""}
              placeholder="0.00"
              onChange={(e) =>
                applyFieldPatch({
                  bruto: parseNumberInput(e.target.value),
                })
              }
              className={inputClass("bruto", "font-mono font-semibold")}
            />
          </div>

          <div>
            <FieldLabel htmlFor="meta-valuta" label="Valuta" field="valuta" />
            <select
              id="meta-valuta"
              disabled={isConfirmedLocked}
              value={currencyCode}
              onChange={(e) =>
                applyFieldPatch({
                  valuta: e.target.value as ValutaDokumenta,
                })
              }
              className={inputClass("valuta", "font-mono font-semibold")}
            >
              {VALUTE_DOKUMENTOV.map((valuta) => (
                <option key={valuta} value={valuta}>
                  {valuta} ({getCurrencySymbol(valuta)})
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-2.5 pt-0.5">
          <label
            className={`flex items-center gap-2 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 ${
              isConfirmedLocked ? "cursor-not-allowed opacity-70" : "cursor-pointer"
            }`}
          >
            <input
              type="checkbox"
              disabled={isConfirmedLocked}
              checked={meta.placano === "plačano"}
              onChange={(e) =>
                applyFieldPatch({
                  placano: e.target.checked ? "plačano" : "",
                })
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E] disabled:cursor-not-allowed"
            />
            <span>Plačano</span>
          </label>

          <label
            className={`flex items-center gap-2 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 ${
              isConfirmedLocked ? "cursor-not-allowed opacity-70" : "cursor-pointer"
            }`}
          >
            <input
              type="checkbox"
              disabled={isConfirmedLocked}
              checked={meta.zalozenaSredstva === "založena sredstva"}
              onChange={(e) =>
                applyFieldPatch({
                  zalozenaSredstva: e.target.checked
                    ? "založena sredstva"
                    : "",
                })
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E] disabled:cursor-not-allowed"
            />
            <span>Založena sredstva</span>
          </label>
        </div>

        <label
          className={`flex items-center gap-2 rounded-md border px-2.5 py-1.5 text-xs transition-colors ${
            meta.vkljuciVTerminskiPlan
              ? "border-[#0F766E]/45 bg-[#0F766E]/[0.06] font-medium text-[#0F766E] dark:border-[#14B8A6]/45 dark:bg-[#14B8A6]/10 dark:text-[#2DD4BF]"
              : "border-slate-200/80 bg-[#F8FAFC] text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300"
          } ${isConfirmedLocked ? "cursor-not-allowed opacity-70" : "cursor-pointer"}`}
        >
          <input
            type="checkbox"
            disabled={isConfirmedLocked}
            checked={Boolean(meta.vkljuciVTerminskiPlan)}
            onChange={(e) =>
              applyFieldPatch({
                vkljuciVTerminskiPlan: e.target.checked,
              })
            }
            className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E] disabled:cursor-not-allowed"
          />
          <CalendarClock className="h-3.5 w-3.5 shrink-0 opacity-85" />
          <span>Dodaj v terminski plan</span>
        </label>
      </div>

      {/* Pripeta spodnja vrstica: Predogled imena + Potrdi + Prenesi PDF */}
      <div className="sticky bottom-0 shrink-0 border-t border-slate-200/80 bg-white/95 p-3 backdrop-blur dark:border-slate-800 dark:bg-[#111113]/95">
        <div className="mb-2">
          <DocumentFilenameField
            meta={meta}
            filenameOptions={activeFilenameOptions}
            disabled={isConfirmedLocked}
            onChange={(nextCustomName) =>
              applyFieldPatch({ imeDatotekePoMeri: nextCustomName })
            }
          />
          <div className="mt-1 flex justify-end">
            <button
              type="button"
              onClick={() => setRuleModalOpen(true)}
              className="text-[11px] font-medium text-[#0F766E] hover:underline dark:text-[#2DD4BF]"
            >
              Uredi pravilo
            </button>
          </div>
        </div>

        <FilenameRuleModal
          open={ruleModalOpen}
          onClose={() => setRuleModalOpen(false)}
        />

        {selectedDocument.archiveState &&
          selectedDocument.archiveState !== "idle" && (
            <div
              className={`mb-2 rounded-md border px-2.5 py-1.5 text-[11px] ${
                selectedDocument.archiveState === "saved"
                  ? "border-emerald-200/80 bg-emerald-50/70 text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-300"
                  : selectedDocument.archiveState === "saving"
                  ? "border-sky-200/80 bg-sky-50/70 text-sky-800 dark:border-sky-900/60 dark:bg-sky-950/35 dark:text-sky-300"
                  : "border-amber-200/80 bg-amber-50/70 text-amber-800 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-300"
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-1 font-medium">
                <span>{selectedDocument.archiveSummary}</span>
                {selectedDocument.localArchiveRelPath && (
                  <span className="truncate font-mono text-[10px] opacity-80">
                    {selectedDocument.localArchiveRelPath}
                  </span>
                )}
              </div>
              {selectedDocument.archiveWarnings &&
                selectedDocument.archiveWarnings.length > 0 && (
                  <p className="mt-0.5 text-[10px] leading-snug opacity-90">
                    {selectedDocument.archiveWarnings.join(" ")}
                  </p>
                )}
            </div>
          )}

        {saveSuccessMessage && (
          <div
            role="status"
            className="mb-2 flex items-center justify-between gap-2 rounded-md border border-emerald-200/80 bg-emerald-50 px-2.5 py-1.5 text-[11px] font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-200"
          >
            <span className="inline-flex items-center gap-1.5">
              <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
              {saveSuccessMessage}
            </span>
            <button
              type="button"
              onClick={() => setSaveSuccessMessage(null)}
              aria-label="Zapri obvestilo"
              className="rounded p-0.5 hover:bg-emerald-100 dark:hover:bg-emerald-900/40"
            >
              <X className="h-3 w-3" />
            </button>
          </div>
        )}

        {submitError && (
          <p
            role="alert"
            className="mb-2 rounded-md border border-red-200/80 bg-red-50 px-2.5 py-1.5 text-[11px] font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
          >
            {submitError}
          </p>
        )}

        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
          {isConfirmedEditing ? (
            <>
              <button
                type="button"
                disabled={savingConfirmed}
                onClick={() => void handleSaveConfirmedChanges()}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                {savingConfirmed ? (
                  <>
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    <span>Shranjujem...</span>
                  </>
                ) : (
                  <>
                    <Check className="h-3.5 w-3.5" />
                    <span>Shrani spremembe</span>
                  </>
                )}
              </button>

              <button
                type="button"
                disabled={savingConfirmed}
                onClick={handleCancelEditingConfirmed}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-200/80 bg-white px-3 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-slate-50 disabled:opacity-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:hover:bg-zinc-900"
              >
                <X className="h-3.5 w-3.5 text-slate-500 dark:text-zinc-400" />
                <span>Prekliči urejanje</span>
              </button>
            </>
          ) : isConfirmedLocked ? (
            <>
              <button
                type="button"
                onClick={handleStartEditingConfirmed}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-[#0F766E]/40 bg-[#0F766E]/10 px-3 py-2 text-xs font-semibold text-[#0F766E] transition-colors hover:bg-[#0F766E]/15 dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF] dark:hover:bg-[#14B8A6]/25"
              >
                <Pencil className="h-3.5 w-3.5" />
                <span>Uredi dokument</span>
              </button>

              <button
                type="button"
                onClick={() => void handleDownloadRenamedPdf()}
                title={
                  isPdfDoc
                    ? "Prenesi preimenovan PDF v mapo Prenosi (Downloads)"
                    : "Prenesi preimenovano datoteko v mapo Prenosi (Downloads)"
                }
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-200/80 bg-white px-3 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-slate-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:hover:bg-zinc-900"
              >
                <Download className="h-3.5 w-3.5 text-slate-500 dark:text-zinc-400" />
                <span>
                  {isPdfDoc ? "Prenesi preimenovan PDF" : "Prenesi datoteko"}
                </span>
              </button>
            </>
          ) : (
            <>
              <button
                type="button"
                onClick={handleConfirm}
                title="Potrdi dokument in skoči na naslednjega (Ctrl + Enter)"
                className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-2 text-xs font-semibold text-white transition-all duration-200 ease-out hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                {confirmFlash ? (
                  <>
                    <Check className="h-3.5 w-3.5" />
                    <span>Potrjeno</span>
                  </>
                ) : (
                  <>
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    <span>Potrdi dokument</span>
                    <kbd className="ml-0.5 hidden rounded bg-white/15 px-1 py-0.5 font-mono text-[9px] font-medium text-white/90 sm:inline-block dark:bg-black/15 dark:text-[#09090B]/80">
                      Ctrl+↵
                    </kbd>
                  </>
                )}
              </button>

              <button
                type="button"
                onClick={() => void handleDownloadRenamedPdf()}
                title={
                  isPdfDoc
                    ? "Prenesi preimenovan PDF v mapo Prenosi (Downloads)"
                    : "Prenesi preimenovano datoteko v mapo Prenosi (Downloads)"
                }
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-200/80 bg-white px-3 py-2 text-xs font-medium text-[#0F172A] transition-colors hover:bg-slate-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:hover:bg-zinc-900"
              >
                <Download className="h-3.5 w-3.5 text-slate-500 dark:text-zinc-400" />
                <span>
                  {isPdfDoc ? "Prenesi preimenovan PDF" : "Prenesi datoteko"}
                </span>
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}
