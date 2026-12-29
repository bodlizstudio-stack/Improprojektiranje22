"use client";

import {
  AlertCircle,
  ArrowUpDown,
  CalendarClock,
  CheckCircle2,
  Copy,
  Download,
  FileSpreadsheet,
  Loader2,
  Plus,
  Sparkles,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { WorkspaceDocument } from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import type { AllowedGeminiModel } from "@/lib/ai/types";
import { formatExcelSizeMb } from "@/lib/client-excel";
import {
  buildTerminskiPlanDuplicateKey,
  buildTerminskiPlanWorkbook,
  normalizeIgorDate,
  normalizeIgorOpis,
  normalizeIgorTime,
  normalizeTerminskiPlanTip,
  sortTerminskiPlanItems,
  TERMINSKI_PLAN_TIPS,
  type TerminskiPlanExportLayout,
  type TerminskiPlanItem,
  type TerminskiPlanTip,
} from "@/lib/excel-terminski-plan";
import {
  generateDocumentFilename,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import {
  deleteBrowserFileBytes,
  getBrowserFileBytes,
  saveBrowserFileBytes,
  TERMINSKI_PLAN_EXCEL_IDB_UID,
} from "@/lib/storage/browser-storage";
import {
  appendItemsToExistingTerminskiPlanExcel,
  inspectExistingTerminskiPlanExcel,
  type ExistingTerminskiPlanMeta,
} from "@/lib/terminski-plan-excel-client";

export interface TerminskiPlanModalProps {
  open: boolean;
  onClose: () => void;
  selectedDocs: WorkspaceDocument[];
  allDocs: WorkspaceDocument[];
  geminiModel: AllowedGeminiModel;
  filenameOptions?: FilenameRenderOptions;
}

interface EditablePlanRow extends TerminskiPlanItem {
  rowUid: string;
  forceIncludeDuplicate: boolean;
}

function makeRowUid(): string {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
    return crypto.randomUUID();
  }
  return `tp-row-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;
}

function triggerExcelDownload(bytes: Uint8Array | ArrayBuffer, filename: string) {
  const arr =
    bytes instanceof Uint8Array
      ? (() => {
          const copy = new Uint8Array(bytes.byteLength);
          copy.set(bytes);
          return copy.buffer;
        })()
      : bytes;
  const blob = new Blob([arr], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function formatDuplicateNoun(count: number): string {
  const mod100 = count % 100;
  const mod10 = count % 10;
  if (mod100 === 1 || (mod10 === 1 && mod100 !== 11)) {
    return `${count} dvojnik preskočen`;
  }
  if (mod100 === 2 || (mod10 === 2 && mod100 !== 12)) {
    return `${count} dvojnika preskočena`;
  }
  if (
    mod100 === 3 ||
    mod100 === 4 ||
    ((mod10 === 3 || mod10 === 4) && mod100 !== 13 && mod100 !== 14)
  ) {
    return `${count} dvojniki preskočeni`;
  }
  return `${count} dvojnikov preskočenih`;
}

function formatNewRowsNoun(count: number): string {
  const mod100 = count % 100;
  const mod10 = count % 10;
  if (mod100 === 1 || (mod10 === 1 && mod100 !== 11)) {
    return `Dodana ${count} nova vrstica`;
  }
  if (mod100 === 2 || (mod10 === 2 && mod100 !== 12)) {
    return `Dodani ${count} novi vrstici`;
  }
  if (
    mod100 === 3 ||
    mod100 === 4 ||
    ((mod10 === 3 || mod10 === 4) && mod100 !== 13 && mod100 !== 14)
  ) {
    return `Dodane ${count} nove vrstice`;
  }
  return `Dodanih ${count} novih vrstic`;
}

export function TerminskiPlanModal({
  open,
  onClose,
  selectedDocs,
  allDocs,
  geminiModel,
  filenameOptions,
}: TerminskiPlanModalProps) {
  const { showToast } = useToast();

  const [scope, setScope] = useState<"selected" | "auto">("selected");
  const [targetMode, setTargetMode] = useState<"new" | "existing">("new");
  const [layout, setLayout] = useState<TerminskiPlanExportLayout>("extended");

  const [existingBytes, setExistingBytes] = useState<Uint8Array | null>(null);
  const [existingMeta, setExistingMeta] =
    useState<ExistingTerminskiPlanMeta | null>(null);
  const [loadingExistingFile, setLoadingExistingFile] = useState(false);
  const [existingFileError, setExistingFileError] = useState<string | null>(
    null
  );
  const [sortUnderHeader, setSortUnderHeader] = useState(false);

  const [analyzing, setAnalyzing] = useState(false);
  const [elapsedSeconds, setElapsedSeconds] = useState(0);
  const [analyzeError, setAnalyzeError] = useState<string | null>(null);
  const [analyzeWarning, setAnalyzeWarning] = useState<string | null>(null);
  const [hasAnalyzed, setHasAnalyzed] = useState(false);
  const [skippedDocsCount, setSkippedDocsCount] = useState(0);

  const [rows, setRows] = useState<EditablePlanRow[]>([]);
  const [downloading, setDownloading] = useState(false);

  const existingFileInputRef = useRef<HTMLInputElement | null>(null);
  const abortRef = useRef<AbortController | null>(null);
  const prevOpenRef = useRef(false);

  useEffect(() => {
    if (open && !prevOpenRef.current) {
      setScope(selectedDocs.length > 0 ? "selected" : "auto");
      setAnalyzeError(null);
    }
    prevOpenRef.current = open;
  }, [open, selectedDocs.length]);

  useEffect(() => {
    if (scope === "selected" && selectedDocs.length === 0 && allDocs.length > 0) {
      setScope("auto");
    }
  }, [scope, selectedDocs.length, allDocs.length]);

  // Ob prvem odprtju preveri, ali je v tej seji v IndexedDB že shranjen Igorjev .xlsx
  useEffect(() => {
    if (!open || existingBytes || existingMeta) return;
    let cancelled = false;
    void (async () => {
      const stored = await getBrowserFileBytes(TERMINSKI_PLAN_EXCEL_IDB_UID);
      if (cancelled || !stored || stored.bytes.byteLength === 0) return;
      try {
        const meta = await inspectExistingTerminskiPlanExcel(
          stored.bytes,
          stored.fileName
        );
        if (!cancelled) {
          setExistingBytes(stored.bytes);
          setExistingMeta(meta);
        }
      } catch {
        await deleteBrowserFileBytes(TERMINSKI_PLAN_EXCEL_IDB_UID);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [open, existingBytes, existingMeta]);

  useEffect(() => {
    if (!analyzing) {
      setElapsedSeconds(0);
      return;
    }
    const startedAt = Date.now();
    setElapsedSeconds(0);
    const id = setInterval(() => {
      setElapsedSeconds(
        Math.max(1, Math.floor((Date.now() - startedAt) / 1000))
      );
    }, 1000);
    return () => clearInterval(id);
  }, [analyzing]);

  const handleClose = useCallback(() => {
    if (downloading) return;
    if (abortRef.current) {
      abortRef.current.abort();
      abortRef.current = null;
    }
    setAnalyzing(false);
    onClose();
  }, [downloading, onClose]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        e.preventDefault();
        handleClose();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [open, handleClose]);

  const existingDuplicateKeys = useMemo(() => {
    if (targetMode !== "existing" || !existingMeta) {
      return new Set<string>();
    }
    return new Set(existingMeta.duplicateKeys);
  }, [targetMode, existingMeta]);

  const handleSelectTargetMode = (nextMode: "new" | "existing") => {
    setTargetMode(nextMode);
    setExistingFileError(null);
    if (nextMode === "existing") {
      setLayout("compact");
    } else {
      setLayout("extended");
    }
  };

  const handleExistingFilePicked = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0] ?? null;
    e.target.value = "";
    if (!file) return;

    setExistingFileError(null);
    setLoadingExistingFile(true);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const meta = await inspectExistingTerminskiPlanExcel(bytes, file.name);
      setExistingBytes(bytes);
      setExistingMeta(meta);
      setTargetMode("existing");
      setLayout("compact");
      // Surovi bajti gredo izključno v IndexedDB, NIKOLI v localStorage!
      await saveBrowserFileBytes(
        TERMINSKI_PLAN_EXCEL_IDB_UID,
        file.name,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        bytes
      );
      showToast({
        title: "Obstoječi Terminski plan povezan",
        description: `${meta.fileName} (${meta.existingRowCount} vrstic)`,
        tone: "success",
      });
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : "Branje obstoječe Excel datoteke ni uspelo.";
      setExistingFileError(msg);
      showToast({
        title: "Neveljavna Excel datoteka",
        description: msg,
        tone: "error",
      });
    } finally {
      setLoadingExistingFile(false);
    }
  };

  const handleClearExistingFile = async () => {
    setExistingBytes(null);
    setExistingMeta(null);
    setExistingFileError(null);
    setSortUnderHeader(false);
    await deleteBrowserFileBytes(TERMINSKI_PLAN_EXCEL_IDB_UID);
  };

  const handleAnalyze = async () => {
    const targetDocs = scope === "selected" ? selectedDocs : allDocs;
    if (targetDocs.length === 0 || analyzing) return;

    setAnalyzeError(null);
    setAnalyzeWarning(null);
    setAnalyzing(true);

    const controller = new AbortController();
    abortRef.current = controller;

    try {
      const docsPayload = targetDocs.map((doc) => ({
        id: doc.metadata.id,
        vrstaDokumenta: doc.metadata.vrstaDokumenta,
        datumDokumenta: doc.metadata.datumDokumenta ?? "",
        datumPrejema: doc.metadata.datumPrejema,
        naslovnik: doc.metadata.naslovnik,
        vrstaStoritve: doc.metadata.vrstaStoritve,
        podjetje: doc.metadata.podjetje,
        sifraPodjetja: doc.metadata.sifraPodjetja,
        bruto: doc.metadata.bruto,
        valuta: doc.metadata.valuta,
        placano: doc.metadata.placano,
        stDobaviteljeveFakture: doc.metadata.stDobaviteljeveFakture,
        stInterneFakture: doc.metadata.stInterneFakture,
        vkljuciVTerminskiPlan: Boolean(doc.metadata.vkljuciVTerminskiPlan),
        generatedFilename: generateDocumentFilename(
          doc.metadata,
          filenameOptions
        ),
        extractedTextPreview: doc.extractedTextPreview ?? "",
      }));

      const response = await fetch("/api/terminski-plan", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          docs: docsPayload,
          mode: scope,
          model: geminiModel,
        }),
        signal: controller.signal,
      });

      const data = (await response.json().catch(() => ({}))) as {
        ok?: boolean;
        items?: TerminskiPlanItem[];
        skippedCount?: number;
        warning?: string;
        error?: string;
      };

      if (!response.ok || !data.ok) {
        throw new Error(
          data.error || "Priprava terminskega plana z AI ni uspela."
        );
      }

      const nextRows: EditablePlanRow[] = (data.items ?? []).map((item) => ({
        ...item,
        status: item.status ?? "Odprto",
        rowUid: makeRowUid(),
        forceIncludeDuplicate: false,
      }));

      setRows(nextRows);
      setSkippedDocsCount(data.skippedCount ?? 0);
      setAnalyzeWarning(data.warning ?? null);
      setHasAnalyzed(true);

      if (nextRows.length === 0) {
        showToast({
          title: "Ni zaznanih rokov ali plačil",
          description:
            "Med pregledanimi dokumenti ni bilo novih rokov. Vrstico lahko dodate tudi ročno.",
          tone: "info",
        });
      }
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") {
        return;
      }
      const msg =
        err instanceof Error
          ? err.message
          : "Napaka pri pripravi terminskega plana.";
      setAnalyzeError(msg);
      showToast({
        title: "Analiza ni uspela",
        description: msg,
        tone: "error",
      });
    } finally {
      if (abortRef.current === controller) {
        abortRef.current = null;
      }
      setAnalyzing(false);
    }
  };

  const updateRow = (rowUid: string, patch: Partial<EditablePlanRow>) => {
    setRows((prev) =>
      prev.map((r) => (r.rowUid === rowUid ? { ...r, ...patch } : r))
    );
  };

  const handleAddEmptyRow = () => {
    setHasAnalyzed(true);
    setRows((prev) => [
      ...prev,
      {
        rowUid: makeRowUid(),
        sourceDocId: 0,
        opis: "",
        datum: "",
        ura: "",
        povzetek: "",
        tip: "Ostalo",
        podjetje: "INPRO GROUP D.O.O.",
        status: "Odprto",
        sourceFilename: "",
        forceIncludeDuplicate: false,
      },
    ]);
  };

  const handleDuplicateRow = (rowUid: string) => {
    setRows((prev) => {
      const idx = prev.findIndex((r) => r.rowUid === rowUid);
      if (idx === -1) return prev;
      const source = prev[idx]!;
      const clone: EditablePlanRow = {
        ...source,
        rowUid: makeRowUid(),
        forceIncludeDuplicate: true,
      };
      return [...prev.slice(0, idx + 1), clone, ...prev.slice(idx + 1)];
    });
  };

  const handleDeleteRow = (rowUid: string) => {
    setRows((prev) => prev.filter((r) => r.rowUid !== rowUid));
  };

  const handleSortPreviewRows = () => {
    setRows((prev) => sortTerminskiPlanItems(prev));
  };

  const rowSummary = useMemo(() => {
    let duplicateSkipped = 0;
    let exportableCount = 0;

    for (const row of rows) {
      if (!row.opis.trim()) continue;
      const isDup =
        targetMode === "existing" &&
        existingDuplicateKeys.has(buildTerminskiPlanDuplicateKey(row));
      if (isDup && !row.forceIncludeDuplicate) {
        duplicateSkipped += 1;
      } else {
        exportableCount += 1;
      }
    }

    return { duplicateSkipped, exportableCount };
  }, [rows, targetMode, existingDuplicateKeys]);

  const handleDownloadExcel = async () => {
    const validNonEmpty = rows.filter((r) => r.opis.trim().length > 0);
    if (validNonEmpty.length === 0) {
      setAnalyzeError("V tabeli ni nobene vrstice z opisom za izvoz.");
      return;
    }

    if (targetMode === "existing" && (!existingBytes || !existingMeta)) {
      setExistingFileError(
        "Najprej izberite Igorjev obstoječi Terminski plan (.xlsx)."
      );
      return;
    }

    setAnalyzeError(null);
    setDownloading(true);

    try {
      const normalizedRows: Array<{
        item: TerminskiPlanItem;
        forceIncludeDuplicate: boolean;
      }> = validNonEmpty.map((r) => ({
        forceIncludeDuplicate: r.forceIncludeDuplicate,
        item: {
          sourceDocId: r.sourceDocId,
          opis: normalizeIgorOpis(r.opis) || r.opis.trim().toUpperCase(),
          datum: normalizeIgorDate(r.datum),
          ura: normalizeIgorTime(r.ura),
          povzetek: r.povzetek.trim(),
          tip: normalizeTerminskiPlanTip(r.tip),
          podjetje: r.podjetje || "INPRO GROUP D.O.O.",
          status: r.status ?? "Odprto",
          sourceFilename: r.sourceFilename || "",
        },
      }));

      if (targetMode === "existing" && existingBytes && existingMeta) {
        let uiSkippedDuplicates = 0;
        const itemsForAppend: TerminskiPlanItem[] = [];

        for (const entry of normalizedRows) {
          const dupKey = buildTerminskiPlanDuplicateKey(entry.item);
          const isDup = existingDuplicateKeys.has(dupKey);
          if (isDup && !entry.forceIncludeDuplicate) {
            uiSkippedDuplicates += 1;
            continue;
          }
          itemsForAppend.push(entry.item);
        }

        const result = await appendItemsToExistingTerminskiPlanExcel({
          existingBytes,
          existingFileName: existingMeta.fileName,
          items: itemsForAppend,
          layout,
          sortUnderHeader,
          skipDuplicates: false,
          preferredSheetName: existingMeta.sheetName,
        });

        triggerExcelDownload(result.bytes, result.outputFileName);

        const totalSkipped = uiSkippedDuplicates + result.skippedDuplicatesCount;
        const toastTitle =
          totalSkipped > 0
            ? `${formatNewRowsNoun(result.addedCount)} v Terminski plan (${formatDuplicateNoun(totalSkipped)}).`
            : `${formatNewRowsNoun(result.addedCount)} v Terminski plan.`;

        showToast({
          title: toastTitle,
          description: result.outputFileName,
          tone: "success",
          durationMs: 5000,
        });
        return;
      }

      const itemsForNewWorkbook = normalizedRows.map((e) => e.item);
      const workbook = buildTerminskiPlanWorkbook(itemsForNewWorkbook, {
        layout,
      });
      const buffer = await workbook.xlsx.writeBuffer();
      const today = new Date().toISOString().slice(0, 10);
      const filename = `INPRO_GROUP_terminski_plan_${today}.xlsx`;

      triggerExcelDownload(buffer, filename);
      showToast({
        title: `Terminski plan je prenesen (${itemsForNewWorkbook.length} vrstic).`,
        description: filename,
        tone: "success",
        durationMs: 4200,
      });
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : "Generiranje Excel datoteke ni uspelo.";
      setAnalyzeError(msg);
      showToast({
        title: "Prenos Excela ni uspel",
        description: msg,
        tone: "error",
      });
    } finally {
      setDownloading(false);
    }
  };

  if (!open) return null;

  const docsCountForScope =
    scope === "selected" ? selectedDocs.length : allDocs.length;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="terminski-plan-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/55 p-3 backdrop-blur-[2px] sm:p-5"
    >
      <div className="flex max-h-[92vh] w-full max-w-[1260px] flex-col overflow-hidden rounded-xl border border-slate-200/90 bg-white shadow-2xl dark:border-slate-800 dark:bg-[#111113]">
        {/* Glava */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200/80 px-5 py-3.5 dark:border-slate-800">
          <div className="flex min-w-0 items-center gap-2.5">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#0F4C5C]/10 text-[#0F4C5C] dark:bg-teal-500/15 dark:text-teal-300">
              <CalendarClock className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="terminski-plan-modal-title"
                className="truncate text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
              >
                Terminski plan (po Igorjevem Excelu)
              </h2>
              <p className="truncate text-[11px] text-slate-500 dark:text-zinc-400">
                Jedrni format A: OPIS / ZADEVA · B: DATUM (UTC) · C: URA (tekst HH.MM) — predogled in urejanje pred prenosom
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={downloading}
            onClick={handleClose}
            aria-label="Zapri okno terminskega plana"
            className="rounded-lg p-1.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-600 disabled:opacity-50 dark:hover:bg-zinc-800 dark:hover:text-zinc-200"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Vsebina z lastnim drsnikom */}
        <div className="quiet-scroll flex-1 space-y-4 overflow-y-auto px-5 py-4">
          {/* Skriti input za obstoječi Igorjev .xlsx (vedno montiran v DOM!) */}
          <input
            ref={existingFileInputRef}
            type="file"
            accept=".xlsx,.xls"
            data-testid="tp-existing-file-input"
            onChange={(e) => void handleExistingFilePicked(e)}
            className="sr-only"
          />

          {/* KORAK 1: Hitre nastavitve */}
          <div className="rounded-xl border border-slate-200/80 bg-[#F8FAFC] p-4 dark:border-slate-800 dark:bg-[#09090B]">
            <div className="grid grid-cols-1 gap-3.5 lg:grid-cols-12">
              {/* 1. Obseg */}
              <div className="space-y-1.5 lg:col-span-4">
                <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
                  1. Obseg dokumentov
                </p>
                <div className="space-y-1.5">
                  <label
                    data-testid="tp-scope-selected"
                    className={`flex items-start gap-2 rounded-lg border px-3 py-2 text-xs transition-colors ${
                      selectedDocs.length === 0
                        ? "cursor-not-allowed border-slate-200/60 bg-slate-100/60 text-slate-400 dark:border-zinc-800/60 dark:bg-zinc-900/40 dark:text-zinc-500"
                        : scope === "selected"
                        ? "cursor-pointer border-[#0F766E] bg-white font-medium text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                        : "cursor-pointer border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                    }`}
                  >
                    <input
                      type="radio"
                      name="tp-scope"
                      disabled={selectedDocs.length === 0}
                      checked={scope === "selected"}
                      onChange={() => setScope("selected")}
                      className="mt-0.5 h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                    />
                    <span>
                      Samo obkljukani ({selectedDocs.length})
                    </span>
                  </label>

                  <label
                    data-testid="tp-scope-auto"
                    className={`flex cursor-pointer items-start gap-2 rounded-lg border px-3 py-2 text-xs transition-colors ${
                      scope === "auto"
                        ? "border-[#0F766E] bg-white font-medium text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                        : "border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                    }`}
                  >
                    <input
                      type="radio"
                      name="tp-scope"
                      checked={scope === "auto"}
                      onChange={() => setScope("auto")}
                      className="mt-0.5 h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                    />
                    <span className="leading-snug">
                      Vsi potrjeni dokumenti ({allDocs.length}) – AI sam izlušči plačila, roke, termine in poteke
                    </span>
                  </label>
                </div>
              </div>

              {/* 2. Ciljni Excel */}
              <div className="space-y-1.5 lg:col-span-5">
                <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
                  2. Ciljni Excel
                </p>
                <div className="space-y-1.5">
                  <label
                    data-testid="tp-target-new"
                    className={`flex cursor-pointer items-center gap-2 rounded-lg border px-3 py-2 text-xs transition-colors ${
                      targetMode === "new"
                        ? "border-[#0F766E] bg-white font-medium text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                        : "border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                    }`}
                  >
                    <input
                      type="radio"
                      name="tp-target"
                      checked={targetMode === "new"}
                      onChange={() => handleSelectTargetMode("new")}
                      className="h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                    />
                    <span>Ustvari nov Excel (.xlsx)</span>
                  </label>

                  <div
                    data-testid="tp-target-existing"
                    onClick={() => handleSelectTargetMode("existing")}
                    className={`rounded-lg border px-3 py-2 text-xs transition-colors ${
                      targetMode === "existing"
                        ? "border-[#0F766E] bg-white text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                        : "cursor-pointer border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                    }`}
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <label className="flex cursor-pointer items-center gap-2 font-medium">
                        <input
                          type="radio"
                          name="tp-target"
                          checked={targetMode === "existing"}
                          onChange={() => handleSelectTargetMode("existing")}
                          className="h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                        />
                        <span>Dodaj v obstoječi Igorjev Terminski plan (.xlsx)</span>
                      </label>

                      <button
                        type="button"
                        disabled={loadingExistingFile}
                        data-testid="tp-choose-existing-btn"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleSelectTargetMode("existing");
                          existingFileInputRef.current?.click();
                        }}
                        className="inline-flex items-center gap-1 rounded-md border border-[#0F766E]/40 bg-[#0F766E]/10 px-2.5 py-1 text-[11px] font-semibold text-[#0F766E] transition-colors hover:bg-[#0F766E]/15 dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                      >
                        {loadingExistingFile ? (
                          <Loader2 className="h-3 w-3 animate-spin" />
                        ) : (
                          <Upload className="h-3 w-3" />
                        )}
                        <span>
                          {existingMeta ? "Zamenjaj .xlsx" : "Izberi .xlsx"}
                        </span>
                      </button>
                    </div>

                    {existingMeta && (
                      <div
                        data-testid="tp-existing-meta"
                        className="mt-2 flex items-start justify-between gap-2 rounded-md border border-emerald-200/80 bg-emerald-50/70 px-2.5 py-1.5 text-[11px] text-emerald-900 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-200"
                      >
                        <div className="min-w-0 space-y-0.5">
                          <p className="truncate font-semibold">
                            {existingMeta.fileName} ({formatExcelSizeMb(existingMeta.fileSizeBytes)})
                          </p>
                          <p className="leading-snug opacity-90">
                            Prepoznanih {existingMeta.existingRowCount} vrstic · Zadnji datum:{" "}
                            <strong className="font-mono">
                              {existingMeta.lastDate || "—"}
                            </strong>{" "}
                            ·{" "}
                            {existingMeta.protectedTopRows > 0
                              ? `Zgornjih ${existingMeta.protectedTopRows} fiksnih vrstic ostane nedotaknjenih`
                              : "Brez zgornjih fiksnih vrstic"}
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            void handleClearExistingFile();
                          }}
                          title="Odstrani izbrano Excel datoteko"
                          aria-label="Odstrani izbrano Excel datoteko"
                          className="rounded p-0.5 text-emerald-700 hover:bg-emerald-200/60 dark:text-emerald-300 dark:hover:bg-emerald-900/50"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    )}

                    {existingFileError && (
                      <p
                        role="alert"
                        className="mt-2 rounded-md border border-red-200 bg-red-50 px-2.5 py-1.5 text-[11px] font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
                      >
                        {existingFileError}
                      </p>
                    )}
                  </div>
                </div>
              </div>

              {/* 3. Oblika + Akcija */}
              <div className="flex flex-col justify-between gap-2.5 lg:col-span-3">
                <div className="space-y-1.5">
                  <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-zinc-400">
                    3. Oblika stolpcev
                  </p>
                  <div className="space-y-1.5">
                    <label
                      data-testid="tp-layout-extended"
                      className={`flex cursor-pointer items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs transition-colors ${
                        layout === "extended"
                          ? "border-[#0F766E] bg-white font-medium text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                          : "border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                      }`}
                    >
                      <input
                        type="radio"
                        name="tp-layout"
                        checked={layout === "extended"}
                        onChange={() => setLayout("extended")}
                        className="h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                      />
                      <span className="truncate" title="Razširjen (A–C enako Igorju + D–I podrobnosti)">
                        Razširjen (A–C + D–I podrobnosti)
                      </span>
                    </label>

                    <label
                      data-testid="tp-layout-compact"
                      className={`flex cursor-pointer items-center gap-2 rounded-lg border px-2.5 py-1.5 text-xs transition-colors ${
                        layout === "compact"
                          ? "border-[#0F766E] bg-white font-medium text-[#0F172A] shadow-sm dark:border-[#14B8A6] dark:bg-[#111113] dark:text-[#FAFAFA]"
                          : "border-slate-200/80 bg-white/70 text-slate-700 hover:bg-white dark:border-zinc-800 dark:bg-[#111113]/60 dark:text-zinc-300"
                      }`}
                    >
                      <input
                        type="radio"
                        name="tp-layout"
                        checked={layout === "compact"}
                        onChange={() => setLayout("compact")}
                        className="h-3.5 w-3.5 text-[#0F766E] focus:ring-[#0F766E]"
                      />
                      <span>Kompaktni (samo A · B · C)</span>
                    </label>
                  </div>
                </div>

                <button
                  type="button"
                  data-testid="tp-analyze-btn"
                  disabled={analyzing || docsCountForScope === 0}
                  onClick={() => void handleAnalyze()}
                  className="inline-flex w-full items-center justify-center gap-2 rounded-lg bg-[#0F4C5C] px-3.5 py-2.5 text-xs font-semibold text-white shadow-sm transition-colors hover:bg-[#0B3945] disabled:cursor-not-allowed disabled:opacity-50 dark:bg-teal-700 dark:hover:bg-teal-600"
                >
                  {analyzing ? (
                    <>
                      <Loader2 className="h-4 w-4 shrink-0 animate-spin" />
                      <span className="tabular-nums">
                        AI pripravlja terminski plan · {elapsedSeconds} s ...
                      </span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="h-4 w-4 shrink-0" />
                      <span>Analiziraj in pripravi predogled</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>

          {analyzeWarning && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50/80 px-3.5 py-2 text-xs text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/40 dark:text-amber-200">
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>{analyzeWarning}</span>
            </div>
          )}

          {analyzeError && (
            <div
              role="alert"
              className="flex items-start gap-2 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
            >
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{analyzeError}</span>
            </div>
          )}

          {/* KORAK 2: Hiter urejevalnik pred prenosom */}
          <div className="space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <h3 className="text-xs font-semibold uppercase tracking-wider text-slate-600 dark:text-zinc-300">
                  Predogled in urejanje vrstic ({rows.length})
                </h3>
                {skippedDocsCount > 0 && (
                  <span className="rounded-full bg-slate-100 px-2.5 py-0.5 text-[11px] font-medium text-slate-600 dark:bg-zinc-800 dark:text-zinc-300">
                    Preskočeni dokumenti brez roka/plačila: {skippedDocsCount}
                  </span>
                )}
                {targetMode === "existing" && rowSummary.duplicateSkipped > 0 && (
                  <span className="rounded-full border border-amber-300/80 bg-amber-50 px-2.5 py-0.5 text-[11px] font-semibold text-amber-800 dark:border-amber-700/60 dark:bg-amber-950/50 dark:text-amber-300">
                    Zaznani dvojniki v Excelu: {rowSummary.duplicateSkipped}
                  </span>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {targetMode === "existing" && existingMeta && (
                  <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-slate-700 dark:border-zinc-800 dark:bg-[#09090B] dark:text-zinc-300">
                    <input
                      type="checkbox"
                      data-testid="tp-sort-under-header"
                      checked={sortUnderHeader}
                      onChange={(e) => setSortUnderHeader(e.target.checked)}
                      className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
                    />
                    <span>Samodejno razvrsti vrstice pod glavo po datumu</span>
                  </label>
                )}

                {rows.length > 1 && (
                  <button
                    type="button"
                    onClick={handleSortPreviewRows}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:bg-slate-50 dark:border-zinc-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:bg-zinc-900"
                  >
                    <ArrowUpDown className="h-3 w-3" />
                    <span>Razvrsti po datumu</span>
                  </button>
                )}

                <button
                  type="button"
                  data-testid="tp-add-row-btn"
                  onClick={handleAddEmptyRow}
                  className="inline-flex items-center gap-1 rounded-md border border-[#0F766E]/40 bg-[#0F766E]/10 px-2.5 py-1 text-[11px] font-semibold text-[#0F766E] transition-colors hover:bg-[#0F766E]/15 dark:border-[#14B8A6]/40 dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>+ Dodaj vrstico</span>
                </button>
              </div>
            </div>

            {!hasAnalyzed && rows.length === 0 ? (
              <div className="flex flex-col items-center justify-center rounded-xl border border-dashed border-slate-300/90 bg-slate-50/50 px-6 py-12 text-center dark:border-zinc-800 dark:bg-[#09090B]/50">
                <FileSpreadsheet className="mb-2.5 h-9 w-9 text-slate-300 dark:text-zinc-700" />
                <p className="text-xs font-semibold text-slate-700 dark:text-zinc-300">
                  Kliknite »Analiziraj in pripravi predogled« za izluščitev rokov po Igorjevi slovnici
                </p>
                <p className="mt-1 max-w-md text-[11px] text-slate-500 dark:text-zinc-400">
                  Pred prenosom .xlsx datoteke boste lahko pregledali, dopolnili ali izbrisali vsako posamezno vrstico.
                </p>
              </div>
            ) : rows.length === 0 ? (
              <div className="flex flex-col items-center justify-center rounded-xl border border-slate-200/80 bg-slate-50/50 px-6 py-10 text-center dark:border-zinc-800 dark:bg-[#09090B]/50">
                <CheckCircle2 className="mb-2 h-8 w-8 text-slate-400 dark:text-zinc-600" />
                <p className="text-xs font-medium text-slate-700 dark:text-zinc-300">
                  Seznam vrstic je trenutno prazen.
                </p>
                <button
                  type="button"
                  onClick={handleAddEmptyRow}
                  className="mt-3 inline-flex items-center gap-1 rounded-lg bg-[#0F766E] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0D625B]"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Dodaj ročno vrstico</span>
                </button>
              </div>
            ) : (
              <div className="overflow-x-auto rounded-xl border border-slate-200/80 dark:border-slate-800">
                <table className="w-full min-w-[920px] border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-[#0F4C5C] text-[11px] font-semibold uppercase tracking-wider text-white">
                      <th className="w-[34%] px-3 py-2.5">A · OPIS / ZADEVA</th>
                      <th className="w-[12%] px-2.5 py-2.5">B · DATUM</th>
                      <th className="w-[9%] px-2.5 py-2.5">C · URA</th>
                      <th className="w-[24%] px-2.5 py-2.5">D · POVZETEK</th>
                      <th className="w-[13%] px-2.5 py-2.5">E · TIP</th>
                      <th className="w-[8%] px-2.5 py-2.5 text-right">Dejanja</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 bg-white dark:divide-zinc-800 dark:bg-[#111113]">
                    {rows.map((row) => {
                      const isDup =
                        targetMode === "existing" &&
                        Boolean(row.opis.trim()) &&
                        existingDuplicateKeys.has(
                          buildTerminskiPlanDuplicateKey(row)
                        );
                      const isSkippedDup = isDup && !row.forceIncludeDuplicate;
                      const dateInvalid =
                        row.datum.trim().length > 0 &&
                        !normalizeIgorDate(row.datum);
                      const timeInvalid =
                        row.ura.trim().length > 0 &&
                        !normalizeIgorTime(row.ura);

                      return (
                        <tr
                          key={row.rowUid}
                          data-testid="tp-preview-row"
                          className={`transition-colors ${
                            isSkippedDup
                              ? "bg-amber-50/50 opacity-75 dark:bg-amber-950/20"
                              : "hover:bg-slate-50/70 dark:hover:bg-zinc-900/50"
                          }`}
                        >
                          <td className="px-2.5 py-2 align-top">
                            <input
                              type="text"
                              aria-label="Opis zadeve"
                              value={row.opis}
                              placeholder="npr. TELEKOM SLOVENIJE, PL. 38 E"
                              onChange={(e) =>
                                updateRow(row.rowUid, {
                                  opis: e.target.value.toUpperCase(),
                                })
                              }
                              onBlur={(e) => {
                                const norm = normalizeIgorOpis(e.target.value);
                                if (norm) {
                                  updateRow(row.rowUid, { opis: norm });
                                }
                              }}
                              className="w-full rounded-md border border-slate-200/90 bg-[#F8FAFC] px-2.5 py-1.5 font-mono text-xs font-semibold uppercase text-[#0F172A] focus:border-[#0F766E] focus:bg-white focus:outline-none dark:border-zinc-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
                            />
                            <div className="mt-1 flex flex-wrap items-center gap-2">
                              {row.sourceDocId > 0 && (
                                <span className="font-mono text-[10px] text-slate-400 dark:text-zinc-500">
                                  #{row.sourceDocId} · {row.podjetje}
                                </span>
                              )}
                              {isDup && (
                                <span
                                  data-testid="tp-duplicate-badge"
                                  className="inline-flex items-center gap-1.5 rounded-full border border-amber-300 bg-amber-100/90 px-2 py-0.5 text-[10px] font-semibold text-amber-900 dark:border-amber-700/70 dark:bg-amber-950/70 dark:text-amber-200"
                                >
                                  <span>
                                    {row.forceIncludeDuplicate
                                      ? "Že obstaja v Excelu – vseeno vključi"
                                      : "Že obstaja v Excelu – preskočim"}
                                  </span>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      updateRow(row.rowUid, {
                                        forceIncludeDuplicate:
                                          !row.forceIncludeDuplicate,
                                      })
                                    }
                                    className="underline hover:no-underline"
                                  >
                                    {row.forceIncludeDuplicate
                                      ? "Preskoči"
                                      : "Vključi"}
                                  </button>
                                </span>
                              )}
                            </div>
                          </td>

                          <td className="px-2 py-2 align-top">
                            <input
                              type="text"
                              aria-label="Datum roka"
                              value={row.datum}
                              placeholder="DD.MM.LLLL"
                              onChange={(e) =>
                                updateRow(row.rowUid, { datum: e.target.value })
                              }
                              onBlur={(e) => {
                                const trimmed = e.target.value.trim();
                                if (!trimmed) {
                                  updateRow(row.rowUid, { datum: "" });
                                  return;
                                }
                                const norm = normalizeIgorDate(trimmed);
                                if (norm) {
                                  updateRow(row.rowUid, { datum: norm });
                                }
                              }}
                              className={`w-full rounded-md border px-2 py-1.5 text-right font-mono text-xs focus:outline-none ${
                                dateInvalid
                                  ? "border-amber-400 bg-amber-50 text-amber-950 dark:border-amber-500 dark:bg-amber-950/40 dark:text-amber-200"
                                  : "border-slate-200/90 bg-[#F8FAFC] text-[#0F172A] focus:border-[#0F766E] focus:bg-white dark:border-zinc-800 dark:bg-[#09090B] dark:text-[#FAFAFA]"
                              }`}
                            />
                          </td>

                          <td className="px-2 py-2 align-top">
                            <input
                              type="text"
                              aria-label="Ura termina"
                              value={row.ura}
                              placeholder="HH.MM"
                              onChange={(e) =>
                                updateRow(row.rowUid, { ura: e.target.value })
                              }
                              onBlur={(e) => {
                                const trimmed = e.target.value.trim();
                                if (!trimmed) {
                                  updateRow(row.rowUid, { ura: "" });
                                  return;
                                }
                                const norm = normalizeIgorTime(trimmed);
                                if (norm) {
                                  updateRow(row.rowUid, { ura: norm });
                                }
                              }}
                              className={`w-full rounded-md border px-2 py-1.5 font-mono text-xs focus:outline-none ${
                                timeInvalid
                                  ? "border-amber-400 bg-amber-50 text-amber-950 dark:border-amber-500 dark:bg-amber-950/40 dark:text-amber-200"
                                  : "border-slate-200/90 bg-[#F8FAFC] text-[#0F172A] focus:border-[#0F766E] focus:bg-white dark:border-zinc-800 dark:bg-[#09090B] dark:text-[#FAFAFA]"
                              }`}
                            />
                          </td>

                          <td className="px-2 py-2 align-top">
                            <input
                              type="text"
                              aria-label="Povzetek naloge"
                              value={row.povzetek}
                              placeholder="Kratek povzetek..."
                              onChange={(e) =>
                                updateRow(row.rowUid, {
                                  povzetek: e.target.value,
                                })
                              }
                              className="w-full rounded-md border border-slate-200/90 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-slate-700 focus:border-[#0F766E] focus:bg-white focus:outline-none dark:border-zinc-800 dark:bg-[#09090B] dark:text-zinc-200"
                            />
                          </td>

                          <td className="px-2 py-2 align-top">
                            <select
                              aria-label="Tip zapisa"
                              value={row.tip}
                              onChange={(e) =>
                                updateRow(row.rowUid, {
                                  tip: e.target.value as TerminskiPlanTip,
                                })
                              }
                              className="w-full rounded-md border border-slate-200/90 bg-[#F8FAFC] px-2 py-1.5 text-xs text-slate-700 focus:border-[#0F766E] focus:bg-white focus:outline-none dark:border-zinc-800 dark:bg-[#09090B] dark:text-zinc-200"
                            >
                              {TERMINSKI_PLAN_TIPS.map((t) => (
                                <option key={t} value={t}>
                                  {t}
                                </option>
                              ))}
                            </select>
                          </td>

                          <td className="whitespace-nowrap px-2.5 py-2 text-right align-top">
                            <div className="inline-flex items-center gap-1 pt-0.5">
                              <button
                                type="button"
                                onClick={() => handleDuplicateRow(row.rowUid)}
                                title="Podvoji vrstico"
                                aria-label="Podvoji vrstico"
                                className="rounded p-1 text-slate-500 transition-colors hover:bg-slate-100 hover:text-[#0F766E] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-[#2DD4BF]"
                              >
                                <Copy className="h-3.5 w-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(row.rowUid)}
                                title="Izbriši vrstico"
                                aria-label="Izbriši vrstico"
                                className="rounded p-1 text-slate-400 transition-colors hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40 dark:hover:text-red-400"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>

        {/* Noga modala */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200/80 bg-[#F8FAFC] px-5 py-3 dark:border-slate-800 dark:bg-[#09090B]">
          <p className="text-[11px] text-slate-500 dark:text-zinc-400">
            {targetMode === "existing"
              ? existingMeta
                ? `Za dopis v ${existingMeta.fileName}: ${rowSummary.exportableCount} novih vrstic`
                : "Izberite obstoječo .xlsx datoteko zgoraj za dopisovanje"
              : `Za izvoz v nov .xlsx (${
                  layout === "compact" ? "kompaktni A–C" : "razširjeni A–I"
                }): ${rowSummary.exportableCount} vrstic`}
          </p>

          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={downloading}
              onClick={handleClose}
              className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 disabled:opacity-50 dark:border-zinc-800 dark:bg-[#111113] dark:text-zinc-300 dark:hover:bg-zinc-800"
            >
              Zapri
            </button>

            <button
              type="button"
              data-testid="tp-download-btn"
              disabled={
                downloading ||
                rows.filter((r) => r.opis.trim().length > 0).length === 0 ||
                (targetMode === "existing" && !existingMeta)
              }
              onClick={() => void handleDownloadExcel()}
              className="inline-flex items-center gap-2 rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white shadow-sm transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
            >
              {downloading ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Pripravljam Excel...</span>
                </>
              ) : (
                <>
                  <Download className="h-4 w-4" />
                  <span>
                    {targetMode === "existing"
                      ? "Prenesi posodobljen Terminski plan (.xlsx)"
                      : "Prenesi Terminski plan (.xlsx)"}
                  </span>
                </>
              )}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
