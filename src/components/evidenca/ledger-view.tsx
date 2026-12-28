"use client";

import {
  AlertCircle,
  Archive,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  ArrowUpRight,
  CalendarClock,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  FileDown,
  FileSpreadsheet,
  Loader2,
  Pencil,
  Search,
  ShieldCheck,
  Trash2,
  X,
} from "lucide-react";
import Link from "next/link";
import { useRouter } from "next/navigation";
import { useEffect, useMemo, useState } from "react";
import { FilenameRuleBar } from "@/components/dashboard/filename-rule-bar";
import { EditDocumentModal } from "@/components/evidenca/edit-document-modal";
import { ExcelLinkBar } from "@/components/excel-link-bar";
import {
  useDocumentStore,
  type WorkspaceDocument,
} from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import {
  formatCurrencyAmount,
  generateDocumentFilename,
  getActiveFilenameOptions,
  getTodaySlovenianDate,
  isOutgoingDocumentType,
  normalizeCurrencyCode,
  selectDocumentsForTerminskiPlan,
  slovenianDateToUtcDate,
  VRSTE_DOKUMENTOV,
} from "@/lib/schemas/document";
import { getMimeTypeForFileName } from "@/lib/security/pdf-validator";
import { getBrowserFileBytes } from "@/lib/storage/browser-storage";
import {
  buildRenamedZipArchive,
  type ZipDocumentEntry,
} from "@/lib/zip-builder";

const PAGE_SIZE = 50;

function formatRokCount(count: number): string {
  const mod100 = count % 100;
  const mod10 = count % 10;
  if (mod100 === 1) return `${count} rok`;
  if (mod100 === 2) return `${count} roka`;
  if (mod100 === 3 || mod100 === 4) return `${count} roki`;
  if (mod10 === 1 && mod100 !== 11) return `${count} rok`;
  if (mod10 === 2 && mod100 !== 12) return `${count} roka`;
  if ((mod10 === 3 || mod10 === 4) && mod100 !== 13 && mod100 !== 14) {
    return `${count} roki`;
  }
  return `${count} rokov`;
}

function triggerBlobDownload(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function LedgerView() {
  const router = useRouter();
  const { showToast } = useToast();
  const {
    confirmedDocuments,
    companies,
    geminiModel,
    linkedExcel,
    appendingToLinkedExcel,
    excelOperationLabel,
    exportDocumentsToLinkedExcel,
    appendConfirmedRowsToLinkedExcel,
    filenameRule,
    storageMode,
    selectDocument,
    updateDocumentMetadata,
    removeDocument,
    archiveClearLedger,
  } = useDocumentStore();

  const activeFilenameOptions = useMemo(
    () => getActiveFilenameOptions(filenameRule),
    [filenameRule]
  );

  const [search, setSearch] = useState("");
  const [generatingPlan, setGeneratingPlan] = useState(false);
  const [planElapsedSeconds, setPlanElapsedSeconds] = useState(0);
  const [sortKey, setSortKey] = useState<
    | "id"
    | "vkljuciVTerminskiPlan"
    | "datumPrejema"
    | "datumDokumenta"
    | "vrstaDokumenta"
    | "podjetje"
    | "naslovnik"
    | "bruto"
    | "placano"
  >("id");
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");
  const [filterType, setFilterType] = useState<string>("ALL");
  const [filterCompany, setFilterCompany] = useState<string>("ALL");
  const [filterPaid, setFilterPaid] = useState<string>("ALL");
  const [page, setPage] = useState(1);
  const [exportingExcel, setExportingExcel] = useState(false);
  const [exportingZip, setExportingZip] = useState(false);
  const [exportError, setExportError] = useState<string | null>(null);
  const [exportNotice, setExportNotice] = useState<string | null>(null);
  const [clearModalOpen, setClearModalOpen] = useState(false);
  const [clearingTable, setClearingTable] = useState(false);
  const [excelExportedBeforeClear, setExcelExportedBeforeClear] =
    useState(false);
  const [clearBanner, setClearBanner] = useState<{
    clearedCount: number;
    nextId: number;
    backupFileName: string;
  } | null>(null);
  const [editingDoc, setEditingDoc] = useState<WorkspaceDocument | null>(null);
  const [editSuccessBanner, setEditSuccessBanner] = useState<string | null>(
    null
  );

  useEffect(() => {
    setPage(1);
  }, [search, filterType, filterCompany, filterPaid, sortKey, sortDir]);

  const handleSort = (
    key:
      | "id"
      | "vkljuciVTerminskiPlan"
      | "datumPrejema"
      | "datumDokumenta"
      | "vrstaDokumenta"
      | "podjetje"
      | "naslovnik"
      | "bruto"
      | "placano"
  ) => {
    if (sortKey === key) {
      setSortDir((prev) => (prev === "asc" ? "desc" : "asc"));
    } else {
      setSortKey(key);
      setSortDir(
        key === "datumDokumenta" ||
          key === "datumPrejema" ||
          key === "vkljuciVTerminskiPlan"
          ? "desc"
          : "asc"
      );
    }
  };

  const SortHeaderButton = ({
    label,
    column,
    align = "left",
    icon,
    title,
  }: {
    label: string;
    column:
      | "id"
      | "vkljuciVTerminskiPlan"
      | "datumPrejema"
      | "datumDokumenta"
      | "vrstaDokumenta"
      | "podjetje"
      | "naslovnik"
      | "bruto"
      | "placano";
    align?: "left" | "center" | "right";
    icon?: React.ReactNode;
    title?: string;
  }) => {
    const active = sortKey === column;
    return (
      <button
        type="button"
        onClick={() => handleSort(column)}
        title={title || `Razvrsti po stolpcu ${label}`}
        className={`inline-flex items-center gap-1 uppercase tracking-wider transition-colors hover:text-[#0F766E] dark:hover:text-[#2DD4BF] ${
          align === "right" ? "ml-auto" : align === "center" ? "mx-auto" : ""
        } ${active ? "text-[#0F766E] dark:text-[#2DD4BF]" : ""}`}
      >
        {icon}
        <span>{label}</span>
        {active ? (
          sortDir === "asc" ? (
            <ArrowUp className="h-3 w-3 shrink-0" />
          ) : (
            <ArrowDown className="h-3 w-3 shrink-0" />
          )
        ) : (
          <ArrowUpDown className="h-3 w-3 shrink-0 opacity-45" />
        )}
      </button>
    );
  };

  useEffect(() => {
    if (!generatingPlan) {
      setPlanElapsedSeconds(0);
      return;
    }
    const startedAt = Date.now();
    setPlanElapsedSeconds(0);
    const id = setInterval(() => {
      setPlanElapsedSeconds(Math.max(1, Math.floor((Date.now() - startedAt) / 1000)));
    }, 1000);
    return () => clearInterval(id);
  }, [generatingPlan]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const matched = confirmedDocuments.filter((doc) => {
      const m = doc.metadata;
      if (filterType !== "ALL" && m.vrstaDokumenta !== filterType) return false;
      if (filterCompany !== "ALL" && m.podjetje !== filterCompany) return false;
      if (filterPaid === "PAID" && m.placano !== "plačano") return false;
      if (filterPaid === "UNPAID" && m.placano === "plačano") return false;

      if (!q) return true;
      const generatedName = generateDocumentFilename(
        m,
        activeFilenameOptions
      ).toLowerCase();
      return (
        String(m.id).includes(q) ||
        (m.datumDokumenta || "").toLowerCase().includes(q) ||
        m.naslovnik.toLowerCase().includes(q) ||
        m.vrstaStoritve.toLowerCase().includes(q) ||
        m.stInterneFakture.toLowerCase().includes(q) ||
        m.stDobaviteljeveFakture.toLowerCase().includes(q) ||
        generatedName.includes(q)
      );
    });

    const dir = sortDir === "asc" ? 1 : -1;
    return [...matched].sort((a, b) => {
      const ma = a.metadata;
      const mb = b.metadata;
      if (sortKey === "id") {
        return (ma.id - mb.id) * dir;
      }
      if (sortKey === "vkljuciVTerminskiPlan") {
        const va = ma.vkljuciVTerminskiPlan ? 1 : 0;
        const vb = mb.vkljuciVTerminskiPlan ? 1 : 0;
        return va !== vb ? (va - vb) * dir : ma.id - mb.id;
      }
      if (sortKey === "datumPrejema" || sortKey === "datumDokumenta") {
        const da = slovenianDateToUtcDate(ma[sortKey] || "");
        const db = slovenianDateToUtcDate(mb[sortKey] || "");
        if (!da && !db) return (ma.id - mb.id) * dir;
        if (!da) return 1;
        if (!db) return -1;
        const diff = da.getTime() - db.getTime();
        return diff !== 0 ? diff * dir : ma.id - mb.id;
      }
      if (sortKey === "bruto") {
        const ba = ma.bruto;
        const bb = mb.bruto;
        if (ba === null && bb === null) return ma.id - mb.id;
        if (ba === null) return 1;
        if (bb === null) return -1;
        const diff = ba - bb;
        return diff !== 0 ? diff * dir : ma.id - mb.id;
      }
      const sa = String(ma[sortKey] ?? "");
      const sb = String(mb[sortKey] ?? "");
      const cmp = sa.localeCompare(sb, "sl");
      return cmp !== 0 ? cmp * dir : ma.id - mb.id;
    });
  }, [
    confirmedDocuments,
    search,
    filterType,
    filterCompany,
    filterPaid,
    activeFilenameOptions,
    sortKey,
    sortDir,
  ]);

  const selectedPlanDocs = useMemo(
    () => selectDocumentsForTerminskiPlan(filtered, (d) => d.metadata),
    [filtered]
  );
  const selectedPlanCount = selectedPlanDocs.length;

  const totals = useMemo(() => {
    const invoiceCount = filtered.filter(
      (d) =>
        d.metadata.vrstaDokumenta === "P_RAČUN" ||
        d.metadata.vrstaDokumenta === "I_RAČUN"
    ).length;
    const mailCount = filtered.length - invoiceCount;
    let totalBrutoEur = 0;
    let totalBrutoUsd = 0;
    let hasEur = false;
    let hasUsd = false;
    for (const d of filtered) {
      if (d.metadata.bruto === null || !Number.isFinite(d.metadata.bruto)) {
        continue;
      }
      if (normalizeCurrencyCode(d.metadata.valuta) === "USD") {
        totalBrutoUsd += d.metadata.bruto;
        hasUsd = true;
      } else {
        totalBrutoEur += d.metadata.bruto;
        hasEur = true;
      }
    }
    return {
      invoiceCount,
      mailCount,
      totalBrutoEur,
      totalBrutoUsd,
      hasEur,
      hasUsd,
    };
  }, [filtered]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const paginatedDocs = useMemo(() => {
    const start = (safePage - 1) * PAGE_SIZE;
    return filtered.slice(start, start + PAGE_SIZE);
  }, [filtered, safePage]);

  const exportExcelList = async (
    targetDocs: WorkspaceDocument[]
  ): Promise<boolean> => {
    if (targetDocs.length === 0) return false;
    setExportError(null);
    setExportingExcel(true);
    try {
      const docsPayload = targetDocs.map((d) => d.metadata);
      if (linkedExcel) {
        const res = await exportDocumentsToLinkedExcel(targetDocs);
        if (!res.ok) {
          throw new Error(res.error || "Dodajanje v obstoječi Excel ni uspelo.");
        }
        if (res.warning) {
          showToast({
            title: "Prenesene nove vrstice (.xlsx)",
            description: res.warning,
            tone: "info",
            durationMs: 7000,
          });
        } else {
          showToast({
            title: "Excel evidenca izvožena",
            description: `${res.fileName || "Excel"} (${res.count ?? targetDocs.length} zapisov)`,
            tone: "success",
          });
        }
        return true;
      }

      const response = await fetch("/api/export-excel", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          documents: docsPayload,
          ...(activeFilenameOptions?.customTemplate
            ? {
                filenameTemplate: activeFilenameOptions.customTemplate,
                filenameCaseStyle: activeFilenameOptions.caseStyle ?? "as_is",
              }
            : {}),
        }),
      });

      if (!response.ok) {
        const err = (await response.json().catch(() => ({}))) as {
          error?: string;
        };
        throw new Error(err.error || "Izvoz v Excel ni uspel.");
      }

      const blob = await response.blob();
      const today = new Date().toISOString().slice(0, 10);
      const disposition = response.headers.get("content-disposition") || "";
      const filenameMatch = /filename="([^"]+)"/i.exec(disposition);
      const filename =
        filenameMatch?.[1] || `INPRO_GROUP_evidenca_${today}.xlsx`;
      triggerBlobDownload(blob, filename);
      showToast({
        title: "Excel evidenca izvožena",
        description: `${filename} (${targetDocs.length} zapisov)`,
        tone: "success",
      });
      return true;
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : "Napaka pri izvozu v Excel.";
      setExportError(msg);
      showToast({ title: "Izvoz ni uspel", description: msg, tone: "error" });
      return false;
    } finally {
      setExportingExcel(false);
    }
  };

  const handleExportExcel = async () => {
    await exportExcelList(filtered);
  };

  const handleArchiveClearConfirm = async () => {
    setExportError(null);
    setClearingTable(true);
    try {
      const res = await archiveClearLedger();
      if (!res.ok) {
        setExportError(
          res.error || "Varnostno praznjenje tabele ni uspelo."
        );
        setClearModalOpen(false);
        return;
      }
      setPage(1);
      setClearModalOpen(false);
      setExcelExportedBeforeClear(false);
      setClearBanner({
        clearedCount: res.clearedCount ?? 0,
        nextId: res.nextId ?? 70001,
        backupFileName: res.backupFileName ?? "",
      });
    } finally {
      setClearingTable(false);
    }
  };

  const handleDownloadSingleDocument = async (
    doc: WorkspaceDocument,
    generatedName: string
  ) => {
    setExportError(null);
    if (doc.file) {
      triggerBlobDownload(doc.file, generatedName);
      return;
    }
    if (doc.fileBytes) {
      triggerBlobDownload(
        new Blob([doc.fileBytes.slice()], {
          type: getMimeTypeForFileName(generatedName),
        }),
        generatedName
      );
      return;
    }
    if (storageMode === "browser") {
      const stored = await getBrowserFileBytes(doc.uid);
      if (stored) {
        triggerBlobDownload(
          new Blob([stored.bytes.slice()], {
            type: stored.mimeType || getMimeTypeForFileName(generatedName),
          }),
          generatedName
        );
        return;
      }
      setExportError(
        `Datoteka za dokument #${doc.metadata.id} ni več na voljo v pomnilniku brskalnika.`
      );
      return;
    }
    if (doc.dbId) {
      const anchor = document.createElement("a");
      anchor.href = `/api/documents/${encodeURIComponent(doc.dbId)}/pdf?download=1`;
      anchor.download = generatedName;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
    }
  };

  const handleExportZip = async () => {
    if (filtered.length === 0) return;
    setExportError(null);
    setExportNotice(null);
    setExportingZip(true);
    try {
      const allPersisted = filtered.every((doc) => Boolean(doc.dbId));
      if (storageMode !== "browser" && allPersisted) {
        const response = await fetch("/api/export-zip", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            documentIds: filtered.map((d) => d.dbId!),
            ...(activeFilenameOptions?.customTemplate
              ? {
                  filenameTemplate: activeFilenameOptions.customTemplate,
                  filenameCaseStyle: activeFilenameOptions.caseStyle ?? "as_is",
                }
              : {}),
          }),
        });
        if (!response.ok) {
          const err = (await response.json().catch(() => ({}))) as {
            error?: string;
          };
          throw new Error(err.error || "Izvoz v ZIP arhiv ni uspel.");
        }
        const skippedCount = Number(
          response.headers.get("x-zip-skipped-count") || "0"
        );
        const includedCount = Number(
          response.headers.get("x-zip-included-count") || "0"
        );
        const skippedDocsRaw = response.headers.get("x-zip-skipped-docs") || "";
        if (skippedCount > 0) {
          let decodedSkipped = skippedDocsRaw;
          try {
            decodedSkipped = decodeURIComponent(skippedDocsRaw);
          } catch {
            // Obdrži surovi zapis ob neveljavnem kodiranju
          }
          setExportNotice(
            `V ZIP je bilo vključenih ${includedCount} datotek. Preskočene manjkajoče datoteke iz starejšega arhiva (${skippedCount}): ${decodedSkipped}`
          );
        }
        const blob = await response.blob();
        const disposition = response.headers.get("content-disposition") || "";
        const filenameMatch = /filename="([^"]+)"/i.exec(disposition);
        const zipName =
          filenameMatch?.[1] ||
          `INPRO_GROUP_preimenovani_${getTodaySlovenianDate()}.zip`;
        triggerBlobDownload(blob, zipName);
        showToast({
          title: "ZIP arhiv pripravljen",
          description: zipName,
          tone: "success",
        });
        return;
      }

      const entries: ZipDocumentEntry[] = [];
      const skippedDocs: string[] = [];
      for (const doc of filtered) {
        let bytes: Uint8Array | null = doc.fileBytes
          ? doc.fileBytes.slice()
          : null;
        if (!bytes && doc.file) {
          bytes = new Uint8Array(await doc.file.arrayBuffer());
        }
        if (!bytes && storageMode === "browser") {
          const stored = await getBrowserFileBytes(doc.uid);
          if (stored) {
            bytes = stored.bytes;
          }
        }
        if (!bytes && doc.dbId && storageMode !== "browser") {
          const pdfResp = await fetch(
            `/api/documents/${encodeURIComponent(doc.dbId)}/pdf`
          );
          if (pdfResp.ok) {
            bytes = new Uint8Array(await pdfResp.arrayBuffer());
          }
        }
        if (!bytes) {
          skippedDocs.push(`#${doc.metadata.id} (${doc.originalFileName})`);
          continue;
        }
        entries.push({
          document: doc.metadata,
          originalFileName: doc.originalFileName,
          bytes,
        });
      }

      if (entries.length === 0) {
        throw new Error(
          storageMode === "browser"
            ? `Nobena izmed izbranih datotek ni več na voljo v pomnilniku brskalnika (${skippedDocs.slice(0, 5).join(", ")}).`
            : `Nobena izmed izbranih datotek ni na voljo v lokalnem arhivu (${skippedDocs.slice(0, 5).join(", ")}).`
        );
      }

      if (skippedDocs.length > 0) {
        setExportNotice(
          storageMode === "browser"
            ? `V ZIP je bilo vključenih ${entries.length} datotek. Preskočene datoteke brez shranjene vsebine v brskalniku (${skippedDocs.length}): ${skippedDocs.join(", ")}`
            : `V ZIP je bilo vključenih ${entries.length} datotek. Preskočene manjkajoče datoteke iz starejšega arhiva (${skippedDocs.length}): ${skippedDocs.join(", ")}`
        );
      }

      const { zip } = buildRenamedZipArchive(entries, activeFilenameOptions);
      const blob = await zip.generateAsync({
        type: "blob",
        compression: "DEFLATE",
        compressionOptions: { level: 6 },
      });
      const browserZipName = `INPRO_GROUP_preimenovani_${getTodaySlovenianDate()}.zip`;
      triggerBlobDownload(blob, browserZipName);
      showToast({
        title: "ZIP arhiv pripravljen",
        description: `${browserZipName} (${entries.length} datotek)`,
        tone: "success",
      });
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : "Napaka pri pripravi ZIP arhiva."
      );
    } finally {
      setExportingZip(false);
    }
  };

  const handleGenerateTerminskiPlan = () => {
    showToast({
      title: "Terminski plan je še v delu.",
      description: "Terminski plan je še v delu in bo kmalu na voljo.",
      tone: "info",
      durationMs: 4000,
    });
  };

  return (
    <div className="mx-auto max-w-[1800px] space-y-5 px-4 py-6 lg:px-6">
      <ExcelLinkBar variant="banner" />
      <FilenameRuleBar />

      <div className="flex flex-col justify-between gap-4 sm:flex-row sm:items-center">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-[#0F172A] dark:text-[#FAFAFA]">
            Evidenca in izvoz dokumentacije
          </h1>
          <p className="text-xs text-slate-500 dark:text-zinc-400">
            {storageMode === "browser"
              ? "Pregled potrjenih dokumentov v brskalniku. Excel in preimenovane datoteke (.zip / posamezne) se prenašajo neposredno v mapo Prenosi (Downloads)."
              : "Pregled potrjenih dokumentov, filtriranje in generiranje Excel evidence, terminskega plana ter ZIP arhiva."}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={handleGenerateTerminskiPlan}
            title="Terminski plan je še v delu in bo kmalu na voljo."
            aria-label="Naredi terminski plan – Še v delu"
            className="inline-flex items-center gap-2 rounded-lg border border-slate-300/90 bg-slate-100/90 px-4 py-2 text-xs font-semibold text-slate-700 shadow-sm transition-all duration-200 ease-out hover:bg-slate-200/80 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800"
          >
            <CalendarClock className="h-4 w-4 text-amber-600 dark:text-amber-400" />
            <span>Naredi terminski plan</span>
            <span className="rounded-full border border-amber-300/80 bg-amber-100 px-2 py-0.5 text-[10px] font-semibold text-amber-800 dark:border-amber-700/60 dark:bg-amber-950/70 dark:text-amber-300">
              Še v delu
            </span>
          </button>

          <button
            type="button"
            disabled={
              exportingExcel ||
              appendingToLinkedExcel ||
              (linkedExcel
                ? confirmedDocuments.length === 0
                : filtered.length === 0)
            }
            onClick={async () => {
              if (linkedExcel) {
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
                      description: `${res.fileName || "Excel"} · ${res.count ?? 0} vrstic uspešno dopisanih.`,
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
                return;
              }
              void handleExportExcel();
            }}
            className="inline-flex items-center gap-2 rounded-lg bg-[#0F766E] px-4 py-2.5 text-xs font-semibold text-white shadow-sm transition-colors hover:bg-[#0D625B] disabled:cursor-not-allowed disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
          >
            <FileSpreadsheet className="h-4 w-4" />
            <span>
              {exportingExcel || appendingToLinkedExcel
                ? excelOperationLabel || "Pripravljam Excel..."
                : linkedExcel
                ? "Dodaj podatke v obstoječi Excel"
                : "Izvozi v Excel (.xlsx)"}
            </span>
          </button>

          <button
            type="button"
            disabled={filtered.length === 0 || exportingZip}
            onClick={handleExportZip}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-[#0F172A] shadow-sm transition-colors hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-[#FAFAFA] dark:hover:bg-zinc-800"
          >
            <Archive className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
            <span>
              {exportingZip
                ? "Pripravljam ZIP..."
                : "Prenesi preimenovane datoteke (.zip)"}
            </span>
          </button>

          <button
            type="button"
            disabled={confirmedDocuments.length === 0 || clearingTable}
            onClick={() => {
              setExcelExportedBeforeClear(false);
              setClearModalOpen(true);
            }}
            title={
              storageMode === "browser"
                ? "Izprazni seznam v brskalniku za nov paket ob ohranitvi zadnje ID številke"
                : "Izprazni tabelo za nov paket z avtomatsko varnostno kopijo (datoteke v lokalnem arhivu ostanejo nedotaknjene)"
            }
            className="inline-flex items-center gap-2 rounded-lg border border-amber-300/90 bg-amber-50/70 px-4 py-2.5 text-xs font-semibold text-amber-900 shadow-sm transition-colors hover:bg-amber-100/80 disabled:cursor-not-allowed disabled:opacity-50 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200 dark:hover:bg-amber-950/60"
          >
            <Trash2 className="h-4 w-4" />
            <span>Počisti tabelo (nov paket)</span>
          </button>
        </div>
      </div>

      {editSuccessBanner && (
        <div
          role="status"
          className="flex items-center justify-between gap-3 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-200"
        >
          <div className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 shrink-0" />
            <span>{editSuccessBanner}</span>
          </div>
          <button
            type="button"
            onClick={() => setEditSuccessBanner(null)}
            aria-label="Zapri obvestilo"
            className="rounded p-1 hover:bg-emerald-100 dark:hover:bg-emerald-900/40"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {clearBanner && (
        <div className="flex items-center justify-between gap-3 rounded-lg border border-emerald-200 bg-emerald-50 px-4 py-2.5 text-xs font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/40 dark:text-emerald-200">
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 shrink-0" />
            <span>
              Tabela je izpraznjena za nov paket ({clearBanner.clearedCount}{" "}
              zapisov).{" "}
              {clearBanner.backupFileName && (
                <>
                  Varnostna kopija:{" "}
                  <strong className="font-mono">
                    {clearBanner.backupFileName}
                  </strong>{" "}
                  ·{" "}
                </>
              )}
              Naslednji ID ohranjen:{" "}
              <strong className="font-mono">#{clearBanner.nextId}</strong>.{" "}
              {storageMode === "browser"
                ? "Seznam v brskalniku je pripravljen za nov paket."
                : "Datoteke v lokalnem arhivu so ostale nedotaknjene."}
            </span>
          </div>
          <button
            type="button"
            onClick={() => setClearBanner(null)}
            aria-label="Zapri obvestilo"
            className="rounded p-1 hover:bg-emerald-100 dark:hover:bg-emerald-900/40"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {exportNotice && (
        <div
          role="status"
          className="flex items-center justify-between gap-3 rounded-lg border border-amber-200 bg-amber-50 px-4 py-2.5 text-xs font-medium text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/40 dark:text-amber-200"
        >
          <div className="flex items-center gap-2">
            <AlertCircle className="h-4 w-4 shrink-0 text-amber-600 dark:text-amber-400" />
            <span>{exportNotice}</span>
          </div>
          <button
            type="button"
            onClick={() => setExportNotice(null)}
            aria-label="Zapri obvestilo o preskočenih datotekah"
            className="rounded p-1 hover:bg-amber-100 dark:hover:bg-amber-900/40"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {exportError && (
        <div
          role="alert"
          className="flex items-center gap-2 rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
        >
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{exportError}</span>
        </div>
      )}

      <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
        <div className="rounded-xl border border-slate-200/80 bg-white p-4 dark:border-slate-800 dark:bg-[#111113]">
          <p className="text-[11px] font-medium text-slate-500 dark:text-zinc-400">
            Potrjeni dokumenti
          </p>
          <p className="mt-1 font-mono text-2xl font-bold text-[#0F172A] dark:text-[#FAFAFA]">
            {filtered.length}
          </p>
        </div>
        <div className="rounded-xl border border-slate-200/80 bg-white p-4 dark:border-slate-800 dark:bg-[#111113]">
          <p className="text-[11px] font-medium text-slate-500 dark:text-zinc-400">
            Računi (P_RAČUN / I_RAČUN)
          </p>
          <p className="mt-1 font-mono text-2xl font-bold text-[#0F172A] dark:text-[#FAFAFA]">
            {totals.invoiceCount}
          </p>
        </div>
        <div className="rounded-xl border border-slate-200/80 bg-white p-4 dark:border-slate-800 dark:bg-[#111113]">
          <p className="text-[11px] font-medium text-slate-500 dark:text-zinc-400">
            Pošta in dopisi
          </p>
          <p className="mt-1 font-mono text-2xl font-bold text-[#0F172A] dark:text-[#FAFAFA]">
            {totals.mailCount}
          </p>
        </div>
        <div className="rounded-xl border border-slate-200/80 bg-white p-4 dark:border-slate-800 dark:bg-[#111113]">
          <p className="text-[11px] font-medium text-slate-500 dark:text-zinc-400">
            Skupni bruto znesek
          </p>
          {totals.hasUsd && totals.hasEur ? (
            <div className="mt-1 space-y-0.5 font-mono font-bold text-[#0F766E] dark:text-[#2DD4BF]">
              <p className="text-lg leading-tight">
                {formatCurrencyAmount(totals.totalBrutoEur, "EUR")}
              </p>
              <p className="text-sm leading-tight opacity-85">
                {formatCurrencyAmount(totals.totalBrutoUsd, "USD")}
              </p>
            </div>
          ) : totals.hasUsd ? (
            <p className="mt-1 font-mono text-2xl font-bold text-[#0F766E] dark:text-[#2DD4BF]">
              {formatCurrencyAmount(totals.totalBrutoUsd, "USD")}
            </p>
          ) : (
            <p className="mt-1 font-mono text-2xl font-bold text-[#0F766E] dark:text-[#2DD4BF]">
              {formatCurrencyAmount(totals.totalBrutoEur, "EUR")}
            </p>
          )}
        </div>
      </div>

      <div className="grid grid-cols-1 gap-3 rounded-xl border border-slate-200/80 bg-white p-3 dark:border-slate-800 dark:bg-[#111113] md:grid-cols-12">
        <div className="relative md:col-span-5">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Išči po ID, naslovniku, storitvi, številki fakture..."
            className="w-full rounded-lg border border-slate-200 bg-white py-2 pl-9 pr-3 text-xs text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA]"
          />
        </div>

        <select
          aria-label="Filter po vrsti dokumenta"
          value={filterType}
          onChange={(e) => setFilterType(e.target.value)}
          className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] md:col-span-2"
        >
          <option value="ALL">Vse vrste dokumentov</option>
          {VRSTE_DOKUMENTOV.map((v) => (
            <option key={v} value={v}>
              {v}
            </option>
          ))}
        </select>

        <select
          aria-label="Filter po podjetju"
          value={filterCompany}
          onChange={(e) => setFilterCompany(e.target.value)}
          className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] md:col-span-3"
        >
          <option value="ALL">Vsa podjetja</option>
          {companies.map((c) => (
            <option key={c.code} value={c.name}>
              {c.name}
            </option>
          ))}
        </select>

        <select
          aria-label="Filter po statusu plačila"
          value={filterPaid}
          onChange={(e) => setFilterPaid(e.target.value)}
          className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] md:col-span-2"
        >
          <option value="ALL">Vsi statusi plačila</option>
          <option value="PAID">Plačano</option>
          <option value="UNPAID">Neplačano / Brez oznake</option>
        </select>
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-200/80 bg-white dark:border-slate-800 dark:bg-[#111113]">
        {filtered.length === 0 ? (
          <div className="flex flex-col items-center justify-center px-6 py-16 text-center">
            <FileSpreadsheet className="mb-3 h-10 w-10 text-slate-300 dark:text-zinc-700" />
            <p className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              {confirmedDocuments.length === 0
                ? "V evidenci še ni potrjenih dokumentov."
                : "Noben dokument ne ustreza izbranim filtrom."}
            </p>
            <p className="mt-1 text-xs text-slate-500 dark:text-zinc-400">
              {confirmedDocuments.length === 0
                ? "Na delovni mizi naložite PDF-je in kliknite »Potrdi dokument«."
                : "Počistite iskalni niz ali spremenite filtre."}
            </p>
            {confirmedDocuments.length === 0 && (
              <Link
                href="/dashboard"
                className="mt-4 inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B]"
              >
                Nazaj na delovno mizo
                <ArrowUpRight className="h-3.5 w-3.5" />
              </Link>
            )}
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-[#F8FAFC] text-[11px] font-semibold uppercase tracking-wider text-slate-600 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-400">
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="ID" column="id" />
                  </th>
                  <th className="whitespace-nowrap px-2 py-3 text-center">
                    <SortHeaderButton
                      label="PLAN"
                      column="vkljuciVTerminskiPlan"
                      align="center"
                      icon={<CalendarClock className="h-3 w-3 shrink-0" />}
                      title="Razvrsti po vključitvi v terminski plan"
                    />
                  </th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="Datum" column="datumPrejema" />
                  </th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="DATUM DOK." column="datumDokumenta" />
                  </th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="Vrsta" column="vrstaDokumenta" />
                  </th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="Podjetje (šifra)" column="podjetje" />
                  </th>
                  <th className="px-3 py-3">Št. fakture</th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="Naslovnik" column="naslovnik" />
                  </th>
                  <th className="px-3 py-3">Vrsta storitve</th>
                  <th className="whitespace-nowrap px-3 py-3 text-right">
                    <SortHeaderButton label="Bruto" column="bruto" align="right" />
                  </th>
                  <th className="whitespace-nowrap px-3 py-3">
                    <SortHeaderButton label="Plačano" column="placano" />
                  </th>
                  <th className="px-3 py-3">Ime datoteke</th>
                  <th className="px-3 py-3 text-right">Dejanja</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 dark:divide-[#27272A]">
                {paginatedDocs.map((doc) => {
                  const m = doc.metadata;
                  const invoiceNo =
                    m.vrstaDokumenta === "I_RAČUN"
                      ? m.stInterneFakture || m.stDobaviteljeveFakture
                      : m.vrstaDokumenta === "P_RAČUN"
                      ? m.stDobaviteljeveFakture || m.stInterneFakture
                      : "";
                  const generatedName = generateDocumentFilename(
                    m,
                    activeFilenameOptions
                  );

                  return (
                    <tr
                      key={doc.uid}
                      className="hover:bg-slate-50/80 dark:hover:bg-zinc-900/60"
                    >
                      <td className="whitespace-nowrap px-3 py-2.5 font-mono font-semibold text-[#0F766E] dark:text-[#2DD4BF]">
                        {m.id}
                      </td>
                      <td className="whitespace-nowrap px-2 py-2.5 text-center">
                        <label
                          title={
                            m.vkljuciVTerminskiPlan
                              ? "Odstrani iz terminskega plana"
                              : "Dodaj v terminski plan"
                          }
                          className="inline-flex cursor-pointer items-center justify-center rounded p-1 hover:bg-[#0F766E]/10 dark:hover:bg-[#14B8A6]/15"
                        >
                          <input
                            type="checkbox"
                            aria-label={`Dodaj dokument ${m.id} v terminski plan`}
                            checked={Boolean(m.vkljuciVTerminskiPlan)}
                            onChange={() =>
                              updateDocumentMetadata(doc.uid, {
                                vkljuciVTerminskiPlan: !m.vkljuciVTerminskiPlan,
                              })
                            }
                            className="h-3.5 w-3.5 cursor-pointer rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
                          />
                        </label>
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5 font-mono text-slate-600 dark:text-zinc-300">
                        {m.datumPrejema}
                      </td>
                      <td
                        className="whitespace-nowrap px-3 py-2.5 font-mono text-slate-600 dark:text-zinc-300"
                        title={
                          isOutgoingDocumentType(m.vrstaDokumenta)
                            ? "Izdano dne"
                            : "Datum dokumenta"
                        }
                      >
                        <div className="leading-tight">
                          <span>{m.datumDokumenta || "—"}</span>
                          {isOutgoingDocumentType(m.vrstaDokumenta) && (
                            <span className="block font-sans text-[10px] font-medium text-[#0F766E]/80 dark:text-[#2DD4BF]/80">
                              izdano dne
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5">
                        <span className="rounded bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-slate-700 dark:bg-zinc-800 dark:text-zinc-300">
                          {m.vrstaDokumenta}
                        </span>
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5 text-slate-700 dark:text-zinc-300">
                        <span className="mr-1.5 font-mono text-[10px] text-slate-400">
                          [{m.sifraPodjetja}]
                        </span>
                        {m.podjetje}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5 font-mono text-slate-600 dark:text-zinc-300">
                        {invoiceNo || "—"}
                      </td>
                      <td className="max-w-[200px] truncate px-3 py-2.5 font-medium text-[#0F172A] dark:text-[#FAFAFA]">
                        {m.naslovnik}
                      </td>
                      <td className="max-w-[260px] truncate px-3 py-2.5 text-slate-600 dark:text-zinc-300">
                        {m.vrstaStoritve}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5 text-right font-mono font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                        {formatCurrencyAmount(m.bruto, m.valuta)}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5">
                        <button
                          type="button"
                          onClick={() =>
                            updateDocumentMetadata(doc.uid, {
                              placano:
                                m.placano === "plačano" ? "" : "plačano",
                            })
                          }
                          className={`rounded-full px-2 py-0.5 text-[10px] font-semibold ${
                            m.placano === "plačano"
                              ? "bg-emerald-50 text-emerald-700 dark:bg-emerald-950/40 dark:text-emerald-300"
                              : "bg-slate-100 text-slate-500 dark:bg-zinc-800 dark:text-zinc-400"
                          }`}
                        >
                          {m.placano === "plačano" ? "plačano" : "označi"}
                        </button>
                      </td>
                      <td
                        title={generatedName}
                        className="max-w-[280px] truncate px-3 py-2.5 font-mono text-[11px] text-slate-500 dark:text-zinc-400"
                      >
                        {generatedName}
                      </td>
                      <td className="whitespace-nowrap px-3 py-2.5 text-right">
                        <div className="inline-flex items-center gap-1">
                          {storageMode === "browser" ? (
                            <button
                              type="button"
                              onClick={() =>
                                void handleDownloadSingleDocument(
                                  doc,
                                  generatedName
                                )
                              }
                              title="Prenesi preimenovano datoteko v mapo Prenosi (Downloads)"
                              className="rounded p-1 text-slate-500 hover:bg-slate-100 hover:text-[#0F766E] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-[#2DD4BF]"
                            >
                              <FileDown className="h-3.5 w-3.5" />
                            </button>
                          ) : (
                            doc.dbId && (
                              <a
                                href={`/api/documents/${encodeURIComponent(doc.dbId)}/pdf`}
                                download={generatedName}
                                title="Prenesi arhiviran dokument iz lokalnega arhiva"
                                className="rounded p-1 text-slate-500 hover:bg-slate-100 hover:text-[#0F766E] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-[#2DD4BF]"
                              >
                                <FileDown className="h-3.5 w-3.5" />
                              </a>
                            )
                          )}
                          <button
                            type="button"
                            onClick={() => {
                              setEditSuccessBanner(null);
                              setEditingDoc(doc);
                            }}
                            title="Uredi dokument"
                            className="inline-flex items-center gap-1 rounded p-1 text-slate-500 hover:bg-slate-100 hover:text-[#0F766E] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-[#2DD4BF]"
                          >
                            <Pencil className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              selectDocument(doc.uid);
                              router.push("/dashboard");
                            }}
                            title="Odpri na delovni mizi"
                            className="rounded p-1 text-slate-500 hover:bg-slate-100 hover:text-[#0F766E] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-[#2DD4BF]"
                          >
                            <ArrowUpRight className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => removeDocument(doc.uid)}
                            title="Odstrani iz evidence"
                            className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40 dark:hover:text-red-400"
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

            <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-[#F8FAFC] px-4 py-2.5 text-xs text-slate-600 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-400">
              <span>
                Prikazujem{" "}
                <strong className="font-mono text-[#0F172A] dark:text-[#FAFAFA]">
                  {(safePage - 1) * PAGE_SIZE + 1}–
                  {Math.min(safePage * PAGE_SIZE, filtered.length)}
                </strong>{" "}
                od{" "}
                <strong className="font-mono text-[#0F172A] dark:text-[#FAFAFA]">
                  {filtered.length}
                </strong>{" "}
                dokumentov · Stran{" "}
                <strong className="font-mono text-[#0F172A] dark:text-[#FAFAFA]">
                  {safePage} / {totalPages}
                </strong>
              </span>

              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-45 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:bg-zinc-800"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                  <span>Prejšnja</span>
                </button>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-45 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:bg-zinc-800"
                >
                  <span>Naslednja</span>
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          </div>
        )}
      </div>

      {clearModalOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="archive-clear-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]"
        >
          <div className="w-full max-w-lg rounded-xl border border-slate-200 bg-white p-5 shadow-xl dark:border-slate-800 dark:bg-[#111113]">
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <div className="mt-0.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-amber-100 text-amber-700 dark:bg-amber-950/60 dark:text-amber-300">
                  <Trash2 className="h-4 w-4" />
                </div>
                <div>
                  <h3
                    id="archive-clear-title"
                    className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                  >
                    Počisti tabelo (nov paket)
                  </h3>
                  <p className="mt-1.5 text-xs leading-relaxed text-slate-600 dark:text-zinc-300">
                    {storageMode === "browser"
                      ? "S tem boste izpraznili seznam v brskalniku za nov paket ob ohranitvi zadnje ID številke. Pred čiščenjem priporočamo, da najprej izvozite Excel (.xlsx) in ZIP arhiv v mapo Prenosi (Downloads)."
                      : "S tem boste izpraznili seznam v aplikaciji za nov paket. Datoteke v lokalnem arhivu bodo ostale shranjene, zadnja ID številka se ohrani, pred čiščenjem pa se samodejno shrani varnostna kopija evidence. Priporočamo, da pred čiščenjem najprej izvozite Excel."}
                  </p>
                </div>
              </div>
              <button
                type="button"
                disabled={clearingTable}
                onClick={() => setClearModalOpen(false)}
                aria-label="Zapri potrditveno okno"
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-zinc-800"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {excelExportedBeforeClear && (
              <div className="mt-3 flex items-center gap-2 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-[11px] font-medium text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-300">
                <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                <span>
                  Excel evidenca ({confirmedDocuments.length} zapisov) je
                  izvožena. Zdaj lahko varno počistite tabelo.
                </span>
              </div>
            )}

            <div className="mt-5 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                disabled={clearingTable}
                onClick={() => setClearModalOpen(false)}
                className="rounded-lg border border-slate-200 px-3 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 disabled:opacity-50 dark:border-slate-800 dark:text-zinc-300 dark:hover:bg-zinc-900"
              >
                Prekliči
              </button>

              <button
                type="button"
                disabled={
                  exportingExcel ||
                  clearingTable ||
                  confirmedDocuments.length === 0
                }
                onClick={async () => {
                  const ok = await exportExcelList(confirmedDocuments);
                  if (ok) {
                    setExcelExportedBeforeClear(true);
                  }
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                {exportingExcel ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                )}
                <span>Najprej izvozi Excel</span>
              </button>

              <button
                type="button"
                disabled={clearingTable}
                onClick={() => void handleArchiveClearConfirm()}
                className="inline-flex items-center gap-1.5 rounded-lg border border-red-300 bg-red-600 px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-red-700 disabled:opacity-50 dark:border-red-800 dark:bg-red-700 dark:hover:bg-red-600"
              >
                {clearingTable ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Trash2 className="h-3.5 w-3.5" />
                )}
                <span>
                  {clearingTable ? "Praznim..." : "Počisti tabelo"}
                </span>
              </button>
            </div>
          </div>
        </div>
      )}
      <EditDocumentModal
        doc={editingDoc}
        onClose={() => setEditingDoc(null)}
        onSaved={(docId) => {
          setEditingDoc(null);
          setEditSuccessBanner(
            `Spremembe za dokument #${docId} so shranjene.`
          );
          showToast({
            title: "Spremembe shranjene",
            description: `Dokument #${docId} je bil posodobljen.`,
            tone: "success",
          });
        }}
      />
    </div>
  );
}
