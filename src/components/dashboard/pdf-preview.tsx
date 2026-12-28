"use client";

import {
  ChevronLeft,
  ChevronRight,
  Download,
  ExternalLink,
  FileCode2,
  FileSearch,
  FileText,
  RotateCw,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { useDocumentStore } from "@/context/document-store";
import {
  extractSafeFileExtension,
  isImageFileName,
  isTextExtractableFileName,
} from "@/lib/security/pdf-validator";

function formatFileSize(bytes?: number | null): string {
  if (bytes === null || bytes === undefined || !Number.isFinite(bytes)) {
    return "Neznana velikost";
  }
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2).replace(".", ",")} MB`;
}

export function PdfPreview() {
  const { selectedDocument } = useDocumentStore();
  const canvasRef = useRef<HTMLCanvasElement | null>(null);

  const [numPages, setNumPages] = useState<number>(1);
  const [pageNumber, setPageNumber] = useState<number>(1);
  const [scale, setScale] = useState<number>(1.15);
  const [rotation, setRotation] = useState<number>(0);
  const [renderError, setRenderError] = useState<boolean>(false);
  const [loading, setLoading] = useState<boolean>(false);

  const fileNameForExt =
    selectedDocument?.originalFileName ||
    selectedDocument?.metadata.fileExtension ||
    "";
  const fileExt = extractSafeFileExtension(fileNameForExt);
  const isPdf = !fileExt || fileExt === ".pdf";
  const isImage = isImageFileName(fileNameForExt);
  const isDxf = fileExt === ".dxf";
  const isTextExtractable = isTextExtractableFileName(fileNameForExt);
  const resolvedFileSize = selectedDocument
    ? selectedDocument.fileBytes?.byteLength ??
      selectedDocument.file?.size ??
      selectedDocument.fileSizeBytes ??
      null
    : null;
  const isEmptyFile = resolvedFileSize === 0;

  useEffect(() => {
    setPageNumber(1);
    setRotation(0);
    setRenderError(false);
  }, [selectedDocument?.uid]);

  useEffect(() => {
    if (!selectedDocument || !isPdf || isEmptyFile) {
      setLoading(false);
      setRenderError(false);
      return;
    }
    let cancelled = false;
    let renderTask: { cancel: () => void } | null = null;

    const renderPage = async () => {
      setLoading(true);
      setRenderError(false);

      try {
        const pdfjsLib = await import("pdfjs-dist");
        pdfjsLib.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";

        // Vedno podaj ločeno kopijo bajtov (.slice()), da pdf.js worker ne odklopi (detach) glavnega bufferja.
        const pdfData = selectedDocument.fileBytes
          ? selectedDocument.fileBytes.slice()
          : selectedDocument.file
          ? new Uint8Array(await selectedDocument.file.arrayBuffer()).slice()
          : await (async () => {
              if (!selectedDocument.previewUrl) {
                throw new Error("Datoteka ni dosegljiva v pomnilniku brskalnika.");
              }
              const res = await fetch(selectedDocument.previewUrl);
              if (!res.ok) throw new Error("PDF ni dosegljiv.");
              return new Uint8Array(await res.arrayBuffer());
            })();
        const loadingTask = pdfjsLib.getDocument({ data: pdfData });
        const pdf = await loadingTask.promise;

        if (cancelled) return;
        setNumPages(pdf.numPages);

        const safePage = Math.min(Math.max(1, pageNumber), pdf.numPages);
        if (safePage !== pageNumber) {
          setPageNumber(safePage);
        }

        const page = await pdf.getPage(safePage);
        if (cancelled) return;

        const viewport = page.getViewport({ scale, rotation });
        const canvas = canvasRef.current;
        if (!canvas) return;

        const context = canvas.getContext("2d");
        if (!context) return;

        const dpr = window.devicePixelRatio || 1;
        canvas.width = Math.floor(viewport.width * dpr);
        canvas.height = Math.floor(viewport.height * dpr);
        canvas.style.width = `${Math.floor(viewport.width)}px`;
        canvas.style.height = `${Math.floor(viewport.height)}px`;

        context.setTransform(dpr, 0, 0, dpr, 0, 0);

        const task = page.render({
          canvasContext: context,
          viewport,
        });
        renderTask = task;
        await task.promise;
      } catch {
        if (!cancelled) {
          setRenderError(true);
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };

    renderPage();

    return () => {
      cancelled = true;
      if (renderTask) {
        try {
          renderTask.cancel();
        } catch {
          // Ignore cancellation error
        }
      }
    };
  }, [selectedDocument, isPdf, isEmptyFile, pageNumber, scale, rotation]);

  if (!selectedDocument) {
    return (
      <div className="flex h-full min-h-[360px] flex-col items-center justify-center rounded-xl border border-slate-200/80 bg-white p-6 text-center dark:border-slate-800 dark:bg-[#111113] lg:min-h-0">
        <FileSearch className="mb-3 h-9 w-9 text-slate-300 dark:text-zinc-700" />
        <p className="text-sm font-medium text-slate-600 dark:text-zinc-300">
          Predogled dokumenta
        </p>
        <p className="mt-1 max-w-xs text-xs text-slate-400 dark:text-zinc-500">
          Izberite dokument na levi strani za ogled izvirnika ob urejanju metapodatkov.
        </p>
      </div>
    );
  }

  return (
    <div className="flex h-full flex-col overflow-hidden rounded-xl border border-slate-200/80 bg-white dark:border-slate-800 dark:bg-[#111113]">
      <div className="flex items-center justify-center border-b border-slate-200/80 bg-white px-3 py-1.5 dark:border-slate-800 dark:bg-[#111113]">
        <div className="inline-flex items-center gap-1 rounded-lg bg-[#F8FAFC] px-1.5 py-0.5 ring-1 ring-slate-200/70 dark:bg-[#09090B] dark:ring-slate-800">
          {isPdf && !isEmptyFile ? (
            <>
              <button
                type="button"
                disabled={pageNumber <= 1}
                onClick={() => setPageNumber((p) => Math.max(1, p - 1))}
                title="Prejšnja stran"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] disabled:opacity-35 dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <ChevronLeft className="h-3.5 w-3.5" />
              </button>
              <span className="px-1.5 font-mono text-[11px] text-slate-600 dark:text-zinc-300">
                {pageNumber} / {numPages}
              </span>
              <button
                type="button"
                disabled={pageNumber >= numPages}
                onClick={() => setPageNumber((p) => Math.min(numPages, p + 1))}
                title="Naslednja stran"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] disabled:opacity-35 dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <ChevronRight className="h-3.5 w-3.5" />
              </button>

              <span className="mx-1 h-3.5 w-px bg-slate-200 dark:bg-slate-800" />
            </>
          ) : (
            <span className="px-2 font-mono text-[11px] font-semibold text-slate-600 dark:text-zinc-300">
              {isEmptyFile
                ? "PRAZNA DATOTEKA (0 B)"
                : fileExt
                ? fileExt.slice(1).toUpperCase()
                : "DATOTEKA"}
            </span>
          )}

          {(isPdf || isImage) && !isEmptyFile && (
            <>
              <button
                type="button"
                onClick={() =>
                  setScale((s) => Math.max(0.6, +(s - 0.15).toFixed(2)))
                }
                title="Pomanjšaj"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <ZoomOut className="h-3.5 w-3.5" />
              </button>
              <span className="w-10 text-center font-mono text-[11px] text-slate-600 dark:text-zinc-300">
                {Math.round(scale * 100)}%
              </span>
              <button
                type="button"
                onClick={() =>
                  setScale((s) => Math.min(2.2, +(s + 0.15).toFixed(2)))
                }
                title="Povečaj"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <ZoomIn className="h-3.5 w-3.5" />
              </button>

              <span className="mx-1 h-3.5 w-px bg-slate-200 dark:bg-slate-800" />

              <button
                type="button"
                onClick={() => setRotation((r) => (r + 90) % 360)}
                title="Obrni za 90°"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <RotateCw className="h-3.5 w-3.5" />
              </button>
            </>
          )}
          {selectedDocument.previewUrl && (
            <>
              <a
                href={selectedDocument.previewUrl}
                target="_blank"
                rel="noopener noreferrer"
                title="Odpri v novem zavihku"
                aria-label="Odpri v novem zavihku"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <ExternalLink className="h-3.5 w-3.5" />
              </a>
              <a
                href={selectedDocument.previewUrl}
                download={selectedDocument.originalFileName}
                title="Prenesi izvirno datoteko"
                aria-label="Prenesi izvirno datoteko"
                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-800 dark:hover:text-zinc-100"
              >
                <Download className="h-3.5 w-3.5" />
              </a>
            </>
          )}
        </div>
      </div>

      <div className="quiet-scroll relative flex-1 overflow-auto bg-slate-100/80 p-3 dark:bg-[#09090B]">
        {loading && (
          <div className="animate-soft-fade absolute right-3 top-3 z-10 inline-flex items-center gap-1.5 rounded-md bg-white/95 px-2.5 py-1 text-[11px] font-medium text-slate-500 shadow-sm ring-1 ring-slate-200/80 dark:bg-zinc-900/95 dark:text-zinc-400 dark:ring-slate-800">
            <span className="h-1.5 w-1.5 animate-pulse rounded-full bg-[#0F766E] dark:bg-[#14B8A6]" />
            <span>Nalagam...</span>
          </div>
        )}

        {isEmptyFile ? (
          <div className="flex h-full min-h-[420px] flex-col items-center justify-center rounded-lg border border-dashed border-amber-300/80 bg-white/90 p-6 text-center dark:border-amber-800/60 dark:bg-[#111113]">
            <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-xl bg-amber-50 text-amber-600 dark:bg-amber-950/50 dark:text-amber-400">
              <FileText className="h-6 w-6" />
            </div>
            <p className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              Prazna datoteka za ročni vpis
            </p>
            <p className="mt-1 max-w-sm text-xs text-slate-500 dark:text-zinc-400">
              Datoteka{" "}
              <span className="font-mono font-medium text-slate-700 dark:text-zinc-200">
                {selectedDocument.originalFileName}
              </span>{" "}
              ima velikost 0 B (npr. rezervirana za ročne zapiske). Vnesite podatke ročno v desnem stolpcu in potrdite dokument.
            </p>
          </div>
        ) : isImage ? (
          <div className="flex min-h-full items-center justify-center p-2">
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img
              src={selectedDocument.previewUrl}
              alt={selectedDocument.originalFileName}
              style={{
                transform: `scale(${scale}) rotate(${rotation}deg)`,
                transformOrigin: "center center",
              }}
              className="max-h-[75vh] max-w-full rounded bg-white object-contain shadow-sm ring-1 ring-slate-200/80 transition-transform dark:ring-slate-800"
            />
          </div>
        ) : isTextExtractable &&
          !(isDxf && selectedDocument.provider === "manual" && !selectedDocument.extractedTextPreview) ? (
          <div className="flex h-full min-h-[420px] flex-col rounded-lg border border-slate-200/80 bg-white/95 p-4 dark:border-slate-800 dark:bg-[#111113]">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 pb-3 dark:border-slate-800">
              <div className="flex min-w-0 items-center gap-2.5">
                <div
                  className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ${
                    isDxf
                      ? "bg-teal-500/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                      : "bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                  }`}
                >
                  {isDxf ? (
                    <FileCode2 className="h-5 w-5" />
                  ) : (
                    <FileText className="h-5 w-5" />
                  )}
                </div>
                <div className="min-w-0">
                  <div className="flex items-center gap-1.5">
                    <span className="rounded bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-slate-700 dark:bg-zinc-800 dark:text-zinc-200">
                      {fileExt ? fileExt.slice(1).toUpperCase() : "BESEDILO"}
                    </span>
                    <span className="font-mono text-[11px] text-slate-500 dark:text-zinc-400">
                      {formatFileSize(resolvedFileSize)}
                    </span>
                  </div>
                  <p className="mt-0.5 truncate text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                    {selectedDocument.originalFileName}
                  </p>
                </div>
              </div>

              <a
                href={selectedDocument.previewUrl}
                download={selectedDocument.originalFileName}
                className="inline-flex shrink-0 items-center gap-1.5 rounded-lg border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-[11px] font-medium text-[#0F172A] transition-colors hover:bg-slate-100 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:hover:bg-zinc-900"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Prenesi izvirno datoteko</span>
              </a>
            </div>

            <div className="mt-3 flex min-h-0 flex-1 flex-col">
              <p className="mb-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400 dark:text-zinc-500">
                {isDxf
                  ? "Izvleček slojev in besedil iz DXF načrta"
                  : "Izvleček vsebine za predogled"}
              </p>
              {selectedDocument.extractedTextPreview ? (
                <pre className="flex-1 overflow-auto whitespace-pre-wrap break-words rounded-lg border border-slate-200/80 bg-[#F8FAFC] p-3 font-mono text-[11px] leading-relaxed text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300">
                  {selectedDocument.extractedTextPreview}
                </pre>
              ) : selectedDocument.status === "queued" ||
                selectedDocument.status === "processing" ? (
                <div className="flex flex-1 items-center justify-center rounded-lg border border-dashed border-slate-200/80 bg-[#F8FAFC] p-6 text-center text-xs text-slate-500 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-400">
                  {isDxf
                    ? "Izvleček slojev in besedil iz DXF načrta se pripravlja..."
                    : "Izvleček besedila se pripravlja med obdelavo dokumenta..."}
                </div>
              ) : (
                <div className="flex flex-1 items-center justify-center rounded-lg border border-dashed border-slate-200/80 bg-[#F8FAFC] p-6 text-center text-xs text-slate-500 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-400">
                  Iz datoteke ni bilo mogoče prikazati besedilnega predogleda. Uporabite gumb za prenos izvirne datoteke.
                </div>
              )}
            </div>
          </div>
        ) : !isPdf ? (
          <div className="flex h-full min-h-[420px] flex-col items-center justify-center rounded-lg border border-slate-200/80 bg-white/95 p-6 text-center dark:border-slate-800 dark:bg-[#111113]">
            <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-xl bg-violet-500/10 text-violet-600 dark:bg-violet-500/15 dark:text-violet-300">
              <FileCode2 className="h-6 w-6" />
            </div>
            <div className="flex items-center gap-1.5">
              <span className="rounded-md bg-slate-100 px-2 py-0.5 font-mono text-[11px] font-semibold text-slate-700 dark:bg-zinc-800 dark:text-zinc-200">
                {fileExt ? fileExt.slice(1).toUpperCase() : "DOKUMENT"}
              </span>
              <span className="rounded-md bg-slate-100 px-2 py-0.5 font-mono text-[11px] text-slate-500 dark:bg-zinc-800 dark:text-zinc-400">
                {formatFileSize(resolvedFileSize)}
              </span>
            </div>
            <p className="mt-2 max-w-md break-all text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              {selectedDocument.originalFileName}
            </p>
            <p className="mt-1 max-w-sm text-xs text-slate-500 dark:text-zinc-400">
              Predogled in samodejno branje v brskalniku za format{" "}
              <span className="font-mono">{fileExt || "datoteke"}</span> nista na voljo. Podatke vnesite ročno na desni strani — izvirna končnica datoteke bo pri shranjevanju ohranjena.
            </p>
            <a
              href={selectedDocument.previewUrl}
              download={selectedDocument.originalFileName}
              className="mt-4 inline-flex items-center gap-1.5 rounded-lg border border-slate-200/80 bg-[#F8FAFC] px-3 py-1.5 text-xs font-medium text-[#0F172A] transition-colors hover:bg-slate-100 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:hover:bg-zinc-900"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Prenesi izvirno datoteko</span>
            </a>
          </div>
        ) : renderError ? (
          <div className="flex h-full min-h-[420px] flex-col items-center justify-center rounded-lg border border-slate-200/80 bg-white/95 p-6 text-center dark:border-slate-800 dark:bg-[#111113]">
            <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-xl bg-amber-50 text-amber-600 dark:bg-amber-950/50 dark:text-amber-400">
              <FileText className="h-6 w-6" />
            </div>
            <p className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              Predogled PDF dokumenta ni na voljo
            </p>
            <p className="mt-1 max-w-sm text-xs text-slate-500 dark:text-zinc-400">
              Datoteke ni bilo mogoče izrisati v vgrajenem pregledovalniku PDF.js. Prenesite izvirno datoteko za ogled v varnem lokalnem pregledovalniku.
            </p>
            {selectedDocument.previewUrl && (
              <a
                href={selectedDocument.previewUrl}
                download={selectedDocument.originalFileName}
                className="mt-4 inline-flex items-center gap-1.5 rounded-lg border border-slate-200/80 bg-[#F8FAFC] px-3 py-1.5 text-xs font-medium text-[#0F172A] transition-colors hover:bg-slate-100 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:hover:bg-zinc-900"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Prenesi PDF datoteko</span>
              </a>
            )}
          </div>
        ) : (
          <div className="flex min-h-full items-start justify-center">
            <canvas
              ref={canvasRef}
              className={`rounded bg-white shadow-sm ring-1 ring-slate-200/80 transition-opacity duration-200 ease-out dark:ring-slate-800 ${
                loading ? "opacity-60" : "opacity-100"
              }`}
            />
          </div>
        )}
      </div>
    </div>
  );
}
