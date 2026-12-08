"use client";

import { AlertCircle, FileUp, Plus, X } from "lucide-react";
import { useRef, useState } from "react";
import { useDocumentStore } from "@/context/document-store";
import { extractDroppedFilesFromDataTransfer } from "@/lib/upload-reader";

export function Dropzone() {
  const {
    documents,
    uploadFiles,
    uploadError,
    setUploadError,
    maxUploadMb,
    storageMode,
  } = useDocumentStore();
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [dragging, setDragging] = useState(false);

  const hasDocuments = documents.length > 0;

  const handleFiles = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    await uploadFiles(Array.from(fileList));
  };

  return (
    <div className="space-y-1.5">
      <div
        role="button"
        tabIndex={0}
        onClick={() => inputRef.current?.click()}
        onKeyDown={(e) => {
          if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            inputRef.current?.click();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={async (e) => {
          e.preventDefault();
          setDragging(false);
          const filesPromise = extractDroppedFilesFromDataTransfer(
            e.dataTransfer
          );
          const dropped = await filesPromise;
          if (dropped.length > 0) {
            await uploadFiles(dropped);
          }
        }}
        className={`group cursor-pointer border border-dashed transition-colors ${
          hasDocuments
            ? "flex items-center justify-between gap-3 rounded-lg px-3 py-1.5"
            : "flex items-center justify-between gap-4 rounded-xl px-6 py-7"
        } ${
          dragging
            ? "border-[#0F766E] bg-teal-50/70 dark:border-[#14B8A6] dark:bg-teal-950/30"
            : "border-slate-300/90 bg-white hover:border-[#0F766E]/60 hover:bg-slate-50/70 dark:border-slate-800 dark:bg-[#111113] dark:hover:border-[#14B8A6]/50 dark:hover:bg-zinc-900/80"
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          multiple
          accept=".pdf,.jpg,.jpeg,.png,.webp,.docx,.xlsx,.txt,.csv,.eml,.dxf,.dwg,.zip"
          className="hidden"
          onChange={async (e) => {
            const picked = e.target.files ? Array.from(e.target.files) : [];
            if (picked.length > 0) {
              await uploadFiles(picked);
            }
            if (inputRef.current) {
              inputRef.current.value = "";
            }
          }}
        />

        {hasDocuments ? (
          <>
            <div className="flex items-center gap-2 text-xs text-slate-500 dark:text-zinc-400">
              <FileUp className="h-3.5 w-3.5 text-[#0F766E] dark:text-[#2DD4BF]" />
              <span>
                Povlecite dodatne datoteke sem (PDF, slike, DOCX, XLSX, TXT, EML, DXF, DWG ali ZIP · največ {maxUploadMb} MB{storageMode === "browser" ? " na datoteko za AI branje" : ""})
              </span>
            </div>
            <span className="inline-flex shrink-0 items-center gap-1 rounded-md bg-[#0F766E] px-2.5 py-1 text-[11px] font-semibold text-white transition-colors group-hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B]">
              <Plus className="h-3.5 w-3.5" />
              <span>Dodaj datoteke</span>
            </span>
          </>
        ) : (
          <div className="flex w-full flex-col items-center justify-center py-2 text-center sm:flex-row sm:justify-between sm:text-left">
            <div className="flex items-center gap-3.5">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
                <FileUp className="h-5 w-5" />
              </div>
              <div>
                <p className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  Povlecite dokumente sem ali kliknite za nalaganje
                </p>
                <p className="mt-0.5 text-xs text-slate-500 dark:text-zinc-400">
                  Podprto: PDF, slike (JPG, PNG, WEBP), Word/Excel/besedila (DOCX, XLSX, TXT, EML), CAD (DXF, DWG) ter ZIP arhivi · največ {maxUploadMb} MB{storageMode === "browser" ? " na datoteko za AI branje" : ""}
                </p>
              </div>
            </div>
            <span className="mt-3 inline-flex shrink-0 items-center gap-1.5 rounded-lg bg-[#0F766E] px-3.5 py-2 text-xs font-semibold text-white group-hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B] sm:mt-0">
              <Plus className="h-3.5 w-3.5" />
              <span>Izberi datoteke</span>
            </span>
          </div>
        )}
      </div>

      {uploadError && (
        <div
          role="alert"
          className="flex items-start justify-between gap-3 rounded-lg border border-red-200/80 bg-red-50 px-3 py-2 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
        >
          <div className="flex items-start gap-2">
            <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
            <span className="whitespace-pre-line">{uploadError}</span>
          </div>
          <button
            type="button"
            onClick={() => setUploadError(null)}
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
