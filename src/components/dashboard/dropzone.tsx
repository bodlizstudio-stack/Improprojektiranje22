"use client";

import { AlertCircle, FileUp, Plus, X } from "lucide-react";
import { useRef, useState } from "react";
import { useDocumentStore } from "@/context/document-store";

export function Dropzone() {
  const {
    uploadFiles,
    uploadError,
    setUploadError,
    maxUploadMb,
  } = useDocumentStore();
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [draggingLocal, setDraggingLocal] = useState(false);

  const openFilePicker = () => {
    inputRef.current?.click();
  };

  return (
    <div className="space-y-1.5">
      <input
        ref={inputRef}
        id="workspace-file-upload"
        type="file"
        multiple
        accept=".pdf,.jpg,.jpeg,.png,.webp,.docx,.xlsx,.txt,.csv,.eml,.dxf,.dwg,.zip"
        className="sr-only"
        tabIndex={-1}
        onChange={async (e) => {
          const picked = e.target.files ? Array.from(e.target.files) : [];
          e.target.value = "";
          if (picked.length > 0) {
            await uploadFiles(picked);
          }
        }}
      />

      <div
        role="button"
        tabIndex={0}
        onClick={openFilePicker}
        onKeyDown={(e) => {
          if (e.target !== e.currentTarget) return;
          if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            openFilePicker();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setDraggingLocal(true);
        }}
        onDragLeave={() => setDraggingLocal(false)}
        onDrop={() => setDraggingLocal(false)}
        className={`group flex cursor-pointer items-center justify-between gap-3 rounded-lg border border-dashed px-3.5 py-2 transition-all duration-200 ease-out ${
          draggingLocal
            ? "border-[#0F766E] bg-teal-50/75 dark:border-[#14B8A6] dark:bg-teal-950/30"
            : "border-slate-300/85 bg-white hover:border-[#0F766E]/60 hover:bg-slate-50/80 dark:border-slate-800 dark:bg-[#111113] dark:hover:border-[#14B8A6]/50 dark:hover:bg-zinc-900/75"
        }`}
      >
        <div className="flex min-w-0 items-center gap-2 text-xs text-slate-600 dark:text-zinc-300">
          <FileUp className="h-3.5 w-3.5 shrink-0 text-[#0F766E] dark:text-[#2DD4BF]" />
          <span className="truncate">
            Povlecite datoteke, mapo ali ZIP sem (PDF, slike, DOCX, XLSX, TXT, EML, DXF, DWG · do {maxUploadMb} MB na datoteko)
          </span>
        </div>
        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            openFilePicker();
          }}
          className="inline-flex shrink-0 items-center gap-1 rounded-md bg-[#0F766E] px-2.5 py-1 text-[11px] font-semibold text-white transition-all duration-200 ease-out hover:bg-[#0D625B] focus:outline-none focus:ring-2 focus:ring-[#0F766E]/40 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
        >
          <Plus className="h-3.5 w-3.5" />
          <span>Dodaj datoteke</span>
        </button>
      </div>

      {uploadError && (
        <div
          role="alert"
          className="animate-soft-fade flex items-start justify-between gap-3 rounded-lg border border-red-200/90 bg-red-50 px-3 py-2 text-xs font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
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
