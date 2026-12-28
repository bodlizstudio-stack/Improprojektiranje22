"use client";

import { FileUp } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { useDocumentStore } from "@/context/document-store";
import { extractDroppedFilesFromDataTransfer } from "@/lib/upload-reader";

function isFileDragEvent(e: DragEvent): boolean {
  const types = e.dataTransfer?.types;
  if (!types) return false;
  return Array.from(types).includes("Files");
}

export function GlobalDropOverlay() {
  const { uploadFiles } = useDocumentStore();
  const dragCounterRef = useRef(0);
  const [active, setActive] = useState(false);

  useEffect(() => {
    const handleDragEnter = (e: DragEvent) => {
      if (!isFileDragEvent(e)) return;
      e.preventDefault();
      dragCounterRef.current += 1;
      if (dragCounterRef.current === 1) {
        setActive(true);
      }
    };

    const handleDragOver = (e: DragEvent) => {
      if (!isFileDragEvent(e)) return;
      e.preventDefault();
      if (e.dataTransfer) {
        e.dataTransfer.dropEffect = "copy";
      }
    };

    const handleDragLeave = (e: DragEvent) => {
      if (!isFileDragEvent(e)) return;
      dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
      if (dragCounterRef.current === 0) {
        setActive(false);
      }
    };

    const handleDrop = (e: DragEvent) => {
      if (!isFileDragEvent(e)) {
        dragCounterRef.current = 0;
        setActive(false);
        return;
      }
      e.preventDefault();
      dragCounterRef.current = 0;
      setActive(false);

      if (!e.dataTransfer) return;
      void extractDroppedFilesFromDataTransfer(e.dataTransfer).then(
        async (dropped) => {
          if (dropped.length > 0) {
            await uploadFiles(dropped);
          }
        }
      );
    };

    const handleWindowBlur = () => {
      dragCounterRef.current = 0;
      setActive(false);
    };

    window.addEventListener("dragenter", handleDragEnter);
    window.addEventListener("dragover", handleDragOver);
    window.addEventListener("dragleave", handleDragLeave);
    window.addEventListener("drop", handleDrop);
    window.addEventListener("dragend", handleWindowBlur);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      window.removeEventListener("dragenter", handleDragEnter);
      window.removeEventListener("dragover", handleDragOver);
      window.removeEventListener("dragleave", handleDragLeave);
      window.removeEventListener("drop", handleDrop);
      window.removeEventListener("dragend", handleWindowBlur);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [uploadFiles]);

  if (!active) return null;

  return (
    <div
      aria-hidden={!active}
      className="pointer-events-none fixed inset-0 z-50 flex items-center justify-center bg-[#0F766E]/10 p-6 backdrop-blur-sm transition-all duration-200 ease-out dark:bg-[#14B8A6]/10"
    >
      <div className="flex max-w-md scale-100 flex-col items-center rounded-2xl border-2 border-dashed border-[#0F766E] bg-white/95 px-10 py-9 text-center shadow-2xl transition-transform duration-200 ease-out dark:border-[#14B8A6] dark:bg-[#111113]/95">
        <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
          <FileUp className="h-6 w-6" />
        </div>
        <p className="text-base font-semibold tracking-tight text-[#0F172A] dark:text-[#FAFAFA]">
          Spustite datoteke za dodajanje v obdelavo
        </p>
        <p className="mt-1 text-xs text-slate-500 dark:text-zinc-400">
          PDF, slike, Word, Excel, EML, TXT, CAD ali ZIP arhiv
        </p>
      </div>
    </div>
  );
}
