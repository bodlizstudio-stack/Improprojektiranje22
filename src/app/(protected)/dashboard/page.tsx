"use client";

import { useEffect } from "react";
import { BatchDateBar } from "@/components/dashboard/batch-date-bar";
import { DocumentList } from "@/components/dashboard/document-list";
import { Dropzone } from "@/components/dashboard/dropzone";
import { GlobalDropOverlay } from "@/components/dashboard/global-drop-overlay";
import { MetadataEditor } from "@/components/dashboard/metadata-editor";
import { PdfPreview } from "@/components/dashboard/pdf-preview";
import { QueueProgressBar } from "@/components/dashboard/queue-progress-bar";
import { useDocumentStore } from "@/context/document-store";
import { useToast } from "@/context/toast-store";

export default function DashboardPage() {
  const {
    documents,
    selectedUid,
    selectedDocument,
    selectDocument,
    confirmDocument,
  } = useDocumentStore();
  const { showToast } = useToast();

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('[role="dialog"]')) return;

      if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
        if (!selectedDocument) return;
        if (
          selectedDocument.status === "confirmed" ||
          selectedDocument.status === "queued" ||
          selectedDocument.status === "processing"
        ) {
          return;
        }
        e.preventDefault();
        const res = confirmDocument(selectedDocument.uid);
        if (res.ok) {
          showToast({
            title: `Dokument #${selectedDocument.metadata.id} potrjen`,
            description:
              selectedDocument.metadata.naslovnik ||
              selectedDocument.originalFileName,
            tone: "success",
            durationMs: 2400,
          });
        } else {
          showToast({
            title: "Potrditev ni mogoča",
            description: res.error || "Preverite obvezna polja.",
            tone: "warning",
          });
        }
        return;
      }

      if (e.altKey && (e.key === "ArrowDown" || e.key === "ArrowUp")) {
        if (documents.length === 0) return;
        e.preventDefault();
        const currentIdx = documents.findIndex((d) => d.uid === selectedUid);
        if (currentIdx === -1) {
          selectDocument(documents[0]!.uid);
          return;
        }
        const delta = e.key === "ArrowDown" ? 1 : -1;
        const nextIdx = Math.min(
          documents.length - 1,
          Math.max(0, currentIdx + delta)
        );
        if (nextIdx !== currentIdx) {
          selectDocument(documents[nextIdx]!.uid);
        }
      }
    };

    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [
    documents,
    selectedUid,
    selectedDocument,
    selectDocument,
    confirmDocument,
    showToast,
  ]);

  return (
    <div className="mx-auto flex max-w-[1800px] flex-col gap-2.5 overflow-x-hidden px-4 py-3 lg:h-[calc(100vh-3rem)] lg:overflow-hidden lg:px-6">
      <GlobalDropOverlay />
      <BatchDateBar />
      <Dropzone />
      <QueueProgressBar />

      <div className="grid min-h-0 flex-1 grid-cols-1 gap-3 lg:grid-cols-[270px_minmax(0,1fr)_395px] xl:grid-cols-[276px_minmax(0,1fr)_410px]">
        <div className="min-h-[240px] min-w-0 lg:min-h-0">
          <DocumentList />
        </div>
        <div className="min-h-[360px] min-w-0 lg:min-h-0">
          <PdfPreview />
        </div>
        <div className="min-h-[360px] min-w-0 lg:min-h-0">
          <MetadataEditor />
        </div>
      </div>
    </div>
  );
}
