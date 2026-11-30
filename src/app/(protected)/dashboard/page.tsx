"use client";

import { BatchDateBar } from "@/components/dashboard/batch-date-bar";
import { DocumentList } from "@/components/dashboard/document-list";
import { Dropzone } from "@/components/dashboard/dropzone";
import { MetadataEditor } from "@/components/dashboard/metadata-editor";
import { PdfPreview } from "@/components/dashboard/pdf-preview";
import { QueueProgressBar } from "@/components/dashboard/queue-progress-bar";

export default function DashboardPage() {
  return (
    <div className="mx-auto flex max-w-[1800px] flex-col gap-2.5 px-4 py-3 lg:h-[calc(100vh-3rem)] lg:px-6">
      <BatchDateBar />
      <Dropzone />
      <QueueProgressBar />

      <div className="grid min-h-0 flex-1 grid-cols-1 gap-3 lg:grid-cols-[260px_minmax(0,1fr)_390px] xl:grid-cols-[280px_minmax(0,1fr)_420px]">
        <div className="min-h-[240px] min-w-0 lg:min-h-0">
          <DocumentList />
        </div>
        <div className="min-h-[480px] min-w-0 lg:min-h-0">
          <PdfPreview />
        </div>
        <div className="min-h-[480px] min-w-0 lg:min-h-0">
          <MetadataEditor />
        </div>
      </div>
    </div>
  );
}
