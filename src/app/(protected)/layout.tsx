import { AppHeader } from "@/components/app-header";
import { DocumentStoreProvider } from "@/context/document-store";
import { ToastProvider } from "@/context/toast-store";
import { getRuntimeModeInfo } from "@/lib/runtime-mode";

export default function ProtectedLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  const runtime = getRuntimeModeInfo();
  return (
    <ToastProvider>
      <DocumentStoreProvider
        initialStorageMode={runtime.storageMode}
        initialAuthMode={runtime.authMode}
        initialMaxUploadMb={runtime.maxUploadMb}
      >
        <div className="flex min-h-screen flex-col bg-[#F8FAFC] dark:bg-[#09090B]">
          <AppHeader />
          <main className="flex-1">{children}</main>
        </div>
      </DocumentStoreProvider>
    </ToastProvider>
  );
}
