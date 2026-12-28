import { AppHeader } from "@/components/app-header";
import { DocumentStoreProvider } from "@/context/document-store";
import { ToastProvider } from "@/context/toast-store";

export default function ProtectedLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <ToastProvider>
      <DocumentStoreProvider>
        <div className="flex min-h-screen flex-col bg-[#F8FAFC] dark:bg-[#09090B]">
          <AppHeader />
          <main className="flex-1">{children}</main>
        </div>
      </DocumentStoreProvider>
    </ToastProvider>
  );
}
