"use client";

import {
  Cpu,
  FileSpreadsheet,
  LayoutDashboard,
  LogOut,
  Settings,
} from "lucide-react";
import Link from "next/link";
import { usePathname, useRouter } from "next/navigation";
import { useState } from "react";
import { BrandLogo } from "@/components/brand-logo";
import { SettingsModal } from "@/components/settings-modal";
import { ThemeToggle } from "@/components/theme-toggle";
import { useDocumentStore } from "@/context/document-store";

export function AppHeader() {
  const pathname = usePathname();
  const router = useRouter();
  const {
    aiInfo,
    aiUsage,
    geminiModel,
    queueSpeed,
    confirmedDocuments,
    documents,
    userEmail,
    storageMode,
    clearBrowserWorkspaceOnLogout,
  } = useDocumentStore();
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [loggingOut, setLoggingOut] = useState(false);
  const [logoutConfirmOpen, setLogoutConfirmOpen] = useState(false);

  const performServerLogout = async (clearBrowserData: boolean) => {
    setLoggingOut(true);
    try {
      if (clearBrowserData && storageMode === "browser") {
        await clearBrowserWorkspaceOnLogout();
      }
      await fetch("/api/auth/logout", { method: "POST" });
    } finally {
      setLogoutConfirmOpen(false);
      router.push("/login");
      router.refresh();
    }
  };

  const handleLogoutClick = async () => {
    if (
      storageMode === "browser" &&
      (documents.length > 0 || confirmedDocuments.length > 0)
    ) {
      setLogoutConfirmOpen(true);
      return;
    }
    await performServerLogout(storageMode === "browser");
  };

  const navItems = [
    {
      href: "/dashboard",
      label: "Delovna miza",
      icon: LayoutDashboard,
      badge: documents.length > 0 ? documents.length : null,
    },
    {
      href: "/evidenca",
      label: "Tabela & Izvoz",
      icon: FileSpreadsheet,
      badge: confirmedDocuments.length > 0 ? confirmedDocuments.length : null,
    },
  ];

  return (
    <>
      <header className="sticky top-0 z-30 border-b border-slate-200/80 bg-white/95 backdrop-blur dark:border-slate-800 dark:bg-[#0C0C0E]/95">
        <div className="mx-auto flex h-12 max-w-[1800px] items-center justify-between gap-3 px-4 lg:px-6">
          <div className="flex items-center gap-5">
            <Link href="/dashboard" className="focus:outline-none">
              <BrandLogo compact subtitle="" />
            </Link>

            <nav
              className="flex items-center gap-1 rounded-lg bg-slate-100/80 p-0.5 dark:bg-zinc-900"
              aria-label="Glavna navigacija"
            >
              {navItems.map((item) => {
                const active = pathname === item.href;
                const Icon = item.icon;
                return (
                  <Link
                    key={item.href}
                    href={item.href}
                    className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium transition-colors ${
                      active
                        ? "bg-white text-[#0F172A] shadow-sm dark:bg-[#18181B] dark:text-[#FAFAFA]"
                        : "text-slate-600 hover:text-slate-900 dark:text-zinc-400 dark:hover:text-zinc-100"
                    }`}
                  >
                    <Icon
                      className={`h-3.5 w-3.5 ${
                        active ? "text-[#0F766E] dark:text-[#2DD4BF]" : ""
                      }`}
                    />
                    <span>{item.label}</span>
                    {item.badge !== null && (
                      <span
                        className={`rounded-full px-1.5 py-0.2 font-mono text-[10px] font-semibold ${
                          active
                            ? "bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                            : "bg-slate-200/80 text-slate-600 dark:bg-zinc-800 dark:text-zinc-400"
                        }`}
                      >
                        {item.badge}
                      </span>
                    )}
                  </Link>
                );
              })}
            </nav>
          </div>

          <div className="flex items-center gap-1.5">
            {(() => {
              const showUsage = aiInfo.mode === "gemini" && aiUsage !== null;
              const pctUsed = aiUsage?.percentUsed ?? 0;
              const barColor =
                pctUsed >= 85
                  ? "bg-red-500"
                  : pctUsed >= 65
                  ? "bg-amber-500"
                  : "bg-[#0F766E] dark:bg-[#14B8A6]";
              const tooltipText =
                aiInfo.fallbackReason ||
                `Aktivni AI: ${
                  aiInfo.mode === "gemini"
                    ? `Gemini (${geminiModel.replace(/^gemini-/, "")})`
                    : aiInfo.label
                }${
                  showUsage
                    ? ` · Danes porabljeno: ${aiUsage.usedToday}/${aiUsage.dailyLimit} zahtevkov (še ${aiUsage.remainingToday} na voljo · ${aiUsage.totalTokensToday.toLocaleString("sl-SI")} žetonov)`
                    : ""
                } · Hitrost: ${
                  queueSpeed === "auto"
                    ? "plačljivi API · samodejno hitro (~0,6 s)"
                    : queueSpeed === "free_safe"
                    ? "13 s premor"
                    : "0,5 s premor"
                } · Klikni za graf porabe in nastavitve`;

              return (
                <button
                  type="button"
                  onClick={() => setSettingsOpen(true)}
                  title={tooltipText}
                  className="hidden items-center gap-2 rounded-md px-2 py-1 text-[11px] font-medium text-slate-600 transition-colors hover:bg-slate-100 hover:text-[#0F172A] dark:text-zinc-400 dark:hover:bg-zinc-900 dark:hover:text-zinc-100 sm:inline-flex"
                >
                  <Cpu className="h-3.5 w-3.5 shrink-0 text-[#0F766E] dark:text-[#2DD4BF]" />
                  <span>
                    {aiInfo.mode === "gemini"
                      ? `Gemini ${geminiModel.replace(/^gemini-/, "")}`
                      : aiInfo.label}
                  </span>
                  {showUsage && (
                    <span className="inline-flex items-center gap-1.5 border-l border-slate-200/90 pl-2 dark:border-slate-700/80">
                      <span className="h-1.5 w-12 overflow-hidden rounded-full bg-slate-200/90 dark:bg-zinc-800">
                        <span
                          className={`block h-full rounded-full transition-all ${barColor}`}
                          style={{
                            width: `${Math.min(100, Math.max(pctUsed, aiUsage.usedToday > 0 ? 4 : 0))}%`,
                          }}
                        />
                      </span>
                      <span className="font-mono text-[10px] text-slate-700 dark:text-zinc-300">
                        {aiUsage.usedToday}/{aiUsage.dailyLimit}
                      </span>
                      <span className="hidden font-mono text-[10px] text-slate-400 dark:text-zinc-500 xl:inline">
                        ({aiUsage.percentRemaining}%)
                      </span>
                    </span>
                  )}
                </button>
              );
            })()}

            {userEmail && (
              <span className="hidden text-[11px] text-slate-400 dark:text-zinc-500 xl:inline">
                · {userEmail}
              </span>
            )}

            <button
              type="button"
              onClick={() => setSettingsOpen(true)}
              title="Nastavitve AI, ID in podjetij"
              className="inline-flex h-8 items-center gap-1.5 rounded-md px-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-100 hover:text-[#0F172A] dark:text-zinc-300 dark:hover:bg-zinc-900"
            >
              <Settings className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Nastavitve</span>
            </button>

            <ThemeToggle />

            <button
              type="button"
              onClick={handleLogoutClick}
              disabled={loggingOut}
              title="Odjava iz sistema"
              className="inline-flex h-8 items-center gap-1.5 rounded-md px-2 text-xs font-medium text-slate-500 transition-colors hover:bg-red-50 hover:text-red-600 disabled:opacity-50 dark:text-zinc-400 dark:hover:bg-red-950/40 dark:hover:text-red-400"
            >
              <LogOut className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Odjava</span>
            </button>
          </div>
        </div>
      </header>

      {logoutConfirmOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-xs"
          role="dialog"
          aria-modal="true"
          aria-labelledby="logout-dialog-title"
        >
          <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-6 shadow-xl dark:border-slate-800 dark:bg-[#111113]">
            <h2
              id="logout-dialog-title"
              className="text-base font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
            >
              Odjava iz spletnega načina
            </h2>
            <p className="mt-2 text-xs leading-relaxed text-slate-600 dark:text-zinc-400">
              V pomnilniku tega brskalnika so shranjeni dokumenti in evidenca. Na deljenih računalnikih priporočamo izbris lokalnih dokumentov ob odjavi.
            </p>
            <div className="mt-5 flex flex-col gap-2">
              <button
                type="button"
                disabled={loggingOut}
                onClick={() => void performServerLogout(true)}
                className="inline-flex w-full items-center justify-center rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
              >
                Odjava in izbris lokalnih dokumentov iz brskalnika
              </button>
              <button
                type="button"
                disabled={loggingOut}
                onClick={() => void performServerLogout(false)}
                className="inline-flex w-full items-center justify-center rounded-lg border border-slate-200 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 disabled:opacity-50 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300 dark:hover:bg-zinc-900"
              >
                Samo odjava (ohrani v brskalniku)
              </button>
              <button
                type="button"
                disabled={loggingOut}
                onClick={() => setLogoutConfirmOpen(false)}
                className="inline-flex w-full items-center justify-center rounded-lg px-4 py-1.5 text-xs font-medium text-slate-500 transition-colors hover:text-slate-700 dark:text-zinc-400 dark:hover:text-zinc-200"
              >
                Prekliči
              </button>
            </div>
          </div>
        </div>
      )}

      {settingsOpen && (
        <SettingsModal
          open={settingsOpen}
          onClose={() => setSettingsOpen(false)}
        />
      )}
    </>
  );
}
