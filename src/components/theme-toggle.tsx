"use client";

import { Moon, Sun } from "lucide-react";
import { useTheme } from "next-themes";
import { useEffect, useState } from "react";

export function ThemeToggle() {
  const { resolvedTheme, setTheme } = useTheme();
  const [mounted, setMounted] = useState(false);

  useEffect(() => {
    setMounted(true);
  }, []);

  if (!mounted) {
    return (
      <button
        type="button"
        aria-label="Preklop teme"
        className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 bg-[#F8FAFC] text-slate-600 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-300"
      >
        <Sun className="h-4 w-4 opacity-50" />
      </button>
    );
  }

  const isDark = resolvedTheme === "dark";

  return (
    <button
      type="button"
      onClick={() => setTheme(isDark ? "light" : "dark")}
      title={isDark ? "Preklopi na svetlo temo" : "Preklopi na temno temo"}
      aria-label={isDark ? "Preklopi na svetlo temo" : "Preklopi na temno temo"}
      className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-slate-200 bg-[#F8FAFC] px-2.5 text-xs font-medium text-slate-700 transition-colors hover:border-slate-300 hover:bg-slate-100 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:border-zinc-600 dark:hover:bg-zinc-800"
    >
      {isDark ? (
        <>
          <Sun className="h-4 w-4 text-amber-400" />
          <span className="hidden sm:inline">Svetla</span>
        </>
      ) : (
        <>
          <Moon className="h-4 w-4 text-[#1E3A5F]" />
          <span className="hidden sm:inline">Temna</span>
        </>
      )}
    </button>
  );
}
