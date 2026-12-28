"use client";

import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Info,
  X,
} from "lucide-react";
import React, {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useRef,
  useState,
} from "react";

export type ToastTone = "success" | "error" | "warning" | "info";

export interface ToastInput {
  title: string;
  description?: string;
  tone?: ToastTone;
  durationMs?: number;
}

interface ToastItem {
  id: string;
  title: string;
  description?: string;
  tone: ToastTone;
  visible: boolean;
}

interface ToastContextValue {
  showToast: (toast: ToastInput) => void;
  dismissToast: (id: string) => void;
}

const ToastContext = createContext<ToastContextValue | null>(null);

const TONE_STYLES: Record<
  ToastTone,
  { wrapper: string; iconClass: string; Icon: React.ElementType }
> = {
  success: {
    wrapper:
      "border-emerald-200/90 bg-white text-[#0F172A] shadow-lg shadow-emerald-950/5 dark:border-emerald-800/60 dark:bg-[#111113] dark:text-[#FAFAFA]",
    iconClass: "text-emerald-600 dark:text-emerald-400",
    Icon: CheckCircle2,
  },
  error: {
    wrapper:
      "border-red-200/90 bg-white text-[#0F172A] shadow-lg shadow-red-950/5 dark:border-red-800/60 dark:bg-[#111113] dark:text-[#FAFAFA]",
    iconClass: "text-red-600 dark:text-red-400",
    Icon: AlertCircle,
  },
  warning: {
    wrapper:
      "border-amber-200/90 bg-white text-[#0F172A] shadow-lg shadow-amber-950/5 dark:border-amber-800/60 dark:bg-[#111113] dark:text-[#FAFAFA]",
    iconClass: "text-amber-600 dark:text-amber-400",
    Icon: AlertTriangle,
  },
  info: {
    wrapper:
      "border-slate-200/90 bg-white text-[#0F172A] shadow-lg shadow-slate-950/5 dark:border-slate-700/80 dark:bg-[#111113] dark:text-[#FAFAFA]",
    iconClass: "text-[#0F766E] dark:text-[#2DD4BF]",
    Icon: Info,
  },
};

export function ToastProvider({ children }: { children: React.ReactNode }) {
  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const timersRef = useRef<Map<string, ReturnType<typeof setTimeout>>>(
    new Map()
  );

  const removeToastImmediately = useCallback((id: string) => {
    const existing = timersRef.current.get(id);
    if (existing) {
      clearTimeout(existing);
      timersRef.current.delete(id);
    }
    setToasts((prev) => prev.filter((item) => item.id !== id));
  }, []);

  const dismissToast = useCallback(
    (id: string) => {
      const existing = timersRef.current.get(id);
      if (existing) {
        clearTimeout(existing);
        timersRef.current.delete(id);
      }
      setToasts((prev) =>
        prev.map((item) =>
          item.id === id ? { ...item, visible: false } : item
        )
      );
      const exitTimer = setTimeout(() => {
        removeToastImmediately(id);
      }, 220);
      timersRef.current.set(id, exitTimer);
    },
    [removeToastImmediately]
  );

  const showToast = useCallback(
    ({ title, description, tone = "info", durationMs = 3600 }: ToastInput) => {
      const id =
        typeof crypto !== "undefined" && "randomUUID" in crypto
          ? crypto.randomUUID()
          : `${Date.now()}-${Math.random().toString(16).slice(2)}`;

      setToasts((prev) => [
        ...prev.slice(-3),
        { id, title, description, tone, visible: false },
      ]);

      requestAnimationFrame(() => {
        setToasts((prev) =>
          prev.map((item) =>
            item.id === id ? { ...item, visible: true } : item
          )
        );
      });

      const autoTimer = setTimeout(() => {
        dismissToast(id);
      }, durationMs);
      timersRef.current.set(id, autoTimer);
    },
    [dismissToast]
  );

  useEffect(() => {
    const map = timersRef.current;
    return () => {
      for (const timer of map.values()) {
        clearTimeout(timer);
      }
      map.clear();
    };
  }, []);

  return (
    <ToastContext.Provider value={{ showToast, dismissToast }}>
      {children}
      <div
        aria-live="polite"
        aria-atomic="false"
        className="pointer-events-none fixed bottom-4 right-4 z-[80] flex w-[calc(100%-2rem)] max-w-sm flex-col gap-2"
      >
        {toasts.map((toast) => {
          const style = TONE_STYLES[toast.tone];
          const Icon = style.Icon;
          return (
            <div
              key={toast.id}
              role="status"
              className={`pointer-events-auto flex items-start gap-2.5 rounded-xl border px-3.5 py-2.5 backdrop-blur-sm transition-all duration-200 ease-out ${
                style.wrapper
              } ${
                toast.visible
                  ? "translate-y-0 scale-100 opacity-100"
                  : "translate-y-2 scale-[0.98] opacity-0"
              }`}
            >
              <Icon className={`mt-0.5 h-4 w-4 shrink-0 ${style.iconClass}`} />
              <div className="min-w-0 flex-1">
                <p className="text-xs font-semibold leading-snug">
                  {toast.title}
                </p>
                {toast.description && (
                  <p className="mt-0.5 text-[11px] leading-snug text-slate-500 dark:text-zinc-400">
                    {toast.description}
                  </p>
                )}
              </div>
              <button
                type="button"
                onClick={() => dismissToast(toast.id)}
                aria-label="Zapri obvestilo"
                className="rounded p-0.5 text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-zinc-800 dark:hover:text-zinc-200"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          );
        })}
      </div>
    </ToastContext.Provider>
  );
}

export function useToast(): ToastContextValue {
  const ctx = useContext(ToastContext);
  if (!ctx) {
    return {
      showToast: () => {},
      dismissToast: () => {},
    };
  }
  return ctx;
}
