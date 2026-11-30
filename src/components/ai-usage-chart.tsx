"use client";

import { Activity, RotateCcw, Sparkles } from "lucide-react";
import { useEffect, useState } from "react";
import { useDocumentStore } from "@/context/document-store";
import type { AllowedGeminiModel } from "@/lib/ai/types";

function formatCompactNumber(value: number): string {
  if (value >= 1_000_000) {
    return `${(value / 1_000_000).toFixed(1).replace(".", ",")}M`;
  }
  if (value >= 1_000) {
    return `${(value / 1_000).toFixed(1).replace(".", ",")}k`;
  }
  return value.toLocaleString("sl-SI");
}

export function AiUsageChart({
  previewModel,
}: {
  previewModel?: AllowedGeminiModel;
}) {
  const {
    aiUsage,
    aiInfo,
    geminiModel,
    refreshAiUsage,
    updateAiUsageSettings,
  } = useDocumentStore();

  const [limitInput, setLimitInput] = useState<string>("");
  const [busy, setBusy] = useState<boolean>(false);
  const [statusError, setStatusError] = useState<string | null>(null);

  useEffect(() => {
    setLimitInput(
      aiUsage?.customDailyLimit !== null &&
        aiUsage?.customDailyLimit !== undefined
        ? String(aiUsage.customDailyLimit)
        : ""
    );
  }, [aiUsage?.customDailyLimit]);

  useEffect(() => {
    void refreshAiUsage(previewModel ?? geminiModel);
  }, [previewModel, geminiModel, refreshAiUsage]);

  if (!aiUsage) {
    return (
      <div className="rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 text-xs text-slate-500 dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-400">
        Nalagam pregled porabe AI...
      </div>
    );
  }

  const pctUsed = Math.min(100, Math.max(0, aiUsage.percentUsed));
  const pctRemaining = Math.min(100, Math.max(0, aiUsage.percentRemaining));

  const ringStroke =
    pctUsed >= 85
      ? "#EF4444"
      : pctUsed >= 65
      ? "#F59E0B"
      : "#0F766E";

  const radius = 38;
  const circumference = 2 * Math.PI * radius;
  const remainingArc = (pctRemaining / 100) * circumference;

  const maxDayRequests = Math.max(
    1,
    ...aiUsage.last7Days.map((d) => d.requests)
  );

  const handleSaveLimit = async () => {
    setStatusError(null);
    const trimmed = limitInput.trim();
    if (!trimmed) {
      setBusy(true);
      try {
        await updateAiUsageSettings({ dailyRequestLimit: null });
      } catch (err) {
        setStatusError(
          err instanceof Error ? err.message : "Napaka pri shranjevanju limita."
        );
      } finally {
        setBusy(false);
      }
      return;
    }

    const parsed = Number(trimmed);
    if (!Number.isInteger(parsed) || parsed < 1 || parsed > 1_000_000) {
      setStatusError("Dnevni limit mora biti celo število med 1 in 1.000.000.");
      return;
    }

    setBusy(true);
    try {
      await updateAiUsageSettings({ dailyRequestLimit: parsed });
    } catch (err) {
      setStatusError(
        err instanceof Error ? err.message : "Napaka pri shranjevanju limita."
      );
    } finally {
      setBusy(false);
    }
  };

  const handleResetAutoLimit = async () => {
    setStatusError(null);
    setBusy(true);
    try {
      await updateAiUsageSettings({ dailyRequestLimit: null });
      setLimitInput("");
    } catch (err) {
      setStatusError(
        err instanceof Error ? err.message : "Napaka pri ponastavitvi limita."
      );
    } finally {
      setBusy(false);
    }
  };

  const handleResetToday = async () => {
    setStatusError(null);
    setBusy(true);
    try {
      await updateAiUsageSettings({ resetToday: true });
    } catch (err) {
      setStatusError(
        err instanceof Error ? err.message : "Napaka pri ponastavitvi števca."
      );
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="space-y-3.5 rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
          <Activity className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
          <span>Poraba in razpoložljiva AI kvota (danes)</span>
        </div>
        <span className="inline-flex items-center gap-1 rounded bg-[#0F766E]/10 px-2 py-0.5 font-mono text-[10px] font-semibold text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
          <Sparkles className="h-3 w-3" />
          {aiInfo.mode === "gemini"
            ? aiUsage.activeModel
            : `${aiInfo.label} (lokalno)`}
        </span>
      </div>

      {/* Glavni prikaz: SVG krožni graf + 3 kartice kazalnikov */}
      <div className="grid grid-cols-1 items-center gap-4 sm:grid-cols-12">
        <div className="flex flex-col items-center justify-center sm:col-span-4">
          <div className="relative flex h-24 w-24 items-center justify-center">
            <svg viewBox="0 0 100 100" className="h-full w-full -rotate-90">
              <circle
                cx="50"
                cy="50"
                r={radius}
                fill="none"
                stroke="currentColor"
                strokeWidth="10"
                className="text-slate-200 dark:text-zinc-800"
              />
              <circle
                cx="50"
                cy="50"
                r={radius}
                fill="none"
                stroke={ringStroke}
                strokeWidth="10"
                strokeLinecap="round"
                strokeDasharray={`${remainingArc} ${circumference}`}
              />
            </svg>
            <div className="absolute inset-0 flex flex-col items-center justify-center text-center">
              <span className="font-mono text-base font-bold text-[#0F172A] dark:text-[#FAFAFA]">
                {pctRemaining}%
              </span>
              <span className="text-[10px] text-slate-500 dark:text-zinc-400">
                na voljo
              </span>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-3 gap-2 sm:col-span-8">
          <div className="rounded-md border border-slate-200/90 bg-white px-2.5 py-2 dark:border-[#27272A] dark:bg-[#18181B]">
            <p className="text-[10px] font-medium text-slate-500 dark:text-zinc-400">
              Še na voljo
            </p>
            <p className="mt-0.5 font-mono text-sm font-bold text-[#0F766E] dark:text-[#2DD4BF]">
              {aiUsage.remainingToday.toLocaleString("sl-SI")}
            </p>
            <p className="text-[10px] text-slate-400 dark:text-zinc-500">
              od {aiUsage.dailyLimit.toLocaleString("sl-SI")}
            </p>
          </div>

          <div className="rounded-md border border-slate-200/90 bg-white px-2.5 py-2 dark:border-[#27272A] dark:bg-[#18181B]">
            <p className="text-[10px] font-medium text-slate-500 dark:text-zinc-400">
              Porabljeno
            </p>
            <p className="mt-0.5 font-mono text-sm font-bold text-[#0F172A] dark:text-[#FAFAFA]">
              {aiUsage.usedToday.toLocaleString("sl-SI")}
            </p>
            <p className="text-[10px] text-slate-400 dark:text-zinc-500">
              {pctUsed}% kvote
              {aiUsage.rateLimitsToday > 0 && (
                <span className="ml-1 font-semibold text-amber-600 dark:text-amber-400">
                  · {aiUsage.rateLimitsToday}× 429
                </span>
              )}
            </p>
          </div>

          <div className="rounded-md border border-slate-200/90 bg-white px-2.5 py-2 dark:border-[#27272A] dark:bg-[#18181B]">
            <p className="text-[10px] font-medium text-slate-500 dark:text-zinc-400">
              Žetoni danes
            </p>
            <p className="mt-0.5 font-mono text-sm font-bold text-[#0F172A] dark:text-[#FAFAFA]">
              {formatCompactNumber(aiUsage.totalTokensToday)}
            </p>
            <p
              className="truncate text-[10px] text-slate-400 dark:text-zinc-500"
              title={`Vhodni: ${aiUsage.promptTokensToday.toLocaleString("sl-SI")} · Izhodni: ${aiUsage.outputTokensToday.toLocaleString("sl-SI")}`}
            >
              {formatCompactNumber(aiUsage.promptTokensToday)} in /{" "}
              {formatCompactNumber(aiUsage.outputTokensToday)} out
            </p>
          </div>
        </div>
      </div>

      {/* 7-dnevni stolpčni grafikon */}
      <div className="rounded-md border border-slate-200/90 bg-white p-2.5 dark:border-[#27272A] dark:bg-[#18181B]">
        <div className="mb-2 flex items-center justify-between text-[11px]">
          <span className="font-medium text-slate-600 dark:text-zinc-300">
            Poraba zadnjih 7 dni (št. klicev)
          </span>
          <span className="font-mono text-[10px] text-slate-400 dark:text-zinc-500">
            Skupaj: {aiUsage.totalRequestsAllTime.toLocaleString("sl-SI")} klicev
          </span>
        </div>

        <div className="grid h-20 grid-cols-7 items-end gap-1.5 pt-2">
          {aiUsage.last7Days.map((day, idx) => {
            const isToday = idx === aiUsage.last7Days.length - 1;
            const heightPct =
              day.requests > 0
                ? Math.max(12, Math.round((day.requests / maxDayRequests) * 100))
                : 6;
            return (
              <div
                key={day.date}
                title={`${day.label} (${day.date}): ${day.requests} zahtevkov · ${day.totalTokens.toLocaleString("sl-SI")} žetonov`}
                className="flex h-full flex-col items-center justify-end gap-1"
              >
                <span className="font-mono text-[9px] text-slate-500 dark:text-zinc-400">
                  {day.requests > 0 ? day.requests : ""}
                </span>
                <div className="flex w-full flex-1 items-end justify-center">
                  <div
                    className={`w-full max-w-[26px] rounded-t transition-all ${
                      day.requests === 0
                        ? "bg-slate-200/80 dark:bg-zinc-800"
                        : isToday
                        ? "bg-[#0F766E] dark:bg-[#14B8A6]"
                        : "bg-teal-500/55 dark:bg-teal-600/55"
                    }`}
                    style={{ height: `${heightPct}%` }}
                  />
                </div>
                <span
                  className={`font-mono text-[9px] ${
                    isToday
                      ? "font-semibold text-[#0F766E] dark:text-[#2DD4BF]"
                      : "text-slate-400 dark:text-zinc-500"
                  }`}
                >
                  {day.label}
                </span>
              </div>
            );
          })}
        </div>
      </div>

      {/* Nastavitev dnevnega limita in ponastavitev */}
      <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
        <div className="flex flex-wrap items-center gap-1.5">
          <label
            htmlFor="ai-daily-limit-input"
            className="text-[11px] font-medium text-slate-600 dark:text-zinc-300"
          >
            Dnevni limit:
          </label>
          <input
            id="ai-daily-limit-input"
            type="number"
            min={1}
            max={1000000}
            placeholder={String(aiUsage.dailyLimit)}
            value={limitInput}
            onChange={(e) => setLimitInput(e.target.value)}
            className="w-24 rounded-md border border-slate-200 bg-white px-2 py-1 font-mono text-[11px] text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#18181B] dark:text-[#FAFAFA]"
          />
          <button
            type="button"
            disabled={busy}
            onClick={() => void handleSaveLimit()}
            className="rounded-md bg-[#0F766E] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#0D625B] disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B]"
          >
            Shrani limit
          </button>
          {aiUsage.customDailyLimit !== null && (
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleResetAutoLimit()}
              className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 disabled:opacity-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-300 dark:hover:bg-zinc-800"
            >
              Samodejno
            </button>
          )}
        </div>

        <button
          type="button"
          disabled={busy || aiUsage.usedToday === 0}
          onClick={() => void handleResetToday()}
          title="Ponastavi današnji števec klicev in žetonov na 0"
          className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 disabled:opacity-40 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-300 dark:hover:bg-zinc-800"
        >
          <RotateCcw className="h-3 w-3" />
          <span>Ponastavi danes</span>
        </button>
      </div>

      {statusError && (
        <p className="rounded-md border border-red-200 bg-red-50 px-2.5 py-1 text-[11px] text-red-700 dark:border-red-900/50 dark:bg-red-950/40 dark:text-red-300">
          {statusError}
        </p>
      )}

      <p className="text-[10px] leading-snug text-slate-500 dark:text-zinc-400">
        Opomba: Google Gemini API ne vrača preostale kvote neposredno s strežnika, zato aplikacija natančno beleži vse dejanske klice in porabljene žetone glede na nastavljen dnevni limit.
      </p>
    </div>
  );
}
