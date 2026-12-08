"use client";

import { CheckCircle2, Clock, Loader2, Pause, Play, X } from "lucide-react";
import { useEffect, useState } from "react";
import {
  computeBatchElapsedMs,
  formatBatchDuration,
  formatElapsedSeconds,
  useDocumentStore,
} from "@/context/document-store";

export function QueueProgressBar() {
  const {
    queueProgress,
    pauseQueue,
    resumeQueue,
    dismissBatchTimerSummary,
  } = useDocumentStore();
  const [nowMs, setNowMs] = useState(() => Date.now());

  const { batchTimer } = queueProgress;
  const showCompletedBanner =
    !queueProgress.active &&
    !queueProgress.paused &&
    queueProgress.cooldownSeconds === 0 &&
    batchTimer.status === "completed" &&
    !queueProgress.batchSummaryDismissed;

  const isAnyTimerTicking =
    batchTimer.status === "running" ||
    (queueProgress.active &&
      !queueProgress.paused &&
      queueProgress.cooldownSeconds === 0 &&
      queueProgress.currentProcessingStartedAt !== null);

  useEffect(() => {
    if (!isAnyTimerTicking) return;
    setNowMs(Date.now());
    const id = setInterval(() => {
      setNowMs(Date.now());
    }, 1000);
    return () => clearInterval(id);
  }, [
    isAnyTimerTicking,
    batchTimer.runningSince,
    queueProgress.currentProcessingStartedAt,
  ]);

  const shouldRender =
    queueProgress.active ||
    queueProgress.paused ||
    queueProgress.cooldownSeconds > 0 ||
    showCompletedBanner;

  if (!shouldRender) return null;

  const batchElapsedMs = computeBatchElapsedMs(batchTimer, nowMs);
  const batchElapsedText = formatBatchDuration(batchElapsedMs);

  if (showCompletedBanner) {
    return (
      <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-emerald-200/90 bg-emerald-50/75 px-3 py-2 text-emerald-900 dark:border-emerald-900/60 dark:bg-emerald-950/35 dark:text-emerald-200">
        <div className="flex min-w-0 items-center gap-2 text-xs">
          <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" />
          <span className="font-semibold">
            AI pregled zaključen ({batchTimer.completedDocs}/
            {batchTimer.totalDocs})
          </span>
          <span className="text-emerald-700/90 dark:text-emerald-300/90">
            · Skupni čas:{" "}
            <strong className="font-mono tabular-nums">
              {batchElapsedText}
            </strong>
          </span>
        </div>

        <button
          type="button"
          onClick={dismissBatchTimerSummary}
          title="Skrij povzetek časa obdelave"
          aria-label="Skrij povzetek časa obdelave"
          className="rounded p-1 text-emerald-700 transition-colors hover:bg-emerald-100 dark:text-emerald-300 dark:hover:bg-emerald-900/40"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>
    );
  }

  const total = Math.max(1, queueProgress.total);
  const completed = Math.min(queueProgress.completed, total);
  const percent = Math.min(100, Math.round((completed / total) * 100));

  return (
    <div
      className={`flex flex-wrap items-center justify-between gap-3 rounded-lg border px-3 py-2 ${
        queueProgress.paused
          ? "border-amber-200/90 bg-amber-50/50 dark:border-amber-800/60 dark:bg-amber-950/25"
          : "border-slate-200/80 bg-white dark:border-slate-800 dark:bg-[#111113]"
      }`}
    >
      <div className="flex min-w-0 flex-1 items-center gap-2.5">
        {queueProgress.paused ? (
          <Pause className="h-3.5 w-3.5 shrink-0 text-amber-500" />
        ) : queueProgress.cooldownSeconds > 0 ? (
          <Clock className="h-3.5 w-3.5 shrink-0 animate-pulse text-amber-500" />
        ) : (
          <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin text-[#0F766E] dark:text-[#2DD4BF]" />
        )}

        <div className="min-w-0 flex-1">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
            <span className="font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              {queueProgress.paused
                ? `AI na premoru (${completed}/${total})`
                : queueProgress.cooldownSeconds > 0
                ? `Omejitev API – nadaljujem čez ${queueProgress.cooldownSeconds} s (${completed}/${total})`
                : `AI obdeluje ${Math.min(completed + 1, total)}/${total}`}
            </span>

            {batchTimer.status !== "idle" && (
              <span
                className={`rounded px-1.5 py-0.5 font-mono text-[11px] font-semibold tabular-nums ${
                  queueProgress.paused
                    ? "bg-amber-100/90 text-amber-900 dark:bg-amber-950/60 dark:text-amber-200"
                    : "bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                }`}
              >
                Skupaj: {batchElapsedText}
                {queueProgress.paused ? " (ustavljeno)" : ""}
              </span>
            )}

            {queueProgress.currentFileName &&
              !queueProgress.paused &&
              queueProgress.cooldownSeconds === 0 && (
                <>
                  {queueProgress.currentProcessingStartedAt !== null && (
                    <span className="rounded bg-sky-100 px-1.5 py-0.5 font-mono text-[10px] font-semibold tabular-nums text-sky-700 dark:bg-sky-950/60 dark:text-sky-300">
                      trenutni:{" "}
                      {formatElapsedSeconds(
                        queueProgress.currentProcessingStartedAt,
                        nowMs
                      )}
                    </span>
                  )}
                  <span className="max-w-[240px] truncate font-mono text-[11px] text-slate-500 dark:text-zinc-400">
                    · {queueProgress.currentFileName}
                  </span>
                </>
              )}

            <span className="text-[11px] text-slate-400 dark:text-zinc-500">
              · Premor {(queueProgress.currentDelayMs / 1000).toFixed(1)} s
            </span>
          </div>

          <div className="mt-1.5 h-1.5 w-full overflow-hidden rounded-full bg-slate-100 dark:bg-zinc-800">
            <div
              className={`h-full rounded-full transition-all duration-300 ${
                queueProgress.paused || queueProgress.cooldownSeconds > 0
                  ? "bg-amber-500"
                  : "bg-[#0F766E] dark:bg-[#14B8A6]"
              }`}
              style={{ width: `${percent}%` }}
            />
          </div>
        </div>
      </div>

      <button
        type="button"
        onClick={queueProgress.paused ? resumeQueue : pauseQueue}
        className="inline-flex shrink-0 items-center gap-1.5 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:border-[#0F766E]/50 hover:text-[#0F766E] dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:hover:text-[#2DD4BF]"
      >
        {queueProgress.paused ? (
          <>
            <Play className="h-3 w-3" />
            <span>Nadaljuj</span>
          </>
        ) : (
          <>
            <Pause className="h-3 w-3" />
            <span>Pavza</span>
          </>
        )}
      </button>
    </div>
  );
}
