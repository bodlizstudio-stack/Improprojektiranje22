"use client";

import { Clock, Loader2, Pause, Play } from "lucide-react";
import { useDocumentStore } from "@/context/document-store";

export function QueueProgressBar() {
  const { queueProgress, pauseQueue, resumeQueue } = useDocumentStore();

  const shouldRender =
    queueProgress.active ||
    queueProgress.paused ||
    queueProgress.cooldownSeconds > 0;

  if (!shouldRender) return null;

  const total = Math.max(1, queueProgress.total);
  const completed = Math.min(queueProgress.completed, total);
  const percent = Math.min(100, Math.round((completed / total) * 100));

  return (
    <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-slate-200/80 bg-white px-3 py-2 dark:border-slate-800 dark:bg-[#111113]">
      <div className="flex min-w-0 flex-1 items-center gap-2.5">
        {queueProgress.paused ? (
          <Pause className="h-3.5 w-3.5 shrink-0 text-amber-500" />
        ) : queueProgress.cooldownSeconds > 0 ? (
          <Clock className="h-3.5 w-3.5 shrink-0 text-amber-500 animate-pulse" />
        ) : (
          <Loader2 className="h-3.5 w-3.5 shrink-0 animate-spin text-[#0F766E] dark:text-[#2DD4BF]" />
        )}

        <div className="min-w-0 flex-1">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
            <span className="font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              {queueProgress.paused
                ? `Čakalna vrsta začasno ustavljena (${completed} / ${total})`
                : queueProgress.cooldownSeconds > 0
                ? `Omejitev API – nadaljujem čez ${queueProgress.cooldownSeconds} s (${completed} / ${total})`
                : `AI obdeluje ${Math.min(completed + 1, total)} / ${total}`}
            </span>

            {queueProgress.currentFileName &&
              !queueProgress.paused &&
              queueProgress.cooldownSeconds === 0 && (
                <span className="max-w-[260px] truncate font-mono text-[11px] text-slate-500 dark:text-zinc-400">
                  · {queueProgress.currentFileName}
                </span>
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
