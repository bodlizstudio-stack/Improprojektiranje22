export function BrandLogo({
  subtitle = "Dokumentni center",
  compact = false,
}: {
  subtitle?: string;
  compact?: boolean;
}) {
  return (
    <div className="flex items-center gap-2.5 select-none">
      <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-[#0F766E] text-white shadow-sm ring-1 ring-inset ring-white/15 dark:bg-[#14B8A6] dark:text-[#09090B]">
        <svg
          viewBox="0 0 24 24"
          className="h-5 w-5"
          fill="none"
          stroke="currentColor"
          strokeWidth="2"
          strokeLinecap="square"
          strokeLinejoin="miter"
          aria-hidden="true"
        >
          <path d="M4 20V6l8-3 8 3v14" />
          <path d="M4 20h16" />
          <path d="M9 20v-7h6v7" />
          <path d="M9 9h6" />
        </svg>
      </div>
      <div className="leading-tight">
        <div className="flex items-center gap-1.5">
          <span className="text-sm font-bold tracking-tight text-[#0F172A] dark:text-[#FAFAFA]">
            INPRO GROUP
          </span>
          {!compact && (
            <span className="hidden rounded bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-medium text-slate-600 dark:bg-[#27272A] dark:text-zinc-300 sm:inline-block">
              v1.0
            </span>
          )}
        </div>
        {subtitle && (
          <p className="text-[11px] font-medium text-slate-500 dark:text-zinc-400">
            {subtitle}
          </p>
        )}
      </div>
    </div>
  );
}
