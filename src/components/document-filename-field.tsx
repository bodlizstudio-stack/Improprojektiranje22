"use client";

import {
  generateDocumentFilename,
  type DocumentMetadata,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";

export function DocumentFilenameField({
  meta,
  filenameOptions,
  disabled = false,
  onChange,
}: {
  meta: DocumentMetadata;
  filenameOptions?: FilenameRenderOptions;
  disabled?: boolean;
  onChange: (nextCustomName: string) => void;
}) {
  const autoFilename = generateDocumentFilename(
    { ...meta, imeDatotekePoMeri: "" },
    filenameOptions
  );
  const customName = meta.imeDatotekePoMeri?.trim() ?? "";
  const isManual = customName.length > 0;
  const liveFilename = generateDocumentFilename(meta, filenameOptions);
  const inputValue = isManual ? meta.imeDatotekePoMeri : autoFilename;

  return (
    <div>
      <div className="flex items-center justify-between gap-2">
        <div className="flex items-center gap-1.5">
          <span className="text-[10px] font-semibold uppercase tracking-wider text-slate-400 dark:text-zinc-500">
            Ime datoteke
          </span>
          <span
            className={`rounded-full px-1.5 py-0.5 text-[10px] font-medium ${
              isManual
                ? "bg-amber-100 text-amber-800 dark:bg-amber-950/50 dark:text-amber-200"
                : filenameOptions
                ? "bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]"
                : "bg-slate-100 text-slate-500 dark:bg-zinc-800 dark:text-zinc-400"
            }`}
          >
            {isManual ? "Ročno" : filenameOptions ? "Po meri" : "Privzeto"}
          </span>
        </div>
        {isManual && !disabled && (
          <button
            type="button"
            onClick={() => onChange("")}
            className="text-[11px] font-medium text-[#0F766E] hover:underline dark:text-[#2DD4BF]"
          >
            Samodejno ime
          </button>
        )}
      </div>
      <input
        type="text"
        value={inputValue}
        disabled={disabled}
        onChange={(e) => onChange(e.target.value)}
        spellCheck={false}
        aria-label="Ime datoteke"
        title="Tukaj lahko ročno spremenite ime te datoteke"
        className={`mt-1 w-full rounded-md border px-2.5 py-1.5 font-mono text-[11px] leading-snug focus:outline-none ${
          disabled
            ? "cursor-not-allowed border-slate-200/80 bg-slate-100/70 text-slate-600 dark:border-slate-800 dark:bg-zinc-900/70 dark:text-zinc-400"
            : "border-slate-200/80 bg-[#F8FAFC] text-[#0F172A] focus:border-[#0F766E] focus:bg-white dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-200 dark:focus:border-[#14B8A6]"
        }`}
      />
      {isManual && liveFilename !== inputValue && (
        <p className="mt-1 break-all text-[10px] text-slate-500 dark:text-zinc-400">
          Shrani se kot: {liveFilename}
        </p>
      )}
    </div>
  );
}
