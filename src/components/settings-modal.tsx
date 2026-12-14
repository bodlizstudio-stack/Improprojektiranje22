"use client";

import { Cpu, FolderOpen, Plus, Trash2, X } from "lucide-react";
import { useState } from "react";
import { AiUsageChart } from "@/components/ai-usage-chart";
import { ExcelLinkBar } from "@/components/excel-link-bar";
import { useDocumentStore } from "@/context/document-store";
import type {
  AllowedGeminiModel,
  QueueSpeedMode,
} from "@/lib/ai/types";
import type { CompanyOption } from "@/lib/schemas/document";

const GEMINI_MODEL_OPTIONS: Array<{
  value: AllowedGeminiModel;
  label: string;
}> = [
  {
    value: "gemini-3.5-flash-lite",
    label: "gemini-3.5-flash-lite (priporočeno za brezplačni test – višja kvota)",
  },
  {
    value: "gemini-flash-lite-latest",
    label: "gemini-flash-lite-latest (samodejno najnovejši lite model)",
  },
  {
    value: "gemini-2.5-flash",
    label: "gemini-2.5-flash (natančen – omejena brezplačna kvota)",
  },
  {
    value: "gemini-3.8-flash",
    label: "gemini-3.8-flash (najnovejši polni model)",
  },
];

export function SettingsModal({
  open,
  onClose,
}: {
  open: boolean;
  onClose: () => void;
}) {
  const {
    startingId,
    companies,
    geminiModel,
    queueSpeed,
    archiveInfo,
    storageMode,
    maxUploadMb,
    updateSettings,
  } = useDocumentStore();

  const [draftStartingId, setDraftStartingId] = useState<string>(
    String(startingId)
  );
  const [draftCompanies, setDraftCompanies] =
    useState<CompanyOption[]>(companies);
  const [draftGeminiModel, setDraftGeminiModel] =
    useState<AllowedGeminiModel>(geminiModel);
  const [draftQueueSpeed, setDraftQueueSpeed] =
    useState<QueueSpeedMode>(queueSpeed);
  const [newCode, setNewCode] = useState("");
  const [newName, setNewName] = useState("");
  const [newAliases, setNewAliases] = useState("");
  const [error, setError] = useState<string | null>(null);

  if (!open) return null;

  const handleAddCompany = () => {
    setError(null);
    const code = newCode.trim();
    const name = newName.trim().toUpperCase();
    if (!code || !name) {
      setError("Vnesite šifro in naziv podjetja.");
      return;
    }
    if (draftCompanies.some((c) => c.code === code)) {
      setError(`Podjetje s šifro ${code} že obstaja.`);
      return;
    }
    const aliases = newAliases
      .split(",")
      .map((a) => a.trim().toUpperCase())
      .filter(Boolean);

    setDraftCompanies([...draftCompanies, { code, name, aliases }]);
    setNewCode("");
    setNewName("");
    setNewAliases("");
  };

  const handleRemoveCompany = (code: string) => {
    if (draftCompanies.length <= 1) {
      setError("V evidenci mora ostati vsaj eno podjetje.");
      return;
    }
    setDraftCompanies(draftCompanies.filter((c) => c.code !== code));
  };

  const handleSave = () => {
    const parsedId = Number(draftStartingId);
    if (!Number.isInteger(parsedId) || parsedId < 1) {
      setError("Začetni ID mora biti pozitivno celo število.");
      return;
    }
    updateSettings({
      startingId: parsedId,
      companies: draftCompanies,
      geminiModel: draftGeminiModel,
      queueSpeed: draftQueueSpeed,
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-sm">
      <div className="max-h-[90vh] w-full max-w-xl overflow-y-auto rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-[#27272A] dark:bg-[#18181B]">
        <div className="flex items-center justify-between border-b border-slate-200 pb-3 dark:border-[#27272A]">
          <div>
            <h2 className="text-base font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              Nastavitve delovne mize
            </h2>
            <p className="text-xs text-slate-500 dark:text-zinc-400">
              AI model, hitrost obdelave, začetna številka ID in šifrant podjetij.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zapri nastavitve"
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:text-zinc-400 dark:hover:bg-zinc-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mt-4 space-y-5">
          <AiUsageChart previewModel={draftGeminiModel} />

          <div className="space-y-3 rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
            <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
              <Cpu className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
              <span>Nastavitve AI obdelave</span>
            </div>

            <div>
              <label
                htmlFor="settings-gemini-model"
                className="block text-xs font-medium text-slate-700 dark:text-zinc-300"
              >
                Gemini model
              </label>
              <select
                id="settings-gemini-model"
                value={draftGeminiModel}
                onChange={(e) =>
                  setDraftGeminiModel(e.target.value as AllowedGeminiModel)
                }
                className="mt-1.5 w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#18181B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
              >
                {GEMINI_MODEL_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label
                htmlFor="settings-queue-speed"
                className="block text-xs font-medium text-slate-700 dark:text-zinc-300"
              >
                Hitrost obdelave (čakalna vrsta)
              </label>
              <select
                id="settings-queue-speed"
                value={draftQueueSpeed}
                onChange={(e) =>
                  setDraftQueueSpeed(e.target.value as QueueSpeedMode)
                }
                className="mt-1.5 w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#18181B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
              >
                <option value="auto">
                  Plačljivi API / Samodejno hitro – ~0,6 s premor (priporočeno)
                </option>
                <option value="fast">
                  Zelo hitro – 0,5 s fiksni premor
                </option>
                <option value="free_safe">
                  Brezplačni API (fiksno varno – 13 s premor med dokumenti)
                </option>
              </select>
              <p className="mt-1 text-[11px] text-slate-500 dark:text-zinc-400">
                Privzeti hitri način za plačljivi Gemini API (Tier 1): obdeluje z ~0,6 s premorom in se samodejno upočasni ter počaka le ob morebitni napaki 429/503.
              </p>
            </div>
          </div>

          <div className="space-y-2.5">
            <label
              htmlFor="starting-id"
              className="block text-xs font-medium text-slate-700 dark:text-zinc-300"
            >
              Začetna številka ID (privzeto 70001)
            </label>
            <input
              id="starting-id"
              type="number"
              min={1}
              value={draftStartingId}
              onChange={(e) => setDraftStartingId(e.target.value)}
              className="mt-1.5 w-44 rounded-lg border border-slate-200 bg-[#F8FAFC] px-3 py-2 font-mono text-sm text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
            />
            <ExcelLinkBar
              variant="compact"
              onImported={(nextId) => setDraftStartingId(String(nextId))}
            />
          </div>

          {storageMode === "browser" ? (
            <div className="space-y-2 rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  <FolderOpen className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
                  <span>Spletni način shranjevanja</span>
                </div>
                <span className="rounded bg-[#0F766E]/10 px-2 py-0.5 font-mono text-[10px] font-semibold text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
                  Brskalnik · Prenosi
                </span>
              </div>
              <p className="text-xs leading-relaxed text-slate-600 dark:text-zinc-300">
                Vse potrjene in preimenovane datoteke (PDF/datoteke, ZIP arhiv
                in Excel <span className="font-mono">.xlsx</span>) se prenašajo
                neposredno v vašo privzeto mapo{" "}
                <strong>Prenosi (Downloads)</strong>.
              </p>
              <p className="text-[11px] leading-relaxed text-slate-500 dark:text-zinc-400">
                Seznam potrjenih dokumentov in zadnja številka ID se shranjujeta
                izključno v vašem brskalniku do izvoza ali čiščenja (na strežniku
                se nič ne shranjuje). Največja dovoljena velikost posamezne
                datoteke za AI branje je{" "}
                <strong className="font-mono">{maxUploadMb} MB</strong>.
              </p>
            </div>
          ) : (
            <div className="space-y-2 rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  <FolderOpen className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
                  <span>Lokalni arhiv dokumentov</span>
                </div>
                <span className="rounded bg-[#0F766E]/10 px-2 py-0.5 font-mono text-[10px] font-semibold text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
                  {archiveInfo?.configuredValue || "./data/arhiv"}
                </span>
              </div>
              <p className="break-all rounded-md border border-slate-200 bg-white px-2.5 py-1.5 font-mono text-[11px] text-[#0F172A] dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200">
                {archiveInfo?.resolvedPath ?? "./data/arhiv"}
              </p>
              <p className="text-[11px] text-slate-500 dark:text-zinc-400">
                Struktura podmap:{" "}
                <span className="font-mono">
                  &lt;LETO&gt;/&lt;LETO-MESEC&gt;/&lt;DD.MM.LLLL&gt;/
                </span>{" "}
                · Evidenca:{" "}
                <span className="font-mono">
                  {archiveInfo?.ledgerPath ?? "./data/evidenca.json"}
                </span>
              </p>
            </div>
          )}

          <div>
            <p className="mb-1 text-xs font-medium text-slate-700 dark:text-zinc-300">
              Šifrant podjetij
            </p>
            <p className="mb-2 text-[11px] text-slate-500 dark:text-zinc-400">
              Privzeto: šifra 6 = INPRO GROUP D.O.O., šifra 1 = INPRO 22 DESIGN
              (design, FZCO, čoln, privez, Hotel Malin). Šifra 5 ostane ločena.
            </p>
            <div className="max-h-48 space-y-1.5 overflow-y-auto pr-1">
              {draftCompanies.map((company) => (
                <div
                  key={company.code}
                  className="flex items-center justify-between rounded-lg border border-slate-200 bg-[#F8FAFC] px-3 py-2 text-xs dark:border-[#27272A] dark:bg-[#09090B]"
                >
                  <div>
                    <span className="mr-2 inline-block rounded bg-[#0F766E]/10 px-1.5 py-0.5 font-mono font-semibold text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#14B8A6]">
                      {company.code}
                    </span>
                    <span className="font-medium text-[#0F172A] dark:text-[#FAFAFA]">
                      {company.name}
                    </span>
                    {company.aliases.length > 0 && (
                      <span className="ml-2 text-[11px] text-slate-500 dark:text-zinc-400">
                        ({company.aliases.join(", ")})
                      </span>
                    )}
                  </div>
                  <button
                    type="button"
                    onClick={() => handleRemoveCompany(company.code)}
                    title="Odstrani podjetje"
                    className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40 dark:hover:text-red-400"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>

            <div className="mt-3 grid grid-cols-1 gap-2 rounded-lg border border-dashed border-slate-300 p-3 dark:border-zinc-700 sm:grid-cols-12">
              <input
                type="text"
                placeholder="Šifra (npr. 6)"
                value={newCode}
                onChange={(e) => setNewCode(e.target.value)}
                className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-3"
              />
              <input
                type="text"
                placeholder="Naziv podjetja"
                value={newName}
                onChange={(e) => setNewName(e.target.value)}
                className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-5"
              />
              <input
                type="text"
                placeholder="Vzdevki (vejica)"
                value={newAliases}
                onChange={(e) => setNewAliases(e.target.value)}
                className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-4"
              />
              <button
                type="button"
                onClick={handleAddCompany}
                className="inline-flex items-center justify-center gap-1 rounded-md bg-slate-900 px-3 py-1.5 text-xs font-medium text-white hover:bg-slate-800 dark:bg-zinc-100 dark:text-zinc-900 dark:hover:bg-zinc-200 sm:col-span-12"
              >
                <Plus className="h-3.5 w-3.5" />
                Dodaj podjetje v šifrant
              </button>
            </div>
          </div>

          {error && (
            <p className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700 dark:border-red-900/50 dark:bg-red-950/40 dark:text-red-300">
              {error}
            </p>
          )}
        </div>

        <div className="mt-6 flex items-center justify-end gap-2 border-t border-slate-200 pt-4 dark:border-[#27272A]">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-[#27272A] dark:text-zinc-300 dark:hover:bg-zinc-800"
          >
            Prekliči
          </button>
          <button
            type="button"
            onClick={handleSave}
            className="rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
          >
            Shrani nastavitve
          </button>
        </div>
      </div>
    </div>
  );
}
