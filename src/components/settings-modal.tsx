"use client";

import {
  Check,
  Cpu,
  Download,
  FolderOpen,
  Pencil,
  Plus,
  RotateCcw,
  Trash2,
  Upload,
  Wand2,
  X,
} from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { z } from "zod";
import { AiUsageChart } from "@/components/ai-usage-chart";
import { ExcelLinkBar } from "@/components/excel-link-bar";
import { FilenameRuleModal } from "@/components/filename-rule-modal";
import { useDocumentStore } from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import {
  isAllowedGeminiModel,
  type AllowedGeminiModel,
  type QueueSpeedMode,
} from "@/lib/ai/types";
import {
  CompanyOptionSchema,
  DEFAULT_COMPANIES,
  DESIGN_COMPANY_CODE,
  DocumentMetadataSchema,
  FilenameRuleConfigSchema,
  MAIN_COMPANY_CODE,
  type CompanyOption,
} from "@/lib/schemas/document";

const GEMINI_MODEL_OPTIONS: Array<{
  value: AllowedGeminiModel;
  label: string;
}> = [
  {
    value: "gemini-3.5-flash-lite",
    label: "gemini-3.5-flash-lite (priporočeno – hitro in ugodno)",
  },
  {
    value: "gemini-flash-lite-latest",
    label: "gemini-flash-lite-latest (samodejno najnovejši lite model)",
  },
  {
    value: "gemini-2.5-flash",
    label: "gemini-2.5-flash (natančen – za zahtevne dokumente)",
  },
  {
    value: "gemini-3.8-flash",
    label: "gemini-3.8-flash (najnovejši polni model)",
  },
];

const PROTECTED_COMPANY_CODES = new Set([
  MAIN_COMPANY_CODE,
  DESIGN_COMPANY_CODE,
]);

const WorkspaceBackupSchema = z.object({
  version: z.number().optional(),
  exportedAt: z.string().optional(),
  startingId: z.number().int().min(1).optional(),
  nextId: z.number().int().min(1).optional(),
  companies: z.array(CompanyOptionSchema).min(1).optional(),
  geminiModel: z.string().optional(),
  queueSpeed: z.enum(["auto", "fast", "free_safe"]).optional(),
  filenameRule: FilenameRuleConfigSchema.optional(),
  confirmedDocuments: z
    .array(
      z.object({
        id: z.string().optional(),
        originalFileName: z.string().min(1),
        fileSizeBytes: z.number().nullable().optional(),
        metadata: DocumentMetadataSchema,
      })
    )
    .optional(),
});

function parseAliasesInput(raw: string): string[] {
  return raw
    .split(",")
    .map((a) => a.trim().toUpperCase())
    .filter(Boolean);
}

export function SettingsModal({
  open,
  onClose,
}: {
  open: boolean;
  onClose: () => void;
}) {
  const { showToast } = useToast();
  const {
    documents,
    startingId,
    nextId,
    companies,
    geminiModel,
    queueSpeed,
    archiveInfo,
    storageMode,
    maxUploadMb,
    confirmedDocuments,
    filenameRule,
    updateSettings,
    updateCompaniesRegistry,
    importWorkspaceBackup,
    resetFilenameRule,
  } = useDocumentStore();

  const unconfirmedDeskCount = documents.filter(
    (doc) => doc.status !== "confirmed"
  ).length;

  const [draftNextId, setDraftNextId] = useState<string>(
    String(nextId || startingId)
  );
  const [renumberUnconfirmed, setRenumberUnconfirmed] = useState(false);
  const [draftCompanies, setDraftCompanies] =
    useState<CompanyOption[]>(companies);
  const [draftGeminiModel, setDraftGeminiModel] =
    useState<AllowedGeminiModel>(geminiModel);
  const [draftQueueSpeed, setDraftQueueSpeed] =
    useState<QueueSpeedMode>(queueSpeed);

  const [newCode, setNewCode] = useState("");
  const [newName, setNewName] = useState("");
  const [newAliases, setNewAliases] = useState("");

  const [editingCode, setEditingCode] = useState<string | null>(null);
  const [editCodeValue, setEditCodeValue] = useState("");
  const [editNameValue, setEditNameValue] = useState("");
  const [editAliasesValue, setEditAliasesValue] = useState("");

  const [ruleModalOpen, setRuleModalOpen] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const importInputRef = useRef<HTMLInputElement | null>(null);
  const wasOpenRef = useRef(false);

  useEffect(() => {
    if (open && !wasOpenRef.current) {
      setDraftNextId(String(nextId));
      setRenumberUnconfirmed(false);
      setDraftCompanies(companies);
      setDraftGeminiModel(geminiModel);
      setDraftQueueSpeed(queueSpeed);
      setNewCode("");
      setNewName("");
      setNewAliases("");
      setEditingCode(null);
      setError(null);
    }
    wasOpenRef.current = open;
  }, [open, nextId, companies, geminiModel, queueSpeed]);

  useEffect(() => {
    if (!open) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape" && !ruleModalOpen) {
        onClose();
      }
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener("keydown", handleKeyDown);
    };
  }, [open, onClose, ruleModalOpen]);

  if (!open) return null;

  const handleAddCompany = () => {
    setError(null);
    const code = newCode.trim();
    const name = newName.trim().toUpperCase();
    if (!code || !name) {
      setError("Vnesite šifro in uradni naziv podjetja.");
      return;
    }
    if (draftCompanies.some((c) => c.code === code)) {
      setError(`Podjetje s šifro ${code} že obstaja.`);
      return;
    }
    const aliases = parseAliasesInput(newAliases);
    const updated = [...draftCompanies, { code, name, aliases }];
    setDraftCompanies(updated);
    updateCompaniesRegistry(updated);
    setNewCode("");
    setNewName("");
    setNewAliases("");
    showToast({
      title: "Podjetje dodano v šifrant",
      description: `${code} – ${name}`,
      tone: "success",
    });
  };

  const handleStartEditCompany = (company: CompanyOption) => {
    setError(null);
    setEditingCode(company.code);
    setEditCodeValue(company.code);
    setEditNameValue(company.name);
    setEditAliasesValue(company.aliases.join(", "));
  };

  const handleConfirmEditCompany = (originalCode: string) => {
    setError(null);
    const targetCode = editCodeValue.trim();
    const targetName = editNameValue.trim().toUpperCase();

    if (!targetCode || !targetName) {
      setError("Šifra in uradni naziv podjetja ne smeta biti prazna.");
      return;
    }
    if (
      targetCode.toUpperCase() !== originalCode.toUpperCase() &&
      draftCompanies.some(
        (c) => c.code.trim().toUpperCase() === targetCode.toUpperCase()
      )
    ) {
      setError(`Podjetje s šifro ${targetCode} že obstaja.`);
      return;
    }
    const aliases = parseAliasesInput(editAliasesValue);
    const updated = draftCompanies.map((c) =>
      c.code === originalCode
        ? { code: targetCode, name: targetName, aliases }
        : c
    );
    setDraftCompanies(updated);
    updateCompaniesRegistry(updated);
    setEditingCode(null);
    showToast({
      title: "Podjetje posodobljeno",
      description: `${targetCode} – ${targetName}`,
      tone: "success",
    });
  };

  const handleRemoveCompany = (code: string) => {
    setError(null);
    if (PROTECTED_COMPANY_CODES.has(code)) {
      setError(
        "Privzeti šifri 6 (INPRO GROUP D.O.O.) in 1 (INPRO 22 DESIGN) sta zaščiteni."
      );
      return;
    }
    if (draftCompanies.length <= 1) {
      setError("V evidenci mora ostati vsaj eno podjetje.");
      return;
    }
    const removed = draftCompanies.find((c) => c.code === code);
    const updated = draftCompanies.filter((c) => c.code !== code);
    setDraftCompanies(updated);
    updateCompaniesRegistry(updated);
    if (editingCode === code) {
      setEditingCode(null);
    }
    showToast({
      title: "Podjetje odstranjeno",
      description: removed ? `${removed.code} – ${removed.name}` : undefined,
      tone: "info",
    });
  };

  const handleResetCompanies = () => {
    setError(null);
    const defaults = DEFAULT_COMPANIES.map((c) => ({
      code: c.code,
      name: c.name,
      aliases: [...c.aliases],
    }));
    setDraftCompanies(defaults);
    updateCompaniesRegistry(defaults);
    setEditingCode(null);
    showToast({
      title: "Šifrant ponastavljen na privzeto",
      description: "Šifra 6 = INPRO GROUP D.O.O., šifra 1 = INPRO 22 DESIGN",
      tone: "success",
    });
  };

  const handleResetFilenameRule = () => {
    resetFilenameRule();
    showToast({
      title: "Pravilo poimenovanja ponastavljeno",
      description: "Aktivno je privzeto pravilo INPRO GROUP.",
      tone: "success",
    });
  };

  const handleExportBackupJson = () => {
    setError(null);
    const today = new Date().toISOString().slice(0, 10);
    const payload = {
      version: 1,
      exportedAt: new Date().toISOString(),
      startingId: Number(draftNextId) || startingId,
      nextId: Number(draftNextId) || nextId,
      companies: draftCompanies,
      geminiModel: draftGeminiModel,
      queueSpeed: draftQueueSpeed,
      filenameRule,
      confirmedDocuments: confirmedDocuments.map((doc) => ({
        id: doc.uid,
        originalFileName: doc.originalFileName,
        fileSizeBytes:
          doc.fileSizeBytes ??
          doc.fileBytes?.byteLength ??
          doc.file?.size ??
          null,
        metadata: doc.metadata,
      })),
    };

    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: "application/json;charset=utf-8",
    });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `INPRO_GROUP_varnostna_kopija_${today}.json`;
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);

    showToast({
      title: "Varnostna kopija (JSON) je izvožena",
      description: `INPRO_GROUP_varnostna_kopija_${today}.json`,
      tone: "success",
    });
  };

  const handleImportBackupJson = async (file: File) => {
    setError(null);
    try {
      const rawText = await file.text();
      const parsedRaw = JSON.parse(rawText);
      const validated = WorkspaceBackupSchema.safeParse(parsedRaw);
      if (!validated.success) {
        setError(
          `Neveljavna varnostna kopija JSON: ${
            validated.error.issues[0]?.message || "preverite strukturo datoteke."
          }`
        );
        return;
      }

      const data = validated.data;
      const resolvedModel =
        data.geminiModel && isAllowedGeminiModel(data.geminiModel)
          ? data.geminiModel
          : undefined;

      const result = importWorkspaceBackup({
        startingId: data.startingId,
        nextId: data.nextId,
        companies: data.companies,
        geminiModel: resolvedModel,
        queueSpeed: data.queueSpeed,
        filenameRule: data.filenameRule,
        confirmedDocuments: data.confirmedDocuments,
      });

      const resolvedNextId = data.nextId ?? data.startingId;
      if (resolvedNextId) setDraftNextId(String(resolvedNextId));
      if (data.companies) setDraftCompanies(data.companies);
      if (resolvedModel) setDraftGeminiModel(resolvedModel);
      if (data.queueSpeed) setDraftQueueSpeed(data.queueSpeed);

      showToast({
        title: "Nastavitve so shranjene",
        description:
          result.importedDocs > 0
            ? `Varnostna kopija uvožena (${result.importedDocs} novih potrjenih zapisov).`
            : "Varnostna kopija (JSON) je uspešno uvožena.",
        tone: "success",
      });
    } catch {
      setError("Branje JSON varnostne kopije ni uspelo (neveljaven zapis JSON).");
    }
  };

  const handleSave = () => {
    setError(null);
    const parsedId = Number(draftNextId);
    if (!Number.isInteger(parsedId) || parsedId < 1) {
      setError("Začetni / naslednji ID mora biti pozitivno celo število.");
      return;
    }

    let finalCompanies = [...draftCompanies];

    // Samodejno potrdi morebitno odprto vrstično urejanje šifre/naziva/vzdevkov
    if (editingCode !== null) {
      const targetCode = editCodeValue.trim();
      const targetName = editNameValue.trim().toUpperCase();
      if (!targetCode || !targetName) {
        setError("Šifra in uradni naziv urejenega podjetja ne smeta biti prazna.");
        return;
      }
      if (
        targetCode.toUpperCase() !== editingCode.toUpperCase() &&
        finalCompanies.some(
          (c) => c.code.trim().toUpperCase() === targetCode.toUpperCase()
        )
      ) {
        setError(`Podjetje s šifro ${targetCode} že obstaja.`);
        return;
      }
      finalCompanies = finalCompanies.map((c) =>
        c.code === editingCode
          ? {
              code: targetCode,
              name: targetName,
              aliases: parseAliasesInput(editAliasesValue),
            }
          : c
      );
      setEditingCode(null);
    }

    if (newCode.trim() && newName.trim()) {
      const code = newCode.trim();
      const name = newName.trim().toUpperCase();
      if (
        finalCompanies.some(
          (c) => c.code.trim().toUpperCase() === code.toUpperCase()
        )
      ) {
        setError(`Podjetje s šifro ${code} že obstaja.`);
        return;
      }
      finalCompanies = [
        ...finalCompanies,
        { code, name, aliases: parseAliasesInput(newAliases) },
      ];
      setDraftCompanies(finalCompanies);
      setNewCode("");
      setNewName("");
      setNewAliases("");
    } else if (newCode.trim() || newName.trim()) {
      setError(
        "Za dodajanje novega podjetja vnesite tako šifro kot uradni naziv (ali izpraznite polji)."
      );
      return;
    }

    setDraftCompanies(finalCompanies);
    const savedNextId = updateSettings({
      startingId: parsedId,
      companies: finalCompanies,
      geminiModel: draftGeminiModel,
      queueSpeed: draftQueueSpeed,
      renumberUnconfirmed,
    });
    showToast({
      title: `Nastavitve shranjene · Naslednji ID: ${savedNextId}`,
      description: `Model: ${draftGeminiModel}`,
      tone: "success",
    });
    onClose();
  };

  return (
    <>
      <div
        role="dialog"
        aria-modal="true"
        aria-label="Nastavitve delovne mize"
        onMouseDown={(e) => {
          if (e.target === e.currentTarget && !ruleModalOpen) {
            onClose();
          }
        }}
        className="fixed inset-0 z-[60] flex items-center justify-center bg-black/50 p-4 backdrop-blur-sm"
      >
        <div className="flex max-h-[90vh] w-full max-w-2xl flex-col rounded-xl border border-slate-200 bg-white shadow-xl dark:border-[#27272A] dark:bg-[#18181B]">
          <div className="flex shrink-0 items-center justify-between border-b border-slate-200 px-6 py-4 dark:border-[#27272A]">
            <div>
              <h2 className="text-base font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                Nastavitve delovne mize
              </h2>
              <p className="text-xs text-slate-500 dark:text-zinc-400">
                AI model, hitrost obdelave, naslednji ID, šifrant podjetij, poimenovanje in varnostna kopija.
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

          <div className="flex-1 space-y-5 overflow-y-auto px-6 py-4">
            <AiUsageChart previewModel={draftGeminiModel} />

            {/* AI nastavitve */}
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
                    Plačljivi API – hitro (~0,6 s premor, privzeto)
                  </option>
                  <option value="fast">
                    Zelo hitro – 0,5 s fiksni premor
                  </option>
                  <option value="free_safe">
                    Brezplačni API – varno (13 s premor med dokumenti)
                  </option>
                </select>
                <p className="mt-1 text-[11px] text-slate-500 dark:text-zinc-400">
                  Ob morebitni napaki 429/503 ali začasni omrežni napaki čakalna vrsta samodejno počaka in nadaljuje do zadnjega dokumenta.
                </p>
              </div>
            </div>

            {/* Naslednji ID */}
            <div className="space-y-2.5">
              <label
                htmlFor="starting-id"
                className="block text-xs font-medium text-slate-700 dark:text-zinc-300"
              >
                Začetna / naslednja številka ID (privzeto 70001)
              </label>
              <div className="flex flex-wrap items-center gap-3">
                <input
                  id="starting-id"
                  type="number"
                  min={1}
                  value={draftNextId}
                  onChange={(e) => setDraftNextId(e.target.value)}
                  className="w-44 rounded-lg border border-slate-200 bg-[#F8FAFC] px-3 py-2 font-mono text-sm text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
                />
                <span className="text-[11px] text-slate-500 dark:text-zinc-400">
                  Trajno shranjeno (se ne ponastavi po odjavi ali čiščenju tabele).
                </span>
              </div>
              {unconfirmedDeskCount > 0 && (
                <div className="space-y-1.5 rounded-lg border border-amber-200/80 bg-amber-50/60 px-3 py-2 text-[11px] text-amber-900 dark:border-amber-800/50 dark:bg-amber-950/30 dark:text-amber-200">
                  <p>
                    Na Delovni mizi je trenutno{" "}
                    <strong className="font-mono">{unconfirmedDeskCount}</strong>{" "}
                    nepotrjenih dokumentov. Nova številka ID velja za vse naslednje naložene dokumente.
                  </p>
                  <label className="flex cursor-pointer items-center gap-2 font-medium">
                    <input
                      type="checkbox"
                      checked={renumberUnconfirmed}
                      onChange={(e) => setRenumberUnconfirmed(e.target.checked)}
                      className="h-3.5 w-3.5 rounded border-amber-400 text-[#0F766E] focus:ring-[#0F766E]"
                    />
                    <span>
                      Preštevilči tudi obstoječe nepotrjene dokumente od te številke naprej (potrjeni ostanejo nespremenjeni)
                    </span>
                  </label>
                </div>
              )}
              <ExcelLinkBar
                variant="compact"
                onImported={(importedNextId) =>
                  setDraftNextId(String(importedNextId))
                }
              />
            </div>

            {/* Način shranjevanja */}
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
                  Izvirne datoteke (do{" "}
                  <strong className="font-mono">{maxUploadMb} MB</strong>) se
                  hranijo v vašem brskalniku (IndexedDB), preimenovane datoteke,
                  ZIP in Excel pa se prenašajo v mapo{" "}
                  <strong>Prenosi (Downloads)</strong>.
                </p>
                <p className="text-[11px] leading-relaxed text-slate-500 dark:text-zinc-400">
                  Za datoteke nad 3,5 MB brskalnik pred AI analizo samodejno
                  pripravi lahek izvleček besedila oziroma optimizirane slike,
                  izvirna datoteka pa ostane v polni kakovosti.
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
                  Največja velikost datoteke: do{" "}
                  <strong className="font-mono">{maxUploadMb} MB</strong> ·
                  Evidenca:{" "}
                  <span className="font-mono">
                    {archiveInfo?.ledgerPath ?? "./data/evidenca.json"}
                  </span>
                </p>
              </div>
            )}

            {/* Šifrant podjetij */}
            <div>
              <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                <p className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  Šifrant podjetij ({draftCompanies.length})
                </p>
                <button
                  type="button"
                  onClick={handleResetCompanies}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 dark:border-[#27272A] dark:text-zinc-300 dark:hover:bg-zinc-800"
                >
                  <RotateCcw className="h-3 w-3" />
                  <span>Ponastavi šifrant</span>
                </button>
              </div>
              <p className="mb-2 text-[11px] text-slate-500 dark:text-zinc-400">
                Privzeto: šifra 6 = INPRO GROUP D.O.O., šifra 1 = INPRO 22 DESIGN.
                Dodana podjetja se takoj shranijo, pojavijo v meniju Podjetje in
                pošljejo v AI ekstrakcijo.
              </p>

              <div className="max-h-56 space-y-1.5 overflow-y-auto pr-1">
                {draftCompanies.map((company) => {
                  const isProtected = PROTECTED_COMPANY_CODES.has(company.code);
                  const isEditing = editingCode === company.code;

                  if (isEditing) {
                    return (
                      <div
                        key={company.code}
                        className="space-y-2 rounded-lg border border-[#0F766E]/50 bg-teal-50/40 p-2.5 text-xs dark:border-[#14B8A6]/50 dark:bg-teal-950/20"
                      >
                        <div className="grid grid-cols-1 gap-2 sm:grid-cols-12">
                          <input
                            type="text"
                            maxLength={64}
                            aria-label="Šifra podjetja"
                            value={editCodeValue}
                            onChange={(e) => setEditCodeValue(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") {
                                e.preventDefault();
                                handleConfirmEditCompany(company.code);
                              }
                            }}
                            placeholder="Šifra"
                            className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 font-mono text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-2"
                          />
                          <input
                            type="text"
                            aria-label="Uradni naziv podjetja"
                            value={editNameValue}
                            onChange={(e) => setEditNameValue(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") {
                                e.preventDefault();
                                handleConfirmEditCompany(company.code);
                              }
                            }}
                            placeholder="Uradni naziv podjetja"
                            className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-5"
                          />
                          <input
                            type="text"
                            aria-label="Vzdevki / ključne besede"
                            value={editAliasesValue}
                            onChange={(e) => setEditAliasesValue(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") {
                                e.preventDefault();
                                handleConfirmEditCompany(company.code);
                              }
                            }}
                            placeholder="Vzdevki (vejica)"
                            className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-[#27272A] dark:bg-[#09090B] sm:col-span-5"
                          />
                        </div>
                        <div className="flex items-center justify-end gap-1.5">
                          <button
                            type="button"
                            onClick={() => setEditingCode(null)}
                            className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-300"
                          >
                            Prekliči
                          </button>
                          <button
                            type="button"
                            onClick={() => handleConfirmEditCompany(company.code)}
                            className="inline-flex items-center gap-1 rounded-md bg-[#0F766E] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#0D625B] dark:bg-[#14B8A6] dark:text-[#09090B]"
                          >
                            <Check className="h-3 w-3" />
                            <span>Potrdi</span>
                          </button>
                        </div>
                      </div>
                    );
                  }

                  return (
                    <div
                      key={company.code}
                      className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-[#F8FAFC] px-3 py-2 text-xs dark:border-[#27272A] dark:bg-[#09090B]"
                    >
                      <div className="min-w-0 flex-1">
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
                      <div className="flex shrink-0 items-center gap-1">
                        <button
                          type="button"
                          onClick={() => handleStartEditCompany(company)}
                          title="Uredi šifro, naziv ali vzdevke podjetja"
                          aria-label={`Uredi podjetje ${company.code}`}
                          className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 dark:hover:bg-zinc-800 dark:hover:text-zinc-200"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          disabled={isProtected}
                          onClick={() => handleRemoveCompany(company.code)}
                          title={
                            isProtected
                              ? "Privzeto podjetje je zaščiteno pred izbrisom"
                              : "Odstrani podjetje"
                          }
                          aria-label={`Odstrani podjetje ${company.code}`}
                          className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:cursor-not-allowed disabled:opacity-35 disabled:hover:bg-transparent disabled:hover:text-slate-400 dark:hover:bg-red-950/40 dark:hover:text-red-400"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="mt-3 grid grid-cols-1 gap-2 rounded-lg border border-dashed border-slate-300 p-3 dark:border-zinc-700 sm:grid-cols-12">
                <input
                  id="new-company-code"
                  type="text"
                  maxLength={64}
                  placeholder="Šifra (npr. 7)"
                  value={newCode}
                  onChange={(e) => setNewCode(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      e.preventDefault();
                      handleAddCompany();
                    }
                  }}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 font-mono text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] sm:col-span-3"
                />
                <input
                  id="new-company-name"
                  type="text"
                  placeholder="Uradni naziv podjetja"
                  value={newName}
                  onChange={(e) => setNewName(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      e.preventDefault();
                      handleAddCompany();
                    }
                  }}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] sm:col-span-5"
                />
                <input
                  id="new-company-aliases"
                  type="text"
                  placeholder="Vzdevki / ključne besede (vejica)"
                  value={newAliases}
                  onChange={(e) => setNewAliases(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      e.preventDefault();
                      handleAddCompany();
                    }
                  }}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] sm:col-span-4"
                />
                <button
                  type="button"
                  onClick={handleAddCompany}
                  className="inline-flex items-center justify-center gap-1 rounded-md bg-slate-900 px-3 py-1.5 text-xs font-medium text-white hover:bg-slate-800 dark:bg-zinc-100 dark:text-zinc-900 dark:hover:bg-zinc-200 sm:col-span-12"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Dodaj podjetje</span>
                </button>
              </div>
            </div>

            {/* Pravila poimenovanja */}
            <div className="rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  <Wand2 className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
                  <span>Pravila poimenovanja datotek</span>
                </div>
                <span className="rounded bg-slate-200/80 px-2 py-0.5 font-mono text-[10px] font-medium text-slate-700 dark:bg-zinc-800 dark:text-zinc-300">
                  {filenameRule.mode === "custom" && filenameRule.template
                    ? `Po meri: ${filenameRule.template}`
                    : "Privzeto INPRO GROUP"}
                </span>
              </div>
              <div className="mt-2.5 flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setRuleModalOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:bg-zinc-800"
                >
                  <Wand2 className="h-3.5 w-3.5" />
                  <span>Uredi pravilo poimenovanja</span>
                </button>
                {filenameRule.mode === "custom" && (
                  <button
                    type="button"
                    onClick={handleResetFilenameRule}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-100 dark:border-[#27272A] dark:text-zinc-400 dark:hover:bg-zinc-800"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                    <span>Ponastavi pravilo</span>
                  </button>
                )}
              </div>
            </div>

            {/* Varnostna kopija JSON */}
            <div className="rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
              <p className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                Varnostna kopija (izvoz / uvoz JSON)
              </p>
              <p className="mt-1 text-[11px] text-slate-500 dark:text-zinc-400">
                Shranite ali obnovite šifrant podjetij, naslednji ID, AI
                nastavitve, pravilo poimenovanja in evidenco metapodatkov.
              </p>
              <input
                ref={importInputRef}
                type="file"
                accept=".json,application/json"
                className="sr-only"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  e.target.value = "";
                  if (file) void handleImportBackupJson(file);
                }}
              />
              <div className="mt-2.5 flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleExportBackupJson}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:bg-zinc-800"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Izvozi JSON</span>
                </button>
                <button
                  type="button"
                  onClick={() => importInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200 dark:hover:bg-zinc-800"
                >
                  <Upload className="h-3.5 w-3.5" />
                  <span>Uvozi JSON</span>
                </button>
              </div>
            </div>

            {error && (
              <p
                role="alert"
                className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700 dark:border-red-900/50 dark:bg-red-950/40 dark:text-red-300"
              >
                {error}
              </p>
            )}
          </div>

          <div className="flex shrink-0 items-center justify-end gap-2 border-t border-slate-200 px-6 py-4 dark:border-[#27272A]">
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

      {ruleModalOpen && (
        <FilenameRuleModal
          open={ruleModalOpen}
          onClose={() => setRuleModalOpen(false)}
        />
      )}
    </>
  );
}
