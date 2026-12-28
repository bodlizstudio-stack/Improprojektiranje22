"use client";

import {
  AlertTriangle,
  FileText,
  Loader2,
  RotateCcw,
  Sparkles,
  Wand2,
  X,
} from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import { useDocumentStore } from "@/context/document-store";
import { useToast } from "@/context/toast-store";
import {
  FILENAME_TEMPLATE_TOKENS,
  generateDocumentFilename,
  type FilenameCaseStyle,
  type FilenameRuleMode,
} from "@/lib/schemas/document";

const SAMPLE_PREVIEW_DOC = {
  id: 70001,
  vrstaDokumenta: "P_RAČUN" as const,
  stDobaviteljeveFakture: "412/3",
  stInterneFakture: "",
  naslovnik: "GEO-MERITVE D.O.O.",
  vrstaStoritve: "GEODETSKI NAČRT",
  bruto: 793,
  neto: 650,
  ddv: 143,
  podjetje: "INPRO GROUP D.O.O.",
  sifraPodjetja: "6",
  datumPrejema: "12.11.2026",
  datumA: "2026-11-12",
  mesecObracuna: "1.11.2026",
  placano: "",
  zalozenaSredstva: "",
};

interface ParseResponse {
  template?: string;
  caseStyle?: FilenameCaseStyle;
  aiInstruction?: string;
  summary?: string;
  providerLabel?: string;
  warning?: string;
  error?: string;
}

export function FilenameRuleModal({
  open,
  onClose,
}: {
  open: boolean;
  onClose: () => void;
}) {
  const { showToast } = useToast();
  const {
    filenameRule,
    geminiModel,
    selectedDocument,
    updateFilenameRule,
    resetFilenameRule,
  } = useDocumentStore();

  const [mode, setMode] = useState<FilenameRuleMode>(filenameRule.mode);
  const [draftPrompt, setDraftPrompt] = useState(filenameRule.prompt);
  const [draftTemplate, setDraftTemplate] = useState(filenameRule.template);
  const [draftCaseStyle, setDraftCaseStyle] = useState<FilenameCaseStyle>(
    filenameRule.caseStyle
  );
  const [draftAiInstruction, setDraftAiInstruction] = useState(
    filenameRule.aiInstruction
  );
  const [draftSummary, setDraftSummary] = useState(filenameRule.summary);
  const [parsing, setParsing] = useState(false);
  const [saving, setSaving] = useState(false);
  const [parseNotice, setParseNotice] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const templateInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!open) return;
    setMode(filenameRule.mode);
    setDraftPrompt(filenameRule.prompt);
    setDraftTemplate(filenameRule.template);
    setDraftCaseStyle(filenameRule.caseStyle);
    setDraftAiInstruction(filenameRule.aiInstruction);
    setDraftSummary(filenameRule.summary);
    setParseNotice(null);
    setError(null);
  }, [open, filenameRule]);

  const previewDoc = selectedDocument?.metadata ?? SAMPLE_PREVIEW_DOC;

  const defaultPreviewFilename = useMemo(
    () => generateDocumentFilename(previewDoc),
    [previewDoc]
  );

  const customPreviewFilename = useMemo(() => {
    if (!draftTemplate.trim()) return "—";
    return generateDocumentFilename(previewDoc, {
      customTemplate: draftTemplate.trim(),
      caseStyle: draftCaseStyle,
    });
  }, [previewDoc, draftTemplate, draftCaseStyle]);

  if (!open) return null;

  const requestParse = async (promptText: string): Promise<ParseResponse | null> => {
    const response = await fetch("/api/naming-rule/parse", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        prompt: promptText.trim(),
        model: geminiModel,
      }),
    });

    const data = (await response.json().catch(() => ({}))) as ParseResponse;
    if (!response.ok || !data.template) {
      throw new Error(
        data.error || "Pravila poimenovanja ni bilo mogoče razčleniti."
      );
    }
    return data;
  };

  const handleGenerateWithAi = async () => {
    setError(null);
    setParseNotice(null);

    if (draftPrompt.trim().length < 2) {
      setError("Vnesite opis želene oblike imena (vsaj 2 znaka).");
      return;
    }

    setParsing(true);
    try {
      const data = await requestParse(draftPrompt);
      if (!data?.template) return;
      setDraftTemplate(data.template);
      setDraftCaseStyle(data.caseStyle ?? "as_is");
      setDraftAiInstruction(data.aiInstruction ?? "");
      setDraftSummary(data.summary ?? "");
      if (data.warning) {
        setParseNotice(data.warning);
      } else if (data.providerLabel) {
        setParseNotice(`Pravilo pripravljeno (${data.providerLabel}).`);
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Napaka pri pripravi pravila poimenovanja."
      );
    } finally {
      setParsing(false);
    }
  };

  const handleInsertToken = (token: string) => {
    const input = templateInputRef.current;
    if (!input) {
      const sep =
        draftTemplate.length > 0 && !/[_\-\s]$/.test(draftTemplate) ? "_" : "";
      setDraftTemplate(`${draftTemplate}${sep}${token}`);
      return;
    }
    const start = input.selectionStart ?? draftTemplate.length;
    const end = input.selectionEnd ?? draftTemplate.length;
    const before = draftTemplate.slice(0, start);
    const after = draftTemplate.slice(end);
    const needLeadingSep =
      before.length > 0 && !/[_\-\s]$/.test(before) && start === end;
    const inserted = `${needLeadingSep ? "_" : ""}${token}`;
    const next = `${before}${inserted}${after}`;
    setDraftTemplate(next);
    requestAnimationFrame(() => {
      input.focus();
      const pos = before.length + inserted.length;
      input.setSelectionRange(pos, pos);
    });
  };

  const handleResetToDefault = () => {
    resetFilenameRule();
    showToast({
      title: "Nastavitve poimenovanja so shranjene",
      description: "Ponastavljeno na privzeto pravilo INPRO GROUP.",
      tone: "success",
    });
    onClose();
  };

  const handleSave = async () => {
    setError(null);

    if (mode === "default") {
      resetFilenameRule();
      showToast({
        title: "Nastavitve poimenovanja so shranjene",
        description: "Aktivno je privzeto pravilo INPRO GROUP.",
        tone: "success",
      });
      onClose();
      return;
    }

    let finalTemplate = draftTemplate.trim();
    let finalCaseStyle = draftCaseStyle;
    let finalAiInstruction = draftAiInstruction.trim();
    let finalSummary = draftSummary.trim();

    if (!finalTemplate && draftPrompt.trim().length >= 2) {
      setSaving(true);
      try {
        const parsed = await requestParse(draftPrompt);
        if (parsed?.template) {
          finalTemplate = parsed.template.trim();
          finalCaseStyle = parsed.caseStyle ?? finalCaseStyle;
          finalAiInstruction = (parsed.aiInstruction ?? "").trim();
          finalSummary = (parsed.summary ?? "").trim();
        }
      } catch (err) {
        setError(
          err instanceof Error
            ? err.message
            : "Vnesite predlogo ali opis pravila."
        );
        setSaving(false);
        return;
      } finally {
        setSaving(false);
      }
    }

    if (!finalTemplate) {
      setError(
        "Vnesite besedilno navodilo in kliknite »Ustvari pravilo z AI« ali ročno vpišite predlogo."
      );
      return;
    }

    updateFilenameRule({
      mode: "custom",
      prompt: draftPrompt.trim(),
      template: finalTemplate,
      caseStyle: finalCaseStyle,
      aiInstruction: finalAiInstruction,
      summary: finalSummary,
    });
    showToast({
      title: "Nastavitve poimenovanja so shranjene",
      description: finalTemplate,
      tone: "success",
    });
    onClose();
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Pravilo poimenovanja in shranjevanja"
      className="fixed inset-0 z-[70] flex items-center justify-center bg-black/50 p-4 backdrop-blur-sm"
    >
      <div className="max-h-[92vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-slate-200 bg-white p-6 shadow-xl dark:border-[#27272A] dark:bg-[#18181B]">
        <div className="flex items-center justify-between border-b border-slate-200 pb-3 dark:border-[#27272A]">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
              <Wand2 className="h-4 w-4" />
            </div>
            <div>
              <h2 className="text-base font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                Pravilo poimenovanja in shranjevanja
              </h2>
              <p className="text-xs text-slate-500 dark:text-zinc-400">
                Privzeto velja glavno pravilo INPRO GROUP; po želji lahko vključite testni način po meri.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Zapri pravilo poimenovanja"
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 dark:text-zinc-400 dark:hover:bg-zinc-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mt-4 space-y-4">
          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
            <button
              type="button"
              onClick={() => setMode("default")}
              className={`rounded-xl border p-3 text-left transition-all ${
                mode === "default"
                  ? "border-[#0F766E] bg-[#0F766E]/5 ring-1 ring-[#0F766E]/20 dark:border-[#14B8A6] dark:bg-[#14B8A6]/10"
                  : "border-slate-200 bg-[#F8FAFC] hover:border-slate-300 dark:border-[#27272A] dark:bg-[#09090B] dark:hover:border-zinc-700"
              }`}
            >
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  Privzeto (INPRO GROUP)
                </span>
                {mode === "default" && (
                  <span className="rounded-full bg-[#0F766E] px-2 py-0.5 text-[10px] font-semibold text-white dark:bg-[#14B8A6] dark:text-[#09090B]">
                    Izbrano
                  </span>
                )}
              </div>
              <p className="mt-1 text-[11px] text-slate-500 dark:text-zinc-400">
                Standardni zapis iz glavne specifikacije (ID, vrsta, faktura, naslovnik, storitev, znesek, podjetje, datum).
              </p>
            </button>

            <button
              type="button"
              onClick={() => setMode("custom")}
              className={`rounded-xl border p-3 text-left transition-all ${
                mode === "custom"
                  ? "border-[#0F766E] bg-[#0F766E]/5 ring-1 ring-[#0F766E]/20 dark:border-[#14B8A6] dark:bg-[#14B8A6]/10"
                  : "border-slate-200 bg-[#F8FAFC] hover:border-slate-300 dark:border-[#27272A] dark:bg-[#09090B] dark:hover:border-zinc-700"
              }`}
            >
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                  Po meri (testno navodilo)
                </span>
                {mode === "custom" && (
                  <span className="rounded-full bg-[#0F766E] px-2 py-0.5 text-[10px] font-semibold text-white dark:bg-[#14B8A6] dark:text-[#09090B]">
                    Izbrano
                  </span>
                )}
              </div>
              <p className="mt-1 text-[11px] text-slate-500 dark:text-zinc-400">
                Vpišete želeno obliko z besedami (npr. test_opis_sifra), vsi nadaljnji dokumenti pa se shranjujejo tako.
              </p>
            </button>
          </div>

          {mode === "default" ? (
            <div className="rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
              <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]">
                <FileText className="h-4 w-4 text-[#0F766E] dark:text-[#2DD4BF]" />
                <span>Predogled privzetega poimenovanja INPRO GROUP</span>
              </div>
              <p className="mt-2 break-all rounded-lg border border-slate-200 bg-white px-3 py-2 font-mono text-[11px] text-[#0F172A] dark:border-[#27272A] dark:bg-[#18181B] dark:text-zinc-200">
                {defaultPreviewFilename}
              </p>
            </div>
          ) : (
            <div className="space-y-4">
              <div className="rounded-lg border border-slate-200 bg-[#F8FAFC] p-3.5 dark:border-[#27272A] dark:bg-[#09090B]">
                <label
                  htmlFor="naming-rule-prompt"
                  className="block text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                >
                  Opišite, kako naj se shranjujejo naslednji dokumenti
                </label>
                <textarea
                  id="naming-rule-prompt"
                  rows={2}
                  value={draftPrompt}
                  onChange={(e) => setDraftPrompt(e.target.value)}
                  placeholder="Npr.: Hočem, da je dokument od sedaj naprej shranjen kot test_opis_sifra"
                  className="mt-1.5 w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-[#0F172A] placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#18181B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
                />
                <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2">
                  <button
                    type="button"
                    disabled={parsing}
                    onClick={handleGenerateWithAi}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:opacity-60 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
                  >
                    {parsing ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Sparkles className="h-3.5 w-3.5" />
                    )}
                    <span>
                      {parsing ? "Pripravljam pravilo..." : "Ustvari pravilo z AI"}
                    </span>
                  </button>

                  {draftSummary && (
                    <span className="text-[11px] font-medium text-slate-600 dark:text-zinc-300">
                      {draftSummary}
                    </span>
                  )}
                </div>

                {parseNotice && (
                  <p className="mt-2 flex items-center gap-1.5 text-[11px] text-amber-700 dark:text-amber-300">
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                    <span>{parseNotice}</span>
                  </p>
                )}
              </div>

              <div>
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <label
                    htmlFor="naming-rule-template"
                    className="text-xs font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
                  >
                    Predloga imena datoteke
                  </label>
                  <div className="flex items-center gap-1.5">
                    <label
                      htmlFor="naming-rule-case"
                      className="text-[11px] text-slate-500 dark:text-zinc-400"
                    >
                      Velikost črk:
                    </label>
                    <select
                      id="naming-rule-case"
                      value={draftCaseStyle}
                      onChange={(e) =>
                        setDraftCaseStyle(e.target.value as FilenameCaseStyle)
                      }
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-[#0F172A] dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA]"
                    >
                      <option value="as_is">Kot v poljih</option>
                      <option value="upper">VELIKE ČRKE</option>
                      <option value="lower">male črke</option>
                    </select>
                  </div>
                </div>

                <div className="mt-1.5 flex items-center gap-1.5">
                  <input
                    ref={templateInputRef}
                    id="naming-rule-template"
                    type="text"
                    value={draftTemplate}
                    onChange={(e) => setDraftTemplate(e.target.value)}
                    placeholder="npr. test_{OPIS}_{SIFRA}"
                    className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 font-mono text-xs text-[#0F172A] focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
                  />
                  <span className="shrink-0 rounded-lg border border-slate-200 bg-slate-100 px-2.5 py-2 font-mono text-xs font-semibold text-slate-600 dark:border-[#27272A] dark:bg-zinc-900 dark:text-zinc-300">
                    .pdf
                  </span>
                </div>

                <div className="mt-2">
                  <p className="mb-1.5 text-[11px] text-slate-500 dark:text-zinc-400">
                    Kliknite za vstavljanje podatkovnega polja:
                  </p>
                  <div className="flex flex-wrap gap-1.5">
                    {FILENAME_TEMPLATE_TOKENS.map((item) => (
                      <button
                        key={item.token}
                        type="button"
                        onClick={() => handleInsertToken(item.token)}
                        title={`${item.label} (primer: ${item.example})`}
                        className="rounded-md border border-slate-200 bg-[#F8FAFC] px-2 py-1 font-mono text-[10px] font-medium text-slate-700 transition-colors hover:border-[#0F766E] hover:text-[#0F766E] dark:border-[#27272A] dark:bg-[#09090B] dark:text-zinc-300 dark:hover:border-[#14B8A6] dark:hover:text-[#2DD4BF]"
                      >
                        {item.token}
                      </button>
                    ))}
                  </div>
                </div>
              </div>

              <div>
                <label
                  htmlFor="naming-rule-ai-instruction"
                  className="block text-xs font-medium text-slate-700 dark:text-zinc-300"
                >
                  Dodatno navodilo za AI opis (opcijsko)
                </label>
                <input
                  id="naming-rule-ai-instruction"
                  type="text"
                  value={draftAiInstruction}
                  onChange={(e) => setDraftAiInstruction(e.target.value)}
                  placeholder="Npr.: Opis storitve naj bo zelo kratek (največ 3 besede)."
                  className="mt-1 w-full rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs text-[#0F172A] placeholder:text-slate-400 focus:border-[#0F766E] focus:outline-none dark:border-[#27272A] dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]"
                />
              </div>

              <div className="rounded-lg border border-teal-200/80 bg-teal-50/50 p-3 dark:border-teal-900/60 dark:bg-teal-950/25">
                <p className="text-[11px] font-semibold uppercase tracking-wider text-[#0F766E] dark:text-[#2DD4BF]">
                  Predogled po novem pravilu ({selectedDocument ? `dokument #${previewDoc.id}` : "primer dokumenta"})
                </p>
                <p className="mt-1.5 break-all rounded-md border border-teal-200/70 bg-white px-2.5 py-1.5 font-mono text-[11px] font-semibold text-[#0F172A] dark:border-teal-900/50 dark:bg-[#09090B] dark:text-zinc-100">
                  {customPreviewFilename}
                </p>
                <p className="mt-2 text-[10px] text-slate-500 dark:text-zinc-400">
                  Privzeto (INPRO GROUP): <span className="font-mono">{defaultPreviewFilename}</span>
                </p>
              </div>
            </div>
          )}

          {error && (
            <p
              role="alert"
              className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700 dark:border-red-900/50 dark:bg-red-950/40 dark:text-red-300"
            >
              {error}
            </p>
          )}
        </div>

        <div className="mt-6 flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 pt-4 dark:border-[#27272A]">
          <button
            type="button"
            onClick={handleResetToDefault}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-[#27272A] dark:text-zinc-300 dark:hover:bg-zinc-800"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            <span>Ponastavi na privzeto</span>
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-[#27272A] dark:text-zinc-300 dark:hover:bg-zinc-800"
            >
              Prekliči
            </button>
            <button
              type="button"
              disabled={saving || parsing}
              onClick={handleSave}
              className="rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0D625B] disabled:opacity-60 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
            >
              {saving ? "Shranjujem..." : "Shrani pravilo"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
