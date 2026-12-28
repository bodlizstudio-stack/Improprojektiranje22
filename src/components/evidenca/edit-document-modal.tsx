"use client";

import { AlertTriangle, Calculator, CalendarClock, Check, Loader2, Pencil, X } from "lucide-react";
import { useEffect, useState } from "react";
import { DocumentFilenameField } from "@/components/document-filename-field";
import {
  useDocumentStore,
  type WorkspaceDocument,
} from "@/context/document-store";
import {
  checkInvoiceMath,
  computeDatumA,
  computeMesecObracuna,
  findSuspiciousYearInDescription,
  formatSuspiciousYearWarning,
  GENERIC_HANDWRITING_DESCRIPTION_WARNING,
  getActiveFilenameOptions,
  getCurrencySymbol,
  isGenericHandwritingDescription,
  isInvoiceType,
  isOutgoingDocumentType,
  isOwnCompanyName,
  isValidSlovenianDate,
  normalizeCurrencyCode,
  OWN_COMPANY_RECIPIENT_WARNING,
  VALUTE_DOKUMENTOV,
  VRSTE_DOKUMENTOV,
  type DocumentMetadata,
  type ValutaDokumenta,
  type VrstaDokumenta,
} from "@/lib/schemas/document";

function parseNumberInput(value: string): number | null {
  const cleaned = value.trim().replace(",", ".");
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? Math.round(num * 100) / 100 : null;
}

export function EditDocumentModal({
  doc,
  onClose,
  onSaved,
}: {
  doc: WorkspaceDocument | null;
  onClose: () => void;
  onSaved: (docId: number) => void;
}) {
  const { companies, filenameRule, saveConfirmedDocumentChanges } =
    useDocumentStore();

  const [draft, setDraft] = useState<DocumentMetadata | null>(null);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (doc) {
      setDraft({ ...doc.metadata });
      setError(null);
      setSaving(false);
    } else {
      setDraft(null);
    }
  }, [doc]);

  if (!doc || !draft) return null;

  const isInvoice = isInvoiceType(draft.vrstaDokumenta);
  const isOutgoing = isOutgoingDocumentType(draft.vrstaDokumenta);
  const currencyCode = normalizeCurrencyCode(draft.valuta);
  const currencySymbol = getCurrencySymbol(currencyCode);
  const mathCheck = checkInvoiceMath(draft.neto, draft.ddv, draft.bruto);
  const dateValid = isValidSlovenianDate(draft.datumPrejema);
  const documentDateValid =
    !draft.datumDokumenta || isValidSlovenianDate(draft.datumDokumenta);
  const naslovnikIsOwnCompany = isOwnCompanyName(draft.naslovnik, companies);
  const suspiciousYear = findSuspiciousYearInDescription(
    draft.vrstaStoritve,
    draft.datumPrejema
  );
  const genericHandwritingDesc = isGenericHandwritingDescription(
    draft.vrstaDokumenta,
    draft.vrstaStoritve
  );
  const activeFilenameOptions = getActiveFilenameOptions(filenameRule);

  const patchDraft = (patch: Partial<DocumentMetadata>) => {
    setDraft((prev) => {
      if (!prev) return prev;
      const next: DocumentMetadata = { ...prev, ...patch };
      if (patch.datumPrejema !== undefined) {
        next.datumA = computeDatumA(patch.datumPrejema);
        next.mesecObracuna = computeMesecObracuna(patch.datumPrejema);
      }
      if (patch.podjetje !== undefined && patch.sifraPodjetja === undefined) {
        const matched = companies.find(
          (c) =>
            c.name.trim().toUpperCase() ===
            patch.podjetje!.trim().toUpperCase()
        );
        if (matched) {
          next.sifraPodjetja = matched.code;
        }
      } else if (
        patch.sifraPodjetja !== undefined &&
        patch.podjetje === undefined
      ) {
        next.sifraPodjetja = patch.sifraPodjetja;
        const trimmedCode = patch.sifraPodjetja.trim().toUpperCase();
        if (trimmedCode) {
          const matchedByCode = companies.find(
            (c) => c.code.trim().toUpperCase() === trimmedCode
          );
          if (matchedByCode) {
            next.podjetje = matchedByCode.name;
          }
        }
      }
      if (next.vrstaDokumenta === "POŠTA" || next.vrstaDokumenta === "DOPIS") {
        next.stInterneFakture = "";
        next.stDobaviteljeveFakture = "";
      } else if (
        next.vrstaDokumenta === "P_RAČUN" &&
        (patch.stDobaviteljeveFakture !== undefined ||
          patch.vrstaDokumenta === "P_RAČUN") &&
        (!prev.stInterneFakture.trim() ||
          prev.stInterneFakture === prev.stDobaviteljeveFakture)
      ) {
        next.stInterneFakture = next.stDobaviteljeveFakture;
      }
      return next;
    });
  };

  const handleSave = async () => {
    if (saving) return;
    setError(null);
    setSaving(true);
    try {
      const res = await saveConfirmedDocumentChanges(doc.uid, draft);
      if (!res.ok) {
        setError(res.error ?? "Shranjevanje sprememb ni uspelo.");
        return;
      }
      onSaved(draft.id);
    } finally {
      setSaving(false);
    }
  };

  const inputBase =
    "mt-1 w-full rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#0F766E] focus:bg-white focus:outline-none dark:border-slate-800 dark:bg-[#09090B] dark:text-[#FAFAFA] dark:focus:border-[#14B8A6]";

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="edit-confirmed-doc-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]"
    >
      <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl dark:border-slate-800 dark:bg-[#111113]">
        <div className="flex items-center justify-between gap-3 border-b border-slate-200/80 px-5 py-3.5 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#0F766E]/10 text-[#0F766E] dark:bg-[#14B8A6]/15 dark:text-[#2DD4BF]">
              <Pencil className="h-4 w-4" />
            </div>
            <div>
              <h3
                id="edit-confirmed-doc-title"
                className="text-sm font-semibold text-[#0F172A] dark:text-[#FAFAFA]"
              >
                Uredi potrjen dokument #{doc.metadata.id}
              </h3>
              <p className="text-[11px] text-slate-500 dark:text-zinc-400">
                {doc.originalFileName}
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={saving}
            onClick={onClose}
            aria-label="Zapri urejanje dokumenta"
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 dark:hover:bg-zinc-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-3 overflow-y-auto px-5 py-4">
          {!dateValid && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>Datum prejema mora biti v obliki DD.MM.LLLL.</span>
            </div>
          )}

          {!documentDateValid && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>
                {isOutgoing ? "Izdano dne (datum izdaje)" : "Datum dokumenta"} mora biti v obliki DD.MM.LLLL (ali prazen).
              </span>
            </div>
          )}

          {naslovnikIsOwnCompany && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>{OWN_COMPANY_RECIPIENT_WARNING}</span>
            </div>
          )}

          {suspiciousYear !== null && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>{formatSuspiciousYearWarning(suspiciousYear)}</span>
            </div>
          )}

          {genericHandwritingDesc && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300/90 bg-amber-50/90 px-3 py-2 text-[11px] font-semibold text-amber-950 dark:border-amber-700/70 dark:bg-amber-950/45 dark:text-amber-200">
              <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
              <span>{GENERIC_HANDWRITING_DESCRIPTION_WARNING}</span>
            </div>
          )}

          {!mathCheck.valid && (
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-200/90 bg-amber-50/70 p-2.5 text-[11px] text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/35 dark:text-amber-200">
              <span className="inline-flex items-center gap-1.5">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600 dark:text-amber-400" />
                Neto + DDV ({mathCheck.expectedBruto?.toFixed(2)} {currencySymbol}) se ne ujema z bruto zneskom.
              </span>
              {draft.neto !== null && draft.ddv !== null && (
                <button
                  type="button"
                  onClick={() =>
                    patchDraft({
                      bruto: Math.round((draft.neto! + draft.ddv!) * 100) / 100,
                    })
                  }
                  className="inline-flex items-center gap-1 rounded bg-amber-200/80 px-2 py-0.5 text-[10px] font-semibold text-amber-950 hover:bg-amber-300 dark:bg-amber-800/60 dark:text-amber-100"
                >
                  <Calculator className="h-3 w-3" />
                  Nastavi bruto na {(draft.neto + draft.ddv).toFixed(2)} {currencySymbol}
                </button>
              )}
            </div>
          )}

          <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-4">
            <div>
              <label
                htmlFor="modal-doc-id"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                ID
              </label>
              <input
                id="modal-doc-id"
                type="number"
                min={1}
                value={draft.id}
                onChange={(e) =>
                  patchDraft({ id: Math.max(1, Number(e.target.value) || 1) })
                }
                className={`${inputBase} font-mono font-semibold`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-datum"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Datum prejema
              </label>
              <input
                id="modal-doc-datum"
                type="text"
                value={draft.datumPrejema}
                placeholder="12.11.2026"
                onChange={(e) => patchDraft({ datumPrejema: e.target.value })}
                className={`${inputBase} font-mono`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-datum-dokumenta"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                {isOutgoing ? "Izdano dne (datum izdaje)" : "Datum dokumenta"}
              </label>
              <input
                id="modal-doc-datum-dokumenta"
                type="text"
                value={draft.datumDokumenta ?? ""}
                placeholder="DD.MM.LLLL"
                onChange={(e) => patchDraft({ datumDokumenta: e.target.value })}
                className={`${inputBase} font-mono`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-mesec"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Mesec
              </label>
              <input
                id="modal-doc-mesec"
                type="text"
                readOnly
                value={draft.mesecObracuna}
                className="mt-1 w-full rounded-md border border-slate-200/80 bg-slate-100/70 px-2.5 py-1.5 font-mono text-xs text-slate-500 dark:border-slate-800 dark:bg-zinc-900 dark:text-zinc-400"
              />
            </div>
          </div>

          <div className="grid grid-cols-12 gap-2.5">
            <div className="col-span-4">
              <label
                htmlFor="modal-doc-vrsta"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Vrsta
              </label>
              <select
                id="modal-doc-vrsta"
                value={draft.vrstaDokumenta}
                onChange={(e) =>
                  patchDraft({
                    vrstaDokumenta: e.target.value as VrstaDokumenta,
                  })
                }
                className={`${inputBase} font-semibold`}
              >
                {VRSTE_DOKUMENTOV.map((vrsta) => (
                  <option key={vrsta} value={vrsta}>
                    {vrsta}
                  </option>
                ))}
              </select>
            </div>

            <div className="col-span-6">
              <label
                htmlFor="modal-doc-podjetje"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Podjetje
              </label>
              <select
                id="modal-doc-podjetje"
                value={draft.podjetje}
                onChange={(e) => patchDraft({ podjetje: e.target.value })}
                className={inputBase}
              >
                {draft.podjetje &&
                  !companies.some(
                    (c) =>
                      c.name.trim().toUpperCase() ===
                      draft.podjetje.trim().toUpperCase()
                  ) && (
                    <option value={draft.podjetje}>
                      {draft.sifraPodjetja ? `${draft.sifraPodjetja} — ` : ""}
                      {draft.podjetje}
                    </option>
                  )}
                {companies.map((c) => (
                  <option key={c.code} value={c.name}>
                    {c.code} — {c.name}
                  </option>
                ))}
              </select>
            </div>

            <div className="col-span-2">
              <label
                htmlFor="modal-doc-sifra"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Šifra
              </label>
              <input
                id="modal-doc-sifra"
                type="text"
                maxLength={64}
                value={draft.sifraPodjetja}
                onChange={(e) => patchDraft({ sifraPodjetja: e.target.value })}
                className={`${inputBase} text-center font-mono font-semibold`}
              />
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2.5">
            <div>
              <label
                htmlFor="modal-doc-int-fakt"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Št. interne fakture
              </label>
              <input
                id="modal-doc-int-fakt"
                type="text"
                disabled={!isInvoice}
                value={draft.stInterneFakture}
                placeholder={isInvoice ? "IR-2026-089" : "—"}
                onChange={(e) => patchDraft({ stInterneFakture: e.target.value })}
                className={`${inputBase} ${
                  !isInvoice ? "cursor-not-allowed opacity-45" : "font-mono"
                }`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-dob-fakt"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Št. dobaviteljeve fakture
              </label>
              <input
                id="modal-doc-dob-fakt"
                type="text"
                disabled={!isInvoice}
                value={draft.stDobaviteljeveFakture}
                placeholder={isInvoice ? "412/3" : "—"}
                onChange={(e) =>
                  patchDraft({ stDobaviteljeveFakture: e.target.value })
                }
                className={`${inputBase} ${
                  !isInvoice ? "cursor-not-allowed opacity-45" : "font-mono"
                }`}
              />
            </div>
          </div>

          <div>
            <label
              htmlFor="modal-doc-naslovnik"
              className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
            >
              Naslovnik / Pošiljatelj
            </label>
            <input
              id="modal-doc-naslovnik"
              type="text"
              value={draft.naslovnik}
              onChange={(e) =>
                patchDraft({ naslovnik: e.target.value.toUpperCase() })
              }
              className={`${inputBase} uppercase`}
            />
          </div>

          <div>
            <label
              htmlFor="modal-doc-storitev"
              className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
            >
              Vrsta storitve / Zadeva
            </label>
            <textarea
              id="modal-doc-storitev"
              rows={2}
              value={draft.vrstaStoritve}
              onChange={(e) =>
                patchDraft({ vrstaStoritve: e.target.value.toUpperCase() })
              }
              className={`${inputBase} resize-none uppercase`}
            />
          </div>

          <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-[1fr_1fr_1fr_5.5rem]">
            <div>
              <label
                htmlFor="modal-doc-neto"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Neto ({currencySymbol})
              </label>
              <input
                id="modal-doc-neto"
                type="number"
                step="0.01"
                min="0"
                value={draft.neto ?? ""}
                placeholder="0.00"
                onChange={(e) =>
                  patchDraft({ neto: parseNumberInput(e.target.value) })
                }
                className={`${inputBase} font-mono`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-ddv"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                DDV ({currencySymbol})
              </label>
              <input
                id="modal-doc-ddv"
                type="number"
                step="0.01"
                min="0"
                value={draft.ddv ?? ""}
                placeholder="0.00"
                onChange={(e) =>
                  patchDraft({ ddv: parseNumberInput(e.target.value) })
                }
                className={`${inputBase} font-mono`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-bruto"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Bruto ({currencySymbol})
              </label>
              <input
                id="modal-doc-bruto"
                type="number"
                step="0.01"
                min="0"
                value={draft.bruto ?? ""}
                placeholder="0.00"
                onChange={(e) =>
                  patchDraft({ bruto: parseNumberInput(e.target.value) })
                }
                className={`${inputBase} font-mono font-semibold`}
              />
            </div>

            <div>
              <label
                htmlFor="modal-doc-valuta"
                className="text-[11px] font-medium text-slate-500 dark:text-zinc-400"
              >
                Valuta
              </label>
              <select
                id="modal-doc-valuta"
                value={currencyCode}
                onChange={(e) =>
                  patchDraft({ valuta: e.target.value as ValutaDokumenta })
                }
                className={`${inputBase} font-mono font-semibold`}
              >
                {VALUTE_DOKUMENTOV.map((valuta) => (
                  <option key={valuta} value={valuta}>
                    {valuta} ({getCurrencySymbol(valuta)})
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2.5">
            <label className="flex cursor-pointer items-center gap-2 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300">
              <input
                type="checkbox"
                checked={draft.placano === "plačano"}
                onChange={(e) =>
                  patchDraft({ placano: e.target.checked ? "plačano" : "" })
                }
                className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
              />
              <span>Plačano</span>
            </label>

            <label className="flex cursor-pointer items-center gap-2 rounded-md border border-slate-200/80 bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300">
              <input
                type="checkbox"
                checked={draft.zalozenaSredstva === "založena sredstva"}
                onChange={(e) =>
                  patchDraft({
                    zalozenaSredstva: e.target.checked ? "založena sredstva" : "",
                  })
                }
                className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
              />
              <span>Založena sredstva</span>
            </label>
          </div>

          <label
            className={`flex cursor-pointer items-center gap-2 rounded-md border px-2.5 py-1.5 text-xs transition-colors ${
              draft.vkljuciVTerminskiPlan
                ? "border-[#0F766E]/45 bg-[#0F766E]/[0.06] font-medium text-[#0F766E] dark:border-[#14B8A6]/45 dark:bg-[#14B8A6]/10 dark:text-[#2DD4BF]"
                : "border-slate-200/80 bg-[#F8FAFC] text-slate-700 dark:border-slate-800 dark:bg-[#09090B] dark:text-zinc-300"
            }`}
          >
            <input
              type="checkbox"
              checked={Boolean(draft.vkljuciVTerminskiPlan)}
              onChange={(e) =>
                patchDraft({ vkljuciVTerminskiPlan: e.target.checked })
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0F766E] focus:ring-[#0F766E]"
            />
            <CalendarClock className="h-3.5 w-3.5 shrink-0 opacity-85" />
            <span>Dodaj v terminski plan</span>
          </label>

          <DocumentFilenameField
            meta={draft}
            filenameOptions={activeFilenameOptions}
            onChange={(nextCustomName) =>
              patchDraft({ imeDatotekePoMeri: nextCustomName })
            }
          />

          {error && (
            <p
              role="alert"
              className="rounded-md border border-red-200/80 bg-red-50 px-3 py-2 text-[11px] font-medium text-red-700 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300"
            >
              {error}
            </p>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200/80 px-5 py-3 dark:border-slate-800">
          <button
            type="button"
            disabled={saving}
            onClick={onClose}
            className="rounded-lg border border-slate-200 px-3.5 py-2 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 disabled:opacity-50 dark:border-slate-800 dark:text-zinc-300 dark:hover:bg-zinc-900"
          >
            Prekliči
          </button>
          <button
            type="button"
            disabled={saving}
            onClick={() => void handleSave()}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F766E] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#0D625B] disabled:opacity-50 dark:bg-[#14B8A6] dark:text-[#09090B] dark:hover:bg-[#2DD4BF]"
          >
            {saving ? (
              <>
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                <span>Shranjujem...</span>
              </>
            ) : (
              <>
                <Check className="h-3.5 w-3.5" />
                <span>Shrani spremembe</span>
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
