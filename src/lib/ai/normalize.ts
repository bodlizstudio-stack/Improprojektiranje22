import {
  appendEmailSuffixIfNeeded,
  checkInvoiceMath,
  cleanRecipientLegalForm,
  computeMesecObracuna,
  deduplicateServiceDescription,
  DEFAULT_VALUTA,
  detectCurrencyFromText,
  classifyEmailDocumentType,
  DEFAULT_COMPANIES,
  DESIGN_COMPANY_CODE,
  findSuspiciousYearInDescription,
  formatSuspiciousYearWarning,
  GENERIC_HANDWRITING_DESCRIPTION_WARNING,
  getCurrencySymbol,
  getTodaySlovenianDate,
  isEmailDocumentContext,
  isGenericHandwritingDescription,
  isInvoiceType,
  isOwnCompanyName,
  MAIN_COMPANY_CODE,
  isValidSlovenianDate,
  normalizeCurrencyCode,
  normalizeDateToSlovenian,
  normalizeDatesInDescription,
  OWN_COMPANY_RECIPIENT_WARNING,
  truncateServiceDescription,
  UNCERTAIN_FIELD_NAMES,
  type AiRawExtraction,
  type CompanyOption,
  type ValutaDokumenta,
  type VrstaDokumenta,
} from "@/lib/schemas/document";
import type {
  AiProviderMode,
  ExtractedFieldsDraft,
  ExtractionResult,
  FieldConfidenceMap,
} from "./types";

function normalizeCompany(
  rawName: string | null | undefined,
  companies: CompanyOption[]
): CompanyOption | null {
  const pool = companies.length > 0 ? companies : DEFAULT_COMPANIES;
  if (!rawName) return null;
  const upper = rawName.trim().toUpperCase();

  for (const company of pool) {
    if (company.name.toUpperCase() === upper) return company;
    if (company.aliases.some((alias) => alias.toUpperCase() === upper)) {
      return company;
    }
  }

  let bestMatch: CompanyOption | null = null;
  let bestLength = 0;
  for (const company of pool) {
    const candidates = [company.name, ...company.aliases];
    for (const candidate of candidates) {
      const candidateUpper = candidate.trim().toUpperCase();
      if (
        candidateUpper &&
        upper.includes(candidateUpper) &&
        candidateUpper.length > bestLength
      ) {
        bestMatch = company;
        bestLength = candidateUpper.length;
      }
    }
  }

  return bestMatch;
}

/**
 * Pretvori surovi AI odgovor (validiran z AiRawExtractionSchema) v popoln osnutek polj z opozorili in zaupanjem.
 */
export interface NormalizeExtractionContext {
  fileName?: string;
  sourceText?: string;
  isEmail?: boolean;
}

export function normalizeRawExtractionToResult(
  raw: AiRawExtraction,
  companies: CompanyOption[],
  provider: AiProviderMode,
  providerLabel: string,
  textExtracted: boolean,
  context?: NormalizeExtractionContext
): ExtractionResult {
  const pool = companies.length > 0 ? companies : DEFAULT_COMPANIES;
  const fallbackCompany =
    pool.find((c) => c.code === MAIN_COMPANY_CODE) ??
    pool[0] ??
    DEFAULT_COMPANIES[0]!;
  const designCompany = pool.find((c) => c.code === DESIGN_COMPANY_CODE);

  const rawNaslovnikUpper = (raw.naslovnik ?? "").trim().toUpperCase();
  const naslovnik = cleanRecipientLegalForm(rawNaslovnikUpper);
  const naslovnikIsOwnCompany =
    isOwnCompanyName(rawNaslovnikUpper, pool) ||
    isOwnCompanyName(naslovnik, pool);

  const detectedEmail =
    Boolean(context?.isEmail) ||
    isEmailDocumentContext(context?.fileName, context?.sourceText);
  const classifiedEmailType = detectedEmail
    ? classifyEmailDocumentType(
        raw.vrstaDokumenta,
        context?.fileName,
        context?.sourceText
      )
    : null;

  const vrstaDokumenta: VrstaDokumenta =
    classifiedEmailType ?? raw.vrstaDokumenta ?? "POŠTA";
  const dedupedDescription = deduplicateServiceDescription(
    raw.vrstaStoritve ?? "",
    naslovnik
  );
  const datedDescription = normalizeDatesInDescription(dedupedDescription);
  const vrstaStoritve =
    detectedEmail && (vrstaDokumenta === "POŠTA" || vrstaDokumenta === "DOPIS")
      ? appendEmailSuffixIfNeeded(vrstaDokumenta, datedDescription, true, 65)
      : truncateServiceDescription(datedDescription, 65);

  const fzcoContext = `${raw.podjetje ?? ""} ${context?.sourceText ?? ""} ${context?.fileName ?? ""}`;
  const isInproFzco =
    /\b(?:INPRO\s*22\s+INNOVATIVE\s+DESIGN|ENPRO\s*22\s+INNOVATIVE\s+DESIGN|INNOVATIVE\s+DESIGN\s+FZCO|INPRO\s*22?\s+FZCO)\b/i.test(
      fzcoContext
    ) ||
    (/\bFZCO\b/i.test(fzcoContext) && /\b(?:INPRO|ENPRO)\b/i.test(fzcoContext));

  const boatOrMalinContext = `${naslovnik} ${vrstaStoritve}`;
  const isBoatOrMalin =
    /(?:^|[^\p{L}\p{N}])(ČOLN\p{L}*|COLNA?|PRIVEZ\p{L}*|HOTEL\s+MALIN|MIKIČ|MIKIC)(?=$|[^\p{L}\p{N}])/iu.test(
      boatOrMalinContext
    );

  let matchedCompany = normalizeCompany(raw.podjetje, pool);
  if ((isInproFzco || isBoatOrMalin) && designCompany) {
    matchedCompany = designCompany;
  }
  const company = matchedCompany ?? fallbackCompany;

  const rawDate = raw.datumPrejema?.trim() ?? "";
  const normalizedReceiptDate = normalizeDateToSlovenian(rawDate);
  const validDate = Boolean(normalizedReceiptDate);
  const datumPrejema = validDate ? normalizedReceiptDate : getTodaySlovenianDate();
  const datumDokumenta = normalizeDateToSlovenian(raw.datumDokumenta);
  const mesecObracuna = computeMesecObracuna(datumPrejema);

  const invoiceDoc = isInvoiceType(vrstaDokumenta);

  const stDobaviteljeveFakture = invoiceDoc
    ? (raw.stDobaviteljeveFakture ?? "").trim()
    : "";
  const rawInterne = invoiceDoc ? (raw.stInterneFakture ?? "").trim() : "";
  const stInterneFakture =
    vrstaDokumenta === "P_RAČUN"
      ? rawInterne || stDobaviteljeveFakture
      : rawInterne;

  const isPredracun =
    vrstaDokumenta === "POŠTA" && vrstaStoritve.includes("PREDRAČUN");

  const neto =
    !isPredracun && typeof raw.neto === "number" && Number.isFinite(raw.neto)
      ? raw.neto
      : null;
  const ddv =
    !isPredracun && typeof raw.ddv === "number" && Number.isFinite(raw.ddv)
      ? raw.ddv
      : null;
  const bruto =
    !isPredracun && typeof raw.bruto === "number" && Number.isFinite(raw.bruto)
      ? raw.bruto
      : null;

  const rawValutaTrimmed =
    typeof raw.valuta === "string" ? raw.valuta.trim() : "";
  const valuta: ValutaDokumenta = rawValutaTrimmed
    ? normalizeCurrencyCode(rawValutaTrimmed)
    : detectCurrencyFromText(context?.sourceText) ?? DEFAULT_VALUTA;

  const fields: ExtractedFieldsDraft = {
    datumPrejema,
    datumDokumenta,
    mesecObracuna,
    vrstaDokumenta,
    podjetje: company.name,
    sifraPodjetja: company.code,
    stInterneFakture,
    stDobaviteljeveFakture,
    naslovnik,
    vrstaStoritve,
    neto,
    ddv,
    bruto,
    valuta,
    placano: raw.placano ?? "",
    zalozenaSredstva: raw.zalozenaSredstva ?? "",
  };

  const naslovnikMissing =
    !naslovnik || naslovnik === "NEZNANO" || naslovnikIsOwnCompany;
  const suspiciousYear = findSuspiciousYearInDescription(
    vrstaStoritve,
    datumPrejema
  );
  const genericHandwritingDesc = isGenericHandwritingDescription(
    vrstaDokumenta,
    vrstaStoritve
  );
  const rawCompanyMentioned = Boolean(raw.podjetje?.trim());

  const confidence: FieldConfidenceMap = {
    datumPrejema: validDate ? "high" : "low",
    datumDokumenta: datumDokumenta ? "high" : "medium",
    mesecObracuna: validDate ? "high" : "medium",
    vrstaDokumenta: raw.vrstaDokumenta ? "high" : "low",
    podjetje: matchedCompany || !rawCompanyMentioned ? "high" : "low",
    sifraPodjetja: matchedCompany || !rawCompanyMentioned ? "high" : "low",
    stInterneFakture:
      vrstaDokumenta === "I_RAČUN"
        ? stInterneFakture
          ? "high"
          : "low"
        : "high",
    stDobaviteljeveFakture:
      vrstaDokumenta === "P_RAČUN"
        ? stDobaviteljeveFakture
          ? "high"
          : "low"
        : "high",
    naslovnik: naslovnikMissing ? "low" : "high",
    vrstaStoritve:
      suspiciousYear !== null || genericHandwritingDesc
        ? "low"
        : invoiceDoc
        ? "high"
        : vrstaStoritve.length > 0
        ? "high"
        : "low",
    neto: invoiceDoc ? (neto !== null ? "high" : "low") : "high",
    ddv: invoiceDoc ? (ddv !== null ? "high" : "medium") : "high",
    bruto: invoiceDoc ? (bruto !== null ? "high" : "low") : "high",
    valuta: "high",
    placano: "high",
    zalozenaSredstva: "high",
  };

  const missingFields: Array<keyof ExtractedFieldsDraft> = [];
  if (!validDate) missingFields.push("datumPrejema");
  if (!matchedCompany && rawCompanyMentioned) missingFields.push("podjetje");
  if (naslovnikMissing) missingFields.push("naslovnik");
  if (
    (!invoiceDoc && !vrstaStoritve) ||
    suspiciousYear !== null ||
    genericHandwritingDesc
  ) {
    missingFields.push("vrstaStoritve");
  }
  if (vrstaDokumenta === "P_RAČUN" && !stDobaviteljeveFakture) {
    missingFields.push("stDobaviteljeveFakture");
  }
  if (vrstaDokumenta === "I_RAČUN" && !stInterneFakture) {
    missingFields.push("stInterneFakture");
  }
  if (invoiceDoc && bruto === null) {
    missingFields.push("bruto");
  }

  const warnings: string[] = [];
  const fileNameLower = (context?.fileName ?? "").trim().toLowerCase();
  const isNonPdfByExt =
    fileNameLower.length > 0 &&
    /\.(?:eml|txt|csv|docx|xlsx|dxf|dwg|jpg|jpeg|png|webp)$/i.test(fileNameLower);
  if (!textExtracted && provider !== "gemini" && !isNonPdfByExt) {
    warnings.push(
      "PDF ne vsebuje izbrisljivega besedila (verjetno skeniran dokument). Prosimo, vnesite podatke ročno."
    );
  }
  if (!validDate) {
    warnings.push(
      "Datuma prejema ni bilo mogoče zanesljivo prebrati – vstavljen je današnji datum."
    );
  }
  if (!matchedCompany && rawCompanyMentioned) {
    warnings.push(
      `Podjetje ni bilo jasno prepoznano; prednastavljeno je ${company.name}.`
    );
  }
  if (naslovnikIsOwnCompany) {
    warnings.push(OWN_COMPANY_RECIPIENT_WARNING);
  }
  if (suspiciousYear !== null) {
    warnings.push(formatSuspiciousYearWarning(suspiciousYear));
  }
  if (genericHandwritingDesc) {
    warnings.push(GENERIC_HANDWRITING_DESCRIPTION_WARNING);
  }

  const mathCheck = checkInvoiceMath(neto, ddv, bruto);
  if (!mathCheck.valid) {
    const currencySymbol = getCurrencySymbol(valuta);
    warnings.push(
      `Opozorilo pri zneskih: neto + DDV (${mathCheck.expectedBruto?.toFixed(2)} ${currencySymbol}) se ne ujema z bruto zneskom (${bruto?.toFixed(2)} ${currencySymbol}).`
    );
    confidence.neto = "low";
    confidence.ddv = "low";
    confidence.bruto = "low";
  }

  const allowedUncertain = new Set<string>(UNCERTAIN_FIELD_NAMES);
  const uncertainFields: Array<keyof ExtractedFieldsDraft> = [];
  if (Array.isArray(raw.uncertainFields)) {
    for (const rawField of raw.uncertainFields) {
      const trimmed = rawField.trim();
      if (allowedUncertain.has(trimmed)) {
        const key = trimmed as keyof ExtractedFieldsDraft;
        if (!uncertainFields.includes(key)) {
          uncertainFields.push(key);
          confidence[key] = "low";
        }
      }
    }
  }

  const handwritingNote = raw.handwritingNote?.trim() || null;
  const hasHandwriting = Boolean(raw.hasHandwriting);

  return {
    fields,
    confidence,
    missingFields,
    warnings,
    provider,
    providerLabel,
    textExtracted,
    hasHandwriting,
    handwritingNote,
    uncertainFields,
  };
}
