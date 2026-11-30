import {
  checkInvoiceMath,
  computeMesecObracuna,
  DEFAULT_COMPANIES,
  getTodaySlovenianDate,
  isInvoiceType,
  isOwnCompanyName,
  isValidSlovenianDate,
  OWN_COMPANY_RECIPIENT_WARNING,
  truncateServiceDescription,
  UNCERTAIN_FIELD_NAMES,
  type AiRawExtraction,
  type CompanyOption,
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
export function normalizeRawExtractionToResult(
  raw: AiRawExtraction,
  companies: CompanyOption[],
  provider: AiProviderMode,
  providerLabel: string,
  textExtracted: boolean
): ExtractionResult {
  const pool = companies.length > 0 ? companies : DEFAULT_COMPANIES;
  const fallbackCompany =
    pool.find((c) => c.code === "2") ?? pool[0] ?? DEFAULT_COMPANIES[0]!;

  const naslovnik = (raw.naslovnik ?? "").trim().toUpperCase();
  const vrstaStoritve = truncateServiceDescription(raw.vrstaStoritve ?? "", 65);

  const boatOrMalinContext = `${naslovnik} ${vrstaStoritve}`;
  const isBoatOrMalin =
    /\b(ČOLN|COLNA|PRIVEZ|HOTEL\s+MALIN|MIKIČ|MIKIC)\b/i.test(
      boatOrMalinContext
    );

  let matchedCompany = normalizeCompany(raw.podjetje, pool);
  if (isBoatOrMalin && (!matchedCompany || matchedCompany.code === "2")) {
    const inovativno = pool.find((c) => c.code === "4");
    if (inovativno) {
      matchedCompany = inovativno;
    }
  }
  const company = matchedCompany ?? fallbackCompany;

  const rawDate = raw.datumPrejema?.trim() ?? "";
  const validDate = isValidSlovenianDate(rawDate);
  const datumPrejema = validDate ? rawDate : getTodaySlovenianDate();
  const mesecObracuna = computeMesecObracuna(datumPrejema);

  const vrstaDokumenta: VrstaDokumenta = raw.vrstaDokumenta ?? "POŠTA";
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

  const fields: ExtractedFieldsDraft = {
    datumPrejema,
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
    placano: raw.placano ?? "",
    zalozenaSredstva: raw.zalozenaSredstva ?? "",
  };

  const naslovnikIsOwnCompany = isOwnCompanyName(naslovnik, pool);
  const naslovnikMissing =
    !naslovnik || naslovnik === "NEZNANO" || naslovnikIsOwnCompany;

  const confidence: FieldConfidenceMap = {
    datumPrejema: validDate ? "high" : "low",
    mesecObracuna: validDate ? "high" : "medium",
    vrstaDokumenta: raw.vrstaDokumenta ? "high" : "low",
    podjetje: matchedCompany ? "high" : "low",
    sifraPodjetja: matchedCompany ? "high" : "low",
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
    vrstaStoritve: invoiceDoc
      ? "high"
      : vrstaStoritve.length > 0
      ? "high"
      : "low",
    neto: invoiceDoc ? (neto !== null ? "high" : "low") : "high",
    ddv: invoiceDoc ? (ddv !== null ? "high" : "medium") : "high",
    bruto: invoiceDoc ? (bruto !== null ? "high" : "low") : "high",
    placano: "high",
    zalozenaSredstva: "high",
  };

  const missingFields: Array<keyof ExtractedFieldsDraft> = [];
  if (!validDate) missingFields.push("datumPrejema");
  if (!matchedCompany) missingFields.push("podjetje");
  if (naslovnikMissing) missingFields.push("naslovnik");
  if (!invoiceDoc && !vrstaStoritve) missingFields.push("vrstaStoritve");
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
  if (!textExtracted) {
    warnings.push(
      "PDF ne vsebuje izbrisljivega besedila (verjetno skeniran dokument). Prosimo, vnesite podatke ročno."
    );
  }
  if (!validDate) {
    warnings.push(
      "Datuma prejema ni bilo mogoče zanesljivo prebrati – vstavljen je današnji datum."
    );
  }
  if (!matchedCompany) {
    warnings.push(
      `Podjetje ni bilo jasno prepoznano; prednastavljeno je ${company.name}.`
    );
  }
  if (naslovnikIsOwnCompany) {
    warnings.push(OWN_COMPANY_RECIPIENT_WARNING);
  }

  const mathCheck = checkInvoiceMath(neto, ddv, bruto);
  if (!mathCheck.valid) {
    warnings.push(
      `Opozorilo pri zneskih: neto + DDV (${mathCheck.expectedBruto?.toFixed(2)} €) se ne ujema z bruto zneskom (${bruto?.toFixed(2)} €).`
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
