import { z } from "zod";

export const VRSTE_DOKUMENTOV = [
  "POŠTA",
  "DOPIS",
  "P_RAČUN",
  "I_RAČUN",
] as const;

export type VrstaDokumenta = (typeof VRSTE_DOKUMENTOV)[number];

export const PLACANO_VALUES = ["", "plačano"] as const;
export type PlacanoValue = (typeof PLACANO_VALUES)[number];

export const ZALOZENA_VALUES = ["", "založena sredstva"] as const;
export type ZalozenaValue = (typeof ZALOZENA_VALUES)[number];

/**
 * Očisti kratko 3-besedno oznako naloge: brez podčrtajev, prelomov vrstic,
 * odvečnih presledkov in robnih ločil, v VELIKIH TISKANIH ČRKAH do največ maxLength znakov.
 */
export function cleanNaloga3Besede(
  value?: string | null,
  maxLength = 45
): string {
  if (!value) return "";
  const cleaned = value
    .replace(/[\r\n\t_]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^[,.;:!?•\-–—"'`]+|[,.;:!?•\-–—"'`]+$/g, "")
    .trim()
    .toUpperCase();
  if (!cleaned) return "";
  if (cleaned.length <= maxLength) return cleaned;
  const sliced = cleaned.slice(0, maxLength);
  const lastSpace = sliced.lastIndexOf(" ");
  if (lastSpace > Math.floor(maxLength * 0.45)) {
    return sliced
      .slice(0, lastSpace)
      .replace(/[,.;:!?•\-–—"'`\s]+$/g, "")
      .trim();
  }
  return sliced.replace(/[,.;:!?•\-–—"'`\s]+$/g, "").trim();
}

/**
 * Očisti ime odgovorne osebe / izvajalca (brez podčrtajev in prelomov vrstic, VELIKE ČRKE).
 */
export function cleanOdgovornaOseba(
  value?: string | null,
  maxLength = 80
): string {
  if (!value) return "";
  const cleaned = value
    .replace(/[\r\n\t_]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^[,.;:!?•\-–—"'`]+|[,.;:!?•\-–—"'`]+$/g, "")
    .trim()
    .toUpperCase();
  if (!cleaned) return "";
  if (cleaned.length <= maxLength) return cleaned;
  return cleaned.slice(0, maxLength).replace(/[,;\s]+$/g, "").trim();
}

/**
 * Očisti povzetek naloge: odstrani prelome vrstic/tabulatorje, združi presledke
 * in lepo skrajša na meji besede do največ maxLength znakov.
 */
export function cleanPovzetekNaloge(
  value?: string | null,
  maxLength = 260
): string {
  if (!value) return "";
  const cleaned = value
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\s{2,}/g, " ")
    .trim();
  if (!cleaned) return "";
  if (cleaned.length <= maxLength) return cleaned;
  const sliced = cleaned.slice(0, maxLength);
  const lastSpace = sliced.lastIndexOf(" ");
  if (lastSpace > Math.floor(maxLength * 0.5)) {
    return sliced.slice(0, lastSpace).replace(/[,;\s]+$/g, "").trim();
  }
  return sliced.replace(/[,;\s]+$/g, "").trim();
}

export const VALUTE_DOKUMENTOV = ["EUR", "USD"] as const;
export type ValutaDokumenta = (typeof VALUTE_DOKUMENTOV)[number];
export const DEFAULT_VALUTA: ValutaDokumenta = "EUR";

/**
 * Normalizira oznako valute v strogo kodo "EUR" ali "USD" (privzeto "EUR").
 */
export function normalizeCurrencyCode(value: unknown): ValutaDokumenta {
  if (typeof value !== "string") return DEFAULT_VALUTA;
  const trimmed = value.trim().toUpperCase();
  if (!trimmed) return DEFAULT_VALUTA;
  if (
    trimmed === "USD" ||
    trimmed === "$" ||
    trimmed === "US$" ||
    trimmed === "US $" ||
    trimmed === "USD$" ||
    trimmed === "USD $" ||
    trimmed === "$USD" ||
    trimmed === "DOLLAR" ||
    trimmed === "DOLLARS" ||
    trimmed === "US DOLLAR" ||
    trimmed === "US DOLLARS" ||
    trimmed === "DOLAR" ||
    trimmed === "DOLARJI" ||
    trimmed === "DOLARJEV"
  ) {
    return "USD";
  }
  return DEFAULT_VALUTA;
}

export function getCurrencySymbol(
  valuta?: ValutaDokumenta | string | null
): "€" | "$" {
  return normalizeCurrencyCode(valuta) === "USD" ? "$" : "€";
}

export function formatCurrencyAmount(
  value: number | null | undefined,
  valuta?: ValutaDokumenta | string | null
): string {
  if (value === null || value === undefined || !Number.isFinite(value)) {
    return "—";
  }
  const symbol = getCurrencySymbol(valuta);
  return `${value.toFixed(2).replace(".", ",")} ${symbol}`;
}

const STRONG_USD_AMOUNT_REGEX =
  /(?:Total|Amount\s+Due|Balance\s+Due|Grand\s+Total|Subtotal|Skupaj(?:\s+za\s+plačilo)?|Za\s+plačilo|Bruto|Neto|Končni\s+znesek)\s*:?\s*(?:(?:US\s*\$|\$|USD)\s*\d|\d[\d.,\s]*\s*(?:USD|US\s*\$|\$))/i;
const STRONG_EUR_AMOUNT_REGEX =
  /(?:Total|Amount\s+Due|Balance\s+Due|Grand\s+Total|Subtotal|Skupaj(?:\s+za\s+plačilo)?|Za\s+plačilo|Bruto|Neto|Končni\s+znesek)\s*:?\s*(?:(?:€|EUR)\s*\d|\d[\d.,\s]*\s*(?:EUR|€))/i;
const EXPLICIT_USD_TOKEN_REGEX =
  /\bUSD\b|\bUS\s*\$|\$\s*\d[\d.,]*|\d[\d.,]*\s*\$|\bUS\s+DOLLARS?\b/i;
const EXPLICIT_EUR_TOKEN_REGEX = /€|\bEUR\b/i;

/**
 * Zazna izrecno navedeno valuto iz besedila dokumenta (USD ali EUR), sicer vrne null.
 * Pri dvomu ali mešanih valutah brez jasnega dolarskega zneska nikoli ne zamenja EUR za USD.
 */
export function detectCurrencyFromText(
  text?: string | null
): ValutaDokumenta | null {
  const source = (text ?? "").trim();
  if (!source) return null;

  const hasStrongUsd = STRONG_USD_AMOUNT_REGEX.test(source);
  const hasStrongEur = STRONG_EUR_AMOUNT_REGEX.test(source);
  if (hasStrongUsd && !hasStrongEur) return "USD";
  if (hasStrongEur && !hasStrongUsd) return "EUR";

  const hasUsd = EXPLICIT_USD_TOKEN_REGEX.test(source);
  const hasEur = EXPLICIT_EUR_TOKEN_REGEX.test(source);
  if (hasUsd && !hasEur) return "USD";
  if (hasEur && !hasUsd) return "EUR";

  return null;
}

const CurrencyFieldSchema = z.preprocess((value) => {
  if (value === undefined || value === null || value === "") {
    return DEFAULT_VALUTA;
  }
  if (typeof value === "string") {
    const upper = value.trim().toUpperCase();
    if (upper === "EUR" || upper === "€" || upper === "EURO") {
      return "EUR";
    }
    if (
      upper === "USD" ||
      upper === "$" ||
      upper === "US$" ||
      upper === "US $" ||
      upper === "USD$" ||
      upper === "USD $" ||
      upper === "$USD"
    ) {
      return "USD";
    }
  }
  return value;
}, z.enum(VALUTE_DOKUMENTOV));

export interface CompanyOption {
  code: string;
  name: string;
  aliases: string[];
}

export const CompanyOptionSchema = z.object({
  code: z.string().trim().min(1, "Šifra podjetja je obvezna.").max(64),
  name: z.string().trim().min(1, "Ime podjetja je obvezno.").max(120),
  aliases: z.array(z.string().trim().max(120)).default([]),
});

export const MAIN_COMPANY_CODE = "6";
export const DESIGN_COMPANY_CODE = "1";

export const DEFAULT_COMPANIES: CompanyOption[] = [
  {
    code: MAIN_COMPANY_CODE,
    name: "INPRO GROUP D.O.O.",
    aliases: [
      "INPRO GROUP",
      "INPRO GROUP DOO",
      "INPRO 22 D.O.O.",
      "INPRO 22",
      "INPRO 22 DOO",
      "PROJEKTIVA 26 D.O.O.",
    ],
  },
  {
    code: DESIGN_COMPANY_CODE,
    name: "INPRO 22 DESIGN",
    aliases: [
      "INPRO 22 INNOVATIVE DESIGN FZCO",
      "INPRO 22 INNOVATIVE DESIGN",
      "INPRO22 INNOVATIVE DESIGN FZCO",
      "ENPRO22 INNOVATIVE DESIGN FZCO",
      "INNOVATIVE DESIGN FZCO",
      "INPRO 22 FZCO",
      "INPRO FZCO",
      "INOVATIVNO PROJEKTIRANJE 22",
      "PROJEKTIVA STUDIO 26",
    ],
  },
  {
    code: "5",
    name: "INOVATIVNO PROJEKTIRANJE 22, SLO",
    aliases: ["INPRO 22 SLO"],
  },
];

const LEGACY_MAIN_CODES = new Set(["2", "6"]);
const LEGACY_MAIN_NAMES = new Set([
  "INPRO GROUP D.O.O.",
  "INPRO GROUP DOO",
  "INPRO GROUP",
  "INPRO 22 D.O.O.",
  "INPRO 22 D.O.O",
  "INPRO 22",
  "INPRO 22 DOO",
  "PROJEKTIVA 26 D.O.O.",
]);

const LEGACY_DESIGN_NAMES = new Set([
  "INPRO 22 DESIGN",
  "INPRO 22 INNOVATIVE DESIGN FZCO",
  "INPRO 22 INNOVATIVE DESIGN",
  "INPRO22 INNOVATIVE DESIGN FZCO",
  "ENPRO22 INNOVATIVE DESIGN FZCO",
  "INNOVATIVE DESIGN FZCO",
  "INPRO 22 FZCO",
  "INPRO FZCO",
  "INOVATIVNO PROJEKTIRANJE 22",
  "PROJEKTIVA STUDIO 26",
]);

function mergeCompanyAliases(canonicalName: string, lists: string[][]): string[] {
  const seenUpper = new Set<string>([canonicalName.trim().toUpperCase()]);
  const merged: string[] = [];
  for (const list of lists) {
    for (const candidate of list) {
      const trimmed = candidate.trim();
      const upper = trimmed.toUpperCase();
      if (!trimmed || seenUpper.has(upper)) continue;
      seenUpper.add(upper);
      merged.push(trimmed);
    }
  }
  return merged;
}

function isLegacyMainCompany(company: CompanyOption): boolean {
  const code = company.code.trim();
  const name = company.name.trim().toUpperCase();
  if (!LEGACY_MAIN_CODES.has(code)) return false;
  return LEGACY_MAIN_NAMES.has(name);
}

function isLegacyDesignCompany(company: CompanyOption): boolean {
  const code = company.code.trim();
  const name = company.name.trim().toUpperCase();
  if (code === "5") return false;
  if (code === "1" || code === "3" || code === "4") {
    return LEGACY_DESIGN_NAMES.has(name);
  }
  return false;
}

function companiesRegistryEqual(
  left: CompanyOption[],
  right: CompanyOption[]
): boolean {
  if (left.length !== right.length) return false;
  return left.every((company, index) => {
    const other = right[index];
    if (!other) return false;
    if (company.code !== other.code || company.name !== other.name) return false;
    if ((company.aliases?.length ?? 0) !== (other.aliases?.length ?? 0)) {
      return false;
    }
    return (company.aliases ?? []).every(
      (alias, aliasIndex) => alias === (other.aliases?.[aliasIndex] ?? "")
    );
  });
}

/**
 * Očisti šifrant podjetij (obreže presledke in odstrani prazne vnose),
 * pri čemer natančno ohrani vse uporabniško vnesene ali urejene šifre, nazive in vzdevke.
 */
export function sanitizeCompaniesRegistry(
  companies: CompanyOption[]
): CompanyOption[] {
  if (!Array.isArray(companies) || companies.length === 0) {
    return DEFAULT_COMPANIES;
  }
  const cleaned: CompanyOption[] = [];
  const seenCodes = new Set<string>();
  for (const company of companies) {
    if (!company || typeof company !== "object") continue;
    const code = String(company.code ?? "").trim();
    const name = String(company.name ?? "").trim();
    if (!code || !name) continue;
    const codeKey = code.toUpperCase();
    if (seenCodes.has(codeKey)) continue;
    seenCodes.add(codeKey);
    const aliases = Array.isArray(company.aliases)
      ? company.aliases
          .map((alias) => String(alias ?? "").trim())
          .filter(Boolean)
      : [];
    cleaned.push({ code, name, aliases });
  }
  return cleaned.length > 0 ? cleaned : DEFAULT_COMPANIES;
}

/**
 * Samodejno posodobi shranjeni šifrant podjetij:
 * - šifro "2" (INPRO GROUP D.O.O. / stari INPRO 22) preslika v šifro "6",
 * - šifri "3" (FZCO) in "4" (INOVATIVNO PROJEKTIRANJE 22) združi v šifro "1"
 *   (INPRO 22 DESIGN),
 * - šifro "5" pusti ločeno, da se ne zlije s šifro "6" ali "1",
 * - druga uporabniška podjetja ohrani.
 */
export function migrateCompaniesRegistry(
  companies: CompanyOption[]
): { companies: CompanyOption[]; migrated: boolean } {
  if (!Array.isArray(companies) || companies.length === 0) {
    return { companies: DEFAULT_COMPANIES, migrated: true };
  }

  const defaultMain =
    DEFAULT_COMPANIES.find((c) => c.code === MAIN_COMPANY_CODE) ??
    DEFAULT_COMPANIES[0]!;
  const defaultDesign =
    DEFAULT_COMPANIES.find((c) => c.code === DESIGN_COMPANY_CODE) ??
    DEFAULT_COMPANIES[1]!;

  const mainSources = companies.filter(isLegacyMainCompany);
  const designSources = companies.filter(isLegacyDesignCompany);
  const consumed = new Set<CompanyOption>([...mainSources, ...designSources]);
  const others = companies.filter((company) => !consumed.has(company));

  const mainEntry: CompanyOption = {
    code: defaultMain.code,
    name: defaultMain.name,
    aliases: mergeCompanyAliases(defaultMain.name, [
      defaultMain.aliases,
      mainSources.map((company) => company.name),
      mainSources.flatMap((company) =>
        Array.isArray(company.aliases) ? company.aliases : []
      ),
    ]),
  };

  const designEntry: CompanyOption = {
    code: defaultDesign.code,
    name: defaultDesign.name,
    aliases: mergeCompanyAliases(defaultDesign.name, [
      defaultDesign.aliases,
      designSources.map((company) => company.name),
      designSources.flatMap((company) =>
        Array.isArray(company.aliases) ? company.aliases : []
      ),
    ]),
  };

  const nextCompanies = [mainEntry, designEntry, ...others];
  const migrated = !companiesRegistryEqual(companies, nextCompanies);
  return { companies: nextCompanies, migrated };
}

/**
 * Stare šifre 2/3/4 na že shranjenih dokumentih uskladi z novim šifrantom.
 */
export function remapLegacyCompanyAssignment(
  podjetje: string,
  sifra: string,
  companies: CompanyOption[] = DEFAULT_COMPANIES
): { podjetje: string; sifraPodjetja: string } {
  const code = sifra.trim();
  const name = podjetje.trim();
  const upper = name.toUpperCase();
  const main = companies.find((c) => c.code === MAIN_COMPANY_CODE);
  const design = companies.find((c) => c.code === DESIGN_COMPANY_CODE);

  const matchesTerms = (terms: string[]) =>
    terms.some((term) => term.trim().toUpperCase() === upper);

  if (
    main &&
    (code === "2" || code === MAIN_COMPANY_CODE) &&
    matchesTerms([main.name, ...main.aliases, "INPRO GROUP D.O.O."])
  ) {
    return { podjetje: main.name, sifraPodjetja: main.code };
  }

  if (design && (code === "3" || code === "4" || code === DESIGN_COMPANY_CODE)) {
    const designTerms = [design.name, ...design.aliases];
    if (
      matchesTerms(designTerms) ||
      code === "3" ||
      (code === "4" && upper === "INOVATIVNO PROJEKTIRANJE 22")
    ) {
      return { podjetje: design.name, sifraPodjetja: design.code };
    }
  }

  const byName = companies.find((c) => c.name.toUpperCase() === upper);
  if (byName) {
    return { podjetje: byName.name, sifraPodjetja: byName.code };
  }

  return { podjetje: name, sifraPodjetja: code || sifra };
}

export const OWN_COMPANY_RECIPIENT_WARNING =
  "Pozor: v polju Naslovnik je vpisano lastno podjetje. Vpišite dejanskega dobavitelja ali pošiljatelja.";

function normalizeCompanyComparisonText(input: string): string {
  return input
    .toUpperCase()
    .replace(/[.,;:/\-_]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Preveri, ali besedilo predstavlja ime ali vzdevek kateregakoli lastnega podjetja iz šifranta.
 */
export function isOwnCompanyName(
  value: string | null | undefined,
  companies: CompanyOption[] = DEFAULT_COMPANIES
): boolean {
  if (!value) return false;
  const normalizedVal = normalizeCompanyComparisonText(value);
  if (!normalizedVal) return false;

  const pool = [...(companies.length > 0 ? companies : []), ...DEFAULT_COMPANIES];
  for (const company of pool) {
    for (const rawTerm of [company.name, ...(company.aliases ?? [])]) {
      const normalizedTerm = normalizeCompanyComparisonText(rawTerm);
      if (normalizedTerm.length < 4) continue;
      if (
        normalizedVal === normalizedTerm ||
        normalizedVal.startsWith(`${normalizedTerm} `) ||
        normalizedVal.endsWith(` ${normalizedTerm}`) ||
        normalizedVal.includes(` ${normalizedTerm} `)
      ) {
        return true;
      }
    }
  }
  return false;
}

export const GENERIC_HANDWRITING_DESCRIPTION_WARNING =
  "Opis rokopisa je preveč splošen – uporabite 'Ponovi za rokopis' ali dopišite datum/projekt.";

/**
 * Zamenja morebitne podčrtaje `_` s presledkom, da v imenih datotek ne ustvarjajo lažnih ločil.
 */
export function replaceUnderscoresWithSpaces(value: string): string {
  return value.replace(/_+/g, " ").replace(/\s{2,}/g, " ").trim();
}

const LEGAL_FORM_REGEX =
  /(?:,\s*|\s+)D\.?\s*O\.?\s*O\.?(?=\s|$|,|;)|(?:,\s*|\s+)D\.?\s*N\.?\s*O\.?(?=\s|$|,|;)|(?:,\s*|\s+)D\.?\s*D\.?(?=\s|$|,|;)/gi;

/**
 * Odstrani pravne oblike (D.O.O., D.O.O, D.D., D.N.O.) iz naziva prejemnika/izdajatelja,
 * ne da bi okrnil vmesno ime kraja (npr. "SAM D.O.O. DOMŽALE" -> "SAM DOMŽALE").
 */
export function cleanRecipientLegalForm(value: string): string {
  const trimmed = replaceUnderscoresWithSpaces(value).toUpperCase();
  if (!trimmed) return "";

  const stripped = trimmed
    .replace(LEGAL_FORM_REGEX, " ")
    .replace(/^[,\s.\-]+|[,\s.\-]+$/g, "")
    .replace(/\s{2,}/g, " ")
    .trim();

  return stripped || trimmed;
}

function normalizeTokenForComparison(token: string): string {
  return token
    .toUpperCase()
    .replace(/[^A-ZČŠŽĆĐ0-9]/g, "")
    .trim();
}

function wordsStemMatch(a: string, b: string): boolean {
  const na = normalizeTokenForComparison(a);
  const nb = normalizeTokenForComparison(b);
  if (!na || !nb) return false;
  if (na === nb) return true;
  // Slovenski skloni iste besede/kraja (npr. DOMŽALAH/DOMŽALE ali neobstojni E v KOPRU/KOPER)
  if (na.length >= 4 && nb.length >= 4) {
    if (na.startsWith(nb.slice(0, 4)) || nb.startsWith(na.slice(0, 4))) {
      return true;
    }
    if (na.slice(0, 3) === nb.slice(0, 3)) {
      const stripVowels = (s: string) => s.replace(/[AEIOU]/g, "");
      const ca = stripVowels(na);
      const cb = stripVowels(nb);
      if (ca.length >= 3 && ca === cb) {
        return true;
      }
    }
  }
  return false;
}

/**
 * Odstrani podvajanje naslovnika ter podvojene besede/kraje v opisu `vrstaStoritve`
 * (npr. "POTRDILO O PLAČILU, ROLTEK" pri naslovniku "ROLTEK" -> "POTRDILO O PLAČILU",
 * "SESTANEK V KOPRU, KOPER" -> "SESTANEK V KOPRU", "PZI MEŽIK, MEŽIK" -> "PZI MEŽIK").
 */
export function deduplicateServiceDescription(
  description: string,
  naslovnik: string
): string {
  const cleanedRaw = replaceUnderscoresWithSpaces(description)
    .toUpperCase()
    .replace(/\s*,\s*,+/g, ", ")
    .replace(/^[,\s]+|[,\s]+$/g, "");
  if (!cleanedRaw) return "";

  const cleanNaslovnik = cleanRecipientLegalForm(naslovnik);
  const naslovnikForms = new Set(
    [naslovnik.trim().toUpperCase(), cleanNaslovnik].filter(Boolean)
  );

  const segments = cleanedRaw
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);

  if (segments.length === 0) return "";

  // Odstrani segmente, ki so enaki naslovniku ali njegovemu predponskemu delu
  const withoutRecipientSegments = segments.filter((seg) => {
    const cleanSeg = cleanRecipientLegalForm(seg);
    if (naslovnikForms.has(seg) || (cleanSeg && naslovnikForms.has(cleanSeg))) {
      return false;
    }
    return true;
  });

  // Če bi odstranitev naslovnika izbrisala celoten opis (npr. na POŠTA/DOPIS), raje ohrani izvirni opis
  const workingSegments =
    withoutRecipientSegments.length > 0 ? withoutRecipientSegments : segments;

  const dedupedSegments: string[] = [];
  for (const seg of workingSegments) {
    const segNorm = normalizeTokenForComparison(seg);
    if (!segNorm) continue;

    // Izpusti segment, če se enaka beseda ali kraj (tudi v drugem sklonu, npr. KOPRU vs KOPER)
    // že pojavlja kot samostojna beseda v prejšnjih segmentih.
    const previousWords = dedupedSegments
      .join(" ")
      .split(/\s+/)
      .filter(Boolean);
    const segWords = seg.split(/\s+/).filter(Boolean);

    const isRedundantSingleTerm =
      segWords.length <= 2 &&
      segWords.every((sw) =>
        previousWords.some((pw) => wordsStemMatch(pw, sw))
      );

    const isExactDuplicate = dedupedSegments.some(
      (prev) => normalizeTokenForComparison(prev) === segNorm
    );

    if (!isExactDuplicate && !isRedundantSingleTerm) {
      dedupedSegments.push(seg);
    }
  }

  return dedupedSegments
    .join(", ")
    .replace(/\s*,\s*,+/g, ", ")
    .replace(/^[,\s]+|[,\s]+$/g, "")
    .trim();
}

/**
 * Preveri, ali gre glede na ime datoteke ali vsebino za e-poštno sporočilo (EML ali izpis e-maila).
 */
export function isEmailDocumentContext(
  fileName?: string,
  sourceText?: string
): boolean {
  const lowerName = (fileName ?? "").trim().toLowerCase();
  if (lowerName.endsWith(".eml")) return true;
  if (/^(?:gmail|outlook|mail)[\s_-]/i.test(lowerName)) {
    return true;
  }

  const text = sourceText ?? "";
  if (!text) return false;
  if (/mail\.google\.com|gmail\s+-/i.test(text)) {
    return true;
  }

  let headerHits = 0;
  if (/^(?:From|Od)\s*:/im.test(text)) headerHits++;
  if (/^(?:To|Za)\s*:/im.test(text)) headerHits++;
  if (/^(?:Subject|Zadeva)\s*:/im.test(text)) headerHits++;
  return headerHits >= 2;
}

const INTERNAL_INPRO_EMAIL_DOMAIN_REGEX =
  /@(?:inpro-projektiranje\.com|inpro22\.si|inprogroup\.si)\b/i;

const INTERNAL_INPRO_PERSON_NAMES = new Set([
  "LUKA POVHE",
  "ŽIGA POVHE",
  "ALENKA POVHE",
  "ZALA POVHE",
  "IGOR POVHE",
  "JERNEJ JENSTERLE",
  "SAMIR EMUŠIČ",
  "MILAN KOSTREVC",
  "DAMJAN PRUSNIK",
  "DARČI HROVAT PODBEVŠEK",
  "KLARA",
  "PLAN DELA",
  "ČOLN",
  "DEDNA GORA",
  "MALNI",
]);

function isEmailHeaderPartyInternal(headerValue: string): boolean {
  const emailAddresses =
    headerValue.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) ?? [];
  if (emailAddresses.length > 0) {
    return emailAddresses.every((addr) =>
      INTERNAL_INPRO_EMAIL_DOMAIN_REGEX.test(addr)
    );
  }
  if (isOwnCompanyName(headerValue, DEFAULT_COMPANIES)) {
    return true;
  }
  const upper = headerValue.trim().toUpperCase();
  for (const name of INTERNAL_INPRO_PERSON_NAMES) {
    if (upper.includes(name)) return true;
  }
  return false;
}

/**
 * Preveri, ali besedilo vsebuje glavi pošiljatelja (`Od:` / `From:`) in prejemnika (`Za:` / `To:`).
 */
export function hasEmailAddressHeaders(sourceText?: string): boolean {
  const text = sourceText ?? "";
  if (!text) return false;
  return (
    /^(?:From|Od)\s*:\s*.+$/im.test(text) &&
    /^(?:To|Za)\s*:\s*.+$/im.test(text)
  );
}

/**
 * Preveri, ali gre za interno e-pošto znotraj INPRO GROUP / INPRO 22 (tako pošiljatelj kot
 * prejemnik imata domeno podjetja ali pripadata zaposlenim/lastnemu podjetju).
 */
export function isInternalInproEmailContext(sourceText?: string): boolean {
  const text = sourceText ?? "";
  if (!text) return false;
  const fromMatch = /^(?:From|Od)\s*:\s*(.+)$/im.exec(text);
  const toMatch = /^(?:To|Za)\s*:\s*(.+)$/im.exec(text);
  if (!fromMatch?.[1] || !toMatch?.[1]) {
    return false;
  }
  return (
    isEmailHeaderPartyInternal(fromMatch[1]) &&
    isEmailHeaderPartyInternal(toMatch[1])
  );
}

const INPRO_SENDER_NAME_REGEX =
  /\b(?:INPRO\s+GROUP|INPRO\s*22|INPRO\s+PROJEKTIRANJE|INOVATIVNO\s+PROJEKTIRANJE)\b/i;

/**
 * Pošiljatelj (`Od:` / `From:`) je INPRO: naziv podjetja, domena e-pošte
 * ali znan sodelavec (tudi manj formalna interna pošta).
 */
export function isInproEmailSender(headerValue: string | null | undefined): boolean {
  const value = (headerValue ?? "").trim();
  if (!value) return false;

  const emailAddresses =
    value.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi) ?? [];
  if (emailAddresses.some((addr) => INTERNAL_INPRO_EMAIL_DOMAIN_REGEX.test(addr))) {
    return true;
  }
  if (isOwnCompanyName(value, DEFAULT_COMPANIES)) return true;
  if (INPRO_SENDER_NAME_REGEX.test(value)) return true;

  const upper = value.toUpperCase();
  for (const name of INTERNAL_INPRO_PERSON_NAMES) {
    if (name.length >= 4 && upper.includes(name)) return true;
  }
  return false;
}

export function extractEmailFromHeader(sourceText?: string): string | null {
  const match = /^(?:From|Od)\s*:\s*(.+)$/im.exec(sourceText ?? "");
  const value = match?.[1]?.trim();
  return value || null;
}

/**
 * E-pošta, ki jo pošlje INPRO (tudi sebi ali sodelavcem), je DOPIS.
 * Prejeta pošta zunanjega pošiljatelja ostane POŠTA.
 * Brez glave pošiljatelja se uradni izhodni dopis (oznaka DOPIS) ohrani.
 */
export function classifyEmailDocumentType(
  rawVrsta: VrstaDokumenta | null | undefined,
  fileName?: string,
  sourceText?: string
): VrstaDokumenta | null {
  if (!isEmailDocumentContext(fileName, sourceText)) return null;
  const fromHeader = extractEmailFromHeader(sourceText);
  if (fromHeader) {
    return isInproEmailSender(fromHeader) ? "DOPIS" : "POŠTA";
  }
  if (rawVrsta === "DOPIS") return "DOPIS";
  return "POŠTA";
}

/**
 * Preveri, ali je naslovnik tipičen interni naslovnik/zaposleni pri e-pošti brez izvlečenih glav.
 */
export function isLikelyInternalEmailRecipient(
  rawNaslovnik: string,
  cleanedNaslovnik: string,
  companies: CompanyOption[] = DEFAULT_COMPANIES
): boolean {
  if (
    isOwnCompanyName(rawNaslovnik, companies) ||
    isOwnCompanyName(cleanedNaslovnik, companies)
  ) {
    return true;
  }
  return INTERNAL_INPRO_PERSON_NAMES.has(cleanedNaslovnik.trim().toUpperCase());
}

/**
 * Pretvori vse veljavne datume oblike `D.M.LLLL`, `D. M. LLLL`, `DD.M.LLLL`, `D.MM.LLLL`
 * znotraj opisa `vrstaStoritve` v strogi zapis `DD.MM.LLLL` z vodilnimi ničlami
 * (npr. `3.12.2026` -> `03.12.2026`, `13.3.2026` -> `13.03.2026`).
 * Parcelnih številk in številk faktur (npr. `1245/2`, `1943-521`) ne spreminja.
 */
export function normalizeDatesInDescription(input: string): string {
  if (!input) return "";
  return input.replace(
    /(?<![\d/.-])(\d{1,2})\.\s*(\d{1,2})\.\s*((?:19|20)\d{2})(?![\d/.-])/g,
    (full, dStr: string, mStr: string, yStr: string) => {
      const candidate = `${dStr.padStart(2, "0")}.${mStr.padStart(2, "0")}.${yStr}`;
      return isValidSlovenianDate(candidate) ? candidate : full;
    }
  );
}

/**
 * Za POŠTA / DOPIS pri e-poštnih dokumentih samodejno doda ", EMAIL" na konec opisa,
 * če "EMAIL" še ni prisoten (brez podvajanja ali praznih vejic), pri čemer najprej
 * skrajša osnovni opis, da se ", EMAIL" nikoli ne odreže.
 */
export function appendEmailSuffixIfNeeded(
  vrstaDokumenta: VrstaDokumenta,
  vrstaStoritve: string,
  isEmail: boolean,
  maxLength = 65
): string {
  const trimmed = replaceUnderscoresWithSpaces(vrstaStoritve)
    .toUpperCase()
    .replace(/[,\s]+$/g, "");
  if (!isEmail || (vrstaDokumenta !== "POŠTA" && vrstaDokumenta !== "DOPIS")) {
    return trimmed;
  }

  const baseWithoutTrailingEmail = trimmed
    .replace(/(?:,\s*|\s+)EMAIL$/i, "")
    .replace(/[,\s]+$/g, "")
    .trim();

  if (!baseWithoutTrailingEmail) return "EMAIL";

  if (/\bEMAIL\b/i.test(baseWithoutTrailingEmail)) {
    const truncatedWithEmail = truncateServiceDescription(trimmed, maxLength);
    if (/\bEMAIL\b/i.test(truncatedWithEmail)) {
      return truncatedWithEmail;
    }
  }

  const suffix = ", EMAIL";
  const maxBaseLen = Math.max(10, maxLength - suffix.length);
  const truncatedBase = truncateServiceDescription(
    baseWithoutTrailingEmail,
    maxBaseLen
  );
  return `${truncatedBase}${suffix}`;
}

/**
 * Zazna 4-mestno letnico v opisu `vrstaStoritve`, ki odstopa za več kot 1 leto
 * od leta datuma prejema (npr. 2016 ob datumu prejema 2026). Katastrske / parcelne številke
 * (npr. 1943-521, 1245/2) so izključene.
 */
export function findSuspiciousYearInDescription(
  vrstaStoritve: string,
  datumPrejema: string
): number | null {
  const dateParts = parseSlovenianDateParts(datumPrejema);
  if (!dateParts) return null;

  const trimmed = vrstaStoritve.trim();
  if (!trimmed) return null;

  const yearRegex = /(?<![/\d-])((?:19|20)\d{2})(?![/\d-])/g;
  let match: RegExpExecArray | null;
  while ((match = yearRegex.exec(trimmed)) !== null) {
    const yearStr = match[1];
    if (!yearStr) continue;
    const candidateYear = Number(yearStr);
    const before = trimmed.slice(0, match.index);
    if (/(?:STAVB[AE]?|PARC(?:EL[AE]?)?|K\.?\s*O\.?)\s*$/i.test(before)) {
      continue;
    }
    if (Math.abs(candidateYear - dateParts.year) > 1) {
      return candidateYear;
    }
  }
  return null;
}

export function formatSuspiciousYearWarning(year: number): string {
  return `Preverite letnico v opisu (zaznana letnica ${year} odstopa od datuma prejema).`;
}

/**
 * Preveri, ali je opis pri `POŠTA` (vključno s `PLAN DELA`) le generična oznaka rokopisa brez datuma/projekta.
 */
export function isGenericHandwritingDescription(
  vrstaDokumenta: VrstaDokumenta,
  vrstaStoritve: string
): boolean {
  if (vrstaDokumenta !== "POŠTA") {
    return false;
  }
  const normalized = vrstaStoritve
    .trim()
    .toUpperCase()
    .replace(/\s+/g, " ");
  if (!normalized) return false;

  // Če vsebuje konkreten datum (DD.MM.LLLL), ni le generičen opis
  if (/\b\d{1,2}\.\d{1,2}\.\d{4}\b/.test(normalized)) {
    return false;
  }

  const normalizedPlain = normalized
    .replace(/\bEMAIL\b/g, "")
    .replace(/[,;\s]+/g, " ")
    .trim();

  const genericPhrases = new Set([
    "ROČNI ZAPIS",
    "ROČNI ZAPISKI",
    "ROČNI ZAPISEK",
    "ZAPISKI",
    "ZAPISKI ROČNI ZAPIS",
    "ROČNI ZAPIS ZAPISKI",
    "ZAPISI Z ROČNIMI PRIPISI",
    "ZAPISKI Z ROČNIMI PRIPISI",
    "ROČNI ZAPISI",
    "ROČNI PRIPISI",
  ]);

  if (genericPhrases.has(normalizedPlain)) {
    return true;
  }

  // Če so edine besede v opisu kombinacija rokopisnih splošnih besed
  const tokens = normalizedPlain.split(/\s+/).filter(Boolean);
  const genericTokens = new Set([
    "ROČNI",
    "ROČNE",
    "ROČNA",
    "ROČNIMI",
    "ZAPIS",
    "ZAPISI",
    "ZAPISKI",
    "ZAPISEK",
    "PRIPIS",
    "PRIPISI",
    "Z",
    "IN",
    "TER",
  ]);
  return (
    tokens.length >= 1 &&
    tokens.every((token) => genericTokens.has(token)) &&
    tokens.some((token) => token.startsWith("ROČN") || token.startsWith("ZAPIS"))
  );
}

const SLOVENIAN_DATE_REGEX = /^(\d{2})\.(\d{2})\.(\d{4})$/;
const ISO_DATE_REGEX = /^(\d{4})-(\d{2})-(\d{2})$/;

export function parseSlovenianDateParts(
  value: string
): { day: number; month: number; year: number } | null {
  const match = SLOVENIAN_DATE_REGEX.exec(value.trim());
  if (!match) return null;
  const day = Number(match[1]);
  const month = Number(match[2]);
  const year = Number(match[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1900 || year > 2100) {
    return null;
  }
  const date = new Date(year, month - 1, day);
  if (
    date.getFullYear() !== year ||
    date.getMonth() !== month - 1 ||
    date.getDate() !== day
  ) {
    return null;
  }
  return { day, month, year };
}

/**
 * Preveri, ali je datum v veljavnem slovenskem zapisu DD.MM.LLLL in predstavlja obstoječ koledarski dan.
 */
export function isValidSlovenianDate(value: string): boolean {
  return parseSlovenianDateParts(value) !== null;
}

/**
 * Iz datuma prejema (DD.MM.LLLL) izračuna ISO datum za Excel stolpec DATUM A. (LLLL-MM-DD).
 */
export function computeDatumA(datumPrejema: string): string {
  const parts = parseSlovenianDateParts(datumPrejema);
  if (!parts) return "";
  const yyyy = String(parts.year);
  const mm = String(parts.month).padStart(2, "0");
  const dd = String(parts.day).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
}

/**
 * Pretvori slovenski datum DD.MM.LLLL v Date objekt v UTC (brez časovnega zamika za Excel).
 */
export function slovenianDateToUtcDate(datumPrejema: string): Date | null {
  const parts = parseSlovenianDateParts(datumPrejema);
  if (!parts) return null;
  return new Date(Date.UTC(parts.year, parts.month - 1, parts.day));
}

/**
 * Pretvori ISO datum LLLL-MM-DD v slovenski zapis DD.MM.LLLL.
 */
export function isoDateToSlovenianDate(isoDate: string): string {
  const match = ISO_DATE_REGEX.exec(isoDate.trim());
  if (!match) return "";
  const candidate = `${match[3]!}.${match[2]!}.${match[1]!}`;
  return isValidSlovenianDate(candidate) ? candidate : "";
}

/**
 * Normalizira različne zapise datuma (D.M.LLLL, D. M. LLLL, DD.MM.LL, LLLL-MM-DD, DD/MM/LLLL)
 * v strogi slovenski zapis DD.MM.LLLL z vodilnimi ničlami. Če datum ni veljaven, vrne prazen niz "".
 */
export function normalizeDateToSlovenian(raw?: string | null): string {
  if (!raw) return "";
  const trimmed = raw.trim();
  if (!trimmed) return "";
  if (isValidSlovenianDate(trimmed)) return trimmed;

  const iso = isoDateToSlovenianDate(trimmed);
  if (iso) return iso;

  const dmyDot = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{2}|\d{4})\.?$/.exec(trimmed);
  if (dmyDot) {
    const rawYear = dmyDot[3]!;
    const fullYear =
      rawYear.length === 2
        ? String(Number(rawYear) <= 50 ? 2000 + Number(rawYear) : 1900 + Number(rawYear))
        : rawYear;
    const candidate = `${dmyDot[1]!.padStart(2, "0")}.${dmyDot[2]!.padStart(2, "0")}.${fullYear}`;
    return isValidSlovenianDate(candidate) ? candidate : "";
  }

  const dmySlash = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})$/.exec(trimmed);
  if (dmySlash) {
    const rawYear = dmySlash[3]!;
    const fullYear =
      rawYear.length === 2
        ? String(Number(rawYear) <= 50 ? 2000 + Number(rawYear) : 1900 + Number(rawYear))
        : rawYear;
    const candidate = `${dmySlash[1]!.padStart(2, "0")}.${dmySlash[2]!.padStart(2, "0")}.${fullYear}`;
    return isValidSlovenianDate(candidate) ? candidate : "";
  }

  return "";
}

/**
 * Vrne današnji lokalni datum v ISO obliki LLLL-MM-DD.
 */
export function getTodayIsoDate(): string {
  const now = new Date();
  const yyyy = String(now.getFullYear());
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
}

/**
 * Iz datuma prejema (DD.MM.LLLL) samodejno izračuna mesec obračuna v obliki 1.MM.LLLL.
 */
export function computeMesecObracuna(datumPrejema: string): string {
  const parts = parseSlovenianDateParts(datumPrejema);
  if (!parts) return "";
  const mm = String(parts.month).padStart(2, "0");
  return `1.${mm}.${parts.year}`;
}

/**
 * Sinhronizira vsa datumska polja iz datuma prejema (DD.MM.LLLL).
 */
export function deriveDateFields(datumPrejema: string): {
  datumA: string;
  datumPrejema: string;
  mesecObracuna: string;
} {
  const trimmed = datumPrejema.trim();
  return {
    datumA: computeDatumA(trimmed),
    datumPrejema: trimmed,
    mesecObracuna: computeMesecObracuna(trimmed),
  };
}

/**
 * Vrne današnji datum v slovenski obliki DD.MM.LLLL.
 */
export function getTodaySlovenianDate(): string {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, "0");
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const yyyy = String(now.getFullYear());
  return `${dd}.${mm}.${yyyy}`;
}

/**
 * Oblikuje bruto znesek za ime datoteke z uporabo slovenske decimalne vejice brez nepotrebnih ničel.
 * Primer: 793 -> "793", 14.5 -> "14,5", 14.55 -> "14,55", null -> "".
 */
export function formatAmountForFilename(bruto: number | null | undefined): string {
  if (bruto === null || bruto === undefined || !Number.isFinite(bruto)) {
    return "";
  }
  const rounded = Math.round(bruto * 100) / 100;
  const formatted = rounded.toFixed(2).replace(/\.?0+$/, "");
  return formatted.replace(".", ",");
}

/**
 * Preveri matematično skladnost računa: neto + ddv == bruto (z toleranco 0.01 EUR za zaokroževanje).
 */
export function checkInvoiceMath(
  neto: number | null | undefined,
  ddv: number | null | undefined,
  bruto: number | null | undefined
): { valid: boolean; expectedBruto?: number; diff?: number } {
  if (
    neto === null ||
    neto === undefined ||
    ddv === null ||
    ddv === undefined ||
    bruto === null ||
    bruto === undefined
  ) {
    return { valid: true };
  }
  if (!Number.isFinite(neto) || !Number.isFinite(ddv) || !Number.isFinite(bruto)) {
    return { valid: true };
  }
  const expectedBruto = Math.round((neto + ddv) * 100) / 100;
  const diff = Math.round((bruto - expectedBruto) * 100) / 100;
  return {
    valid: Math.abs(diff) <= 0.01,
    expectedBruto,
    diff,
  };
}

/**
 * Sanitizira posamezen segment imena datoteke:
 * - nedovoljene znake (/ \ : * ? " < > |) zamenja z "-"
 * - odstrani krmilne znake in prepreči ".." potovanja po mapah
 * - združi zaporedne presledke in obreže robove
 */
export function sanitizeFilenameSegment(input: string): string {
  return input
    .replace(/[\x00-\x1F\x7F]/g, "")
    .replace(/[\/\\:*?"<>|]/g, "-")
    .replace(/\.{2,}/g, ".")
    .replace(/\s+/g, " ")
    .trim();
}

export function isInvoiceType(vrsta: VrstaDokumenta): boolean {
  return vrsta === "P_RAČUN" || vrsta === "I_RAČUN";
}

export function isOutgoingDocumentType(vrsta: VrstaDokumenta): boolean {
  return vrsta === "I_RAČUN" || vrsta === "DOPIS";
}

/**
 * Skrajša opis storitve/zadeve na največ maxLength znakov (privzeto 65) v VELIKIH TISKANIH ČRKAH
 * ter prepreči rezanje sredi besede, kadar je to mogoče.
 */
export function truncateServiceDescription(
  input: string,
  maxLength = 65
): string {
  const normalized = replaceUnderscoresWithSpaces(input).toUpperCase();
  if (normalized.length <= maxLength) return normalized;
  const sliced = normalized.slice(0, maxLength);
  const lastSpace = sliced.lastIndexOf(" ");
  if (lastSpace > Math.floor(maxLength * 0.5)) {
    return sliced.slice(0, lastSpace).replace(/[,\s]+$/g, "").trim();
  }
  return sliced.replace(/[,\s]+$/g, "").trim();
}

export const DocumentMetadataSchema = z
  .object({
    id: z.coerce
      .number({ invalid_type_error: "ID mora biti celo število." })
      .int("ID mora biti celo število.")
      .min(1, "ID mora biti pozitiven."),
    datumA: z.string().trim().default(""),
    datumPrejema: z
      .string()
      .trim()
      .refine(isValidSlovenianDate, {
        message: "Datum prejema mora biti v veljavni obliki DD.MM.LLLL.",
      }),
    datumDokumenta: z
      .string()
      .trim()
      .default("")
      .refine((v) => !v || isValidSlovenianDate(v), {
        message: "Datum dokumenta mora biti v veljavni obliki DD.MM.LLLL.",
      }),
    mesecObracuna: z.string().trim(),
    vrstaDokumenta: z.enum(VRSTE_DOKUMENTOV, {
      errorMap: () => ({ message: "Izberite veljavno vrsto dokumenta." }),
    }),
    podjetje: z.string().trim().min(1, "Podjetje je obvezno.").max(120),
    sifraPodjetja: z.string().trim().min(1, "Šifra podjetja je obvezna.").max(64),
    stInterneFakture: z.string().trim().max(80).default(""),
    stDobaviteljeveFakture: z.string().trim().max(80).default(""),
    naslovnik: z
      .string()
      .trim()
      .min(1, "Naslovnik / pošiljatelj je obvezen.")
      .max(160)
      .transform((v) => replaceUnderscoresWithSpaces(v).toUpperCase()),
    vrstaStoritve: z
      .string()
      .trim()
      .max(240)
      .default("")
      .transform((v) => replaceUnderscoresWithSpaces(v).toUpperCase()),
    neto: z.number().finite().min(0, "Neto znesek ne more biti negativen.").nullable().default(null),
    ddv: z.number().finite().min(0, "DDV ne more biti negativen.").nullable().default(null),
    bruto: z.number().finite().min(0, "Bruto znesek ne more biti negativen.").nullable().default(null),
    valuta: CurrencyFieldSchema.default(DEFAULT_VALUTA),
    placano: z.enum(PLACANO_VALUES).default(""),
    zalozenaSredstva: z.enum(ZALOZENA_VALUES).default(""),
    vkljuciVTerminskiPlan: z.boolean().default(false),
    imeDatotekePoMeri: z.string().trim().max(180).optional(),
    fileExtension: z.string().trim().max(16).nullable().optional(),
  })
  .superRefine((doc, ctx) => {
    if (!isInvoiceType(doc.vrstaDokumenta)) {
      if (doc.vrstaStoritve.length === 0) {
        ctx.addIssue({
          code: z.ZodIssueCode.custom,
          path: ["vrstaStoritve"],
          message: "Vrsta storitve / zadeva je obvezna za POŠTA in DOPIS.",
        });
      }
      if (doc.stInterneFakture.length > 0) {
        ctx.addIssue({
          code: z.ZodIssueCode.custom,
          path: ["stInterneFakture"],
          message: "Dokumenti vrste POŠTA ali DOPIS ne smejo imeti številke interne fakture.",
        });
      }
      if (doc.stDobaviteljeveFakture.length > 0) {
        ctx.addIssue({
          code: z.ZodIssueCode.custom,
          path: ["stDobaviteljeveFakture"],
          message: "Dokumenti vrste POŠTA ali DOPIS ne smejo imeti številke dobaviteljeve fakture.",
        });
      }
    }
  })
  .transform((doc) => {
    if (
      doc.vrstaDokumenta === "P_RAČUN" &&
      doc.stInterneFakture.length === 0 &&
      doc.stDobaviteljeveFakture.length > 0
    ) {
      return {
        ...doc,
        stInterneFakture: doc.stDobaviteljeveFakture,
      };
    }
    return doc;
  });

export type DocumentMetadata = z.infer<typeof DocumentMetadataSchema>;

export const FILENAME_CASE_STYLES = ["as_is", "upper", "lower"] as const;
export type FilenameCaseStyle = (typeof FILENAME_CASE_STYLES)[number];

export type FilenameRuleMode = "default" | "custom";

export interface FilenameRuleConfig {
  mode: FilenameRuleMode;
  prompt: string;
  template: string;
  caseStyle: FilenameCaseStyle;
  aiInstruction: string;
  summary: string;
}

export const FilenameRuleConfigSchema = z.object({
  mode: z.enum(["default", "custom"]).default("default"),
  prompt: z.string().max(600).default(""),
  template: z.string().trim().max(240).default(""),
  caseStyle: z.enum(FILENAME_CASE_STYLES).default("as_is"),
  aiInstruction: z.string().trim().max(500).default(""),
  summary: z.string().trim().max(300).default(""),
});

export const DEFAULT_FILENAME_RULE: FilenameRuleConfig = {
  mode: "default",
  prompt: "",
  template: "",
  caseStyle: "as_is",
  aiInstruction: "",
  summary: "",
};

export interface FilenameTemplateTokenInfo {
  token: string;
  label: string;
  example: string;
}

export const FILENAME_TEMPLATE_TOKENS: readonly FilenameTemplateTokenInfo[] = [
  { token: "{ID}", label: "Zaporedni ID", example: "70001" },
  { token: "{VRSTA_DOK}", label: "Vrsta dokumenta", example: "P_RAČUN" },
  { token: "{ST_FAKTURE}", label: "Št. fakture", example: "412-3" },
  { token: "{ST_INTERNE}", label: "Št. interne fakture", example: "IR-2026-089" },
  { token: "{ST_DOBAVITELJA}", label: "Št. dobaviteljeve fakture", example: "412-3" },
  { token: "{NASLOVNIK}", label: "Naslovnik / pošiljatelj", example: "GEO-MERITVE D.O.O." },
  { token: "{OPIS}", label: "Vrsta storitve / opis", example: "GEODETSKI NAČRT" },
  { token: "{ZNESEK}", label: "Bruto znesek", example: "793" },
  { token: "{ZNESEK_EUR}", label: "Bruto znesek + valuta", example: "793 EUR" },
  { token: "{VALUTA}", label: "Valuta (EUR / USD)", example: "EUR" },
  { token: "{NETO}", label: "Neto znesek", example: "650" },
  { token: "{DDV}", label: "Znesek DDV", example: "143" },
  { token: "{PODJETJE}", label: "Podjetje", example: "INPRO GROUP D.O.O." },
  { token: "{SIFRA}", label: "Šifra podjetja", example: "2" },
  { token: "{DATUM}", label: "Datum prejema", example: "12.11.2026" },
  { token: "{DATUM_DOKUMENTA}", label: "Datum dokumenta / izdaje", example: "10.11.2026" },
  { token: "{DATUM_A}", label: "Datum (ISO)", example: "2026-11-12" },
  { token: "{MESEC}", label: "Mesec obračuna", example: "1.11.2026" },
  { token: "{PLACANO}", label: "Plačano", example: "plačano" },
  { token: "{ZALOZENA}", label: "Založena sredstva", example: "založena sredstva" },
] as const;

export interface FilenameRenderOptions {
  customTemplate?: string | null;
  caseStyle?: FilenameCaseStyle;
}

export function getActiveFilenameOptions(
  rule?: FilenameRuleConfig | null
): FilenameRenderOptions | undefined {
  if (!rule || rule.mode !== "custom") return undefined;
  const trimmed = rule.template.trim();
  if (!trimmed) return undefined;
  return {
    customTemplate: trimmed,
    caseStyle: rule.caseStyle,
  };
}

function normalizeOutputExtension(ext?: string | null): string {
  if (!ext) return ".pdf";
  const trimmed = ext.trim().toLowerCase();
  if (!trimmed) return ".pdf";
  const withDot = trimmed.startsWith(".") ? trimmed : `.${trimmed}`;
  return /^\.[a-z0-9]{1,12}$/.test(withDot) ? withDot : ".pdf";
}

/**
 * Sestavi varno ime datoteke iz ročnega vnosa.
 * Odstrani pot, nedovoljene znake in ohrani izvirno končnico dokumenta.
 * Prazen ali neveljaven vnos vrne prazen niz, da se uporabi samodejno ime.
 */
export function resolveCustomDocumentFilename(
  customName: string | null | undefined,
  fileExtension?: string | null
): string {
  const raw = (customName ?? "").trim();
  if (!raw) return "";

  const outputExt = normalizeOutputExtension(fileExtension);
  let stem = raw.replace(/^.*[\\/]/, "");
  if (stem.toLowerCase().endsWith(outputExt)) {
    stem = stem.slice(0, -outputExt.length);
  } else {
    stem = stem.replace(/\.[a-z0-9]{1,12}$/i, "");
  }
  stem = sanitizeFilenameSegment(stem).replace(/^[.\-\s]+|[.\s]+$/g, "");
  if (!stem) return "";
  return `${stem}${outputExt}`;
}

/**
 * Deterministično sestavi ime datoteke po strogem pravilu podjetja INPRO GROUP
 * ali po izbirni predlogi po meri, kadar je ta aktivna:
 * - Izhodni (I_RAČUN, DOPIS): ..._izdano dne {datumDokumenta || datumPrejema}.{ext}
 * - Vhodni (P_RAČUN, POŠTA): ..._prejeto dne {datumPrejema}.{ext}
 */
export function generateDocumentFilename(
  doc: {
    id: number;
    vrstaDokumenta: VrstaDokumenta;
    stInterneFakture?: string;
    stDobaviteljeveFakture?: string;
    naslovnik: string;
    vrstaStoritve: string;
    bruto?: number | null;
    neto?: number | null;
    ddv?: number | null;
    valuta?: ValutaDokumenta | string | null;
    podjetje: string;
    sifraPodjetja?: string;
    datumPrejema: string;
    datumDokumenta?: string;
    datumA?: string;
    mesecObracuna?: string;
    placano?: string;
    zalozenaSredstva?: string;
    imeDatotekePoMeri?: string | null;
    fileExtension?: string | null;
  },
  options?: FilenameRenderOptions
): string {
  const customFilename = resolveCustomDocumentFilename(
    doc.imeDatotekePoMeri,
    doc.fileExtension
  );
  if (customFilename) {
    return customFilename;
  }

  const outputExt = normalizeOutputExtension(doc.fileExtension);
  const idPart = sanitizeFilenameSegment(String(doc.id || ""));
  const vrstaPart = sanitizeFilenameSegment(doc.vrstaDokumenta);

  let rawInvoiceNumber = "";
  if (doc.vrstaDokumenta === "I_RAČUN") {
    rawInvoiceNumber =
      doc.stInterneFakture?.trim() || doc.stDobaviteljeveFakture?.trim() || "";
  } else if (doc.vrstaDokumenta === "P_RAČUN") {
    rawInvoiceNumber =
      doc.stDobaviteljeveFakture?.trim() || doc.stInterneFakture?.trim() || "";
  }
  const invoicePart = sanitizeFilenameSegment(rawInvoiceNumber);

  const naslovnikPart = sanitizeFilenameSegment(
    replaceUnderscoresWithSpaces(doc.naslovnik || "").toUpperCase()
  );
  const storitevPart = sanitizeFilenameSegment(
    replaceUnderscoresWithSpaces(doc.vrstaStoritve || "").toUpperCase()
  );

  const currencyCode = normalizeCurrencyCode(doc.valuta);
  const amountPart = formatAmountForFilename(doc.bruto);
  const amountWithCurrency = `${amountPart} ${currencyCode}`;

  const podjetjePart = sanitizeFilenameSegment(doc.podjetje || "");
  const datumPart = sanitizeFilenameSegment(doc.datumPrejema || "");
  const datumDokumentaPart = sanitizeFilenameSegment(doc.datumDokumenta || "");

  const customTemplate = options?.customTemplate?.trim();
  if (!customTemplate) {
    const outgoing = isOutgoingDocumentType(doc.vrstaDokumenta);
    const dateLabel = outgoing ? "izdano dne" : "prejeto dne";
    const resolvedDatePart = outgoing
      ? datumDokumentaPart || datumPart
      : datumPart;
    const baseName = `${idPart}_${vrstaPart}_${invoicePart}_${naslovnikPart}_${storitevPart}_${amountWithCurrency}_${podjetjePart}_${dateLabel} ${resolvedDatePart}`;
    return `${baseName}${outputExt}`;
  }

  const templateWithoutExt = customTemplate.replace(/\.pdf$/i, "");
  const netoPart = formatAmountForFilename(doc.neto);
  const ddvPart = formatAmountForFilename(doc.ddv);
  const datumAPart = sanitizeFilenameSegment(
    doc.datumA?.trim() || computeDatumA(doc.datumPrejema || "")
  );
  const mesecPart = sanitizeFilenameSegment(
    doc.mesecObracuna?.trim() || computeMesecObracuna(doc.datumPrejema || "")
  );
  const sifraPart = sanitizeFilenameSegment(doc.sifraPodjetja || "");
  const stInternePart = sanitizeFilenameSegment(doc.stInterneFakture || "");
  const stDobaviteljaPart = sanitizeFilenameSegment(
    doc.stDobaviteljeveFakture || ""
  );
  const placanoPart = sanitizeFilenameSegment(doc.placano || "");
  const zalozenaPart = sanitizeFilenameSegment(doc.zalozenaSredstva || "");
  const znesekWithCurrencyPart = amountPart
    ? `${amountPart} ${currencyCode}`
    : "";

  const tokenMap: Record<string, string> = {
    ID: idPart,
    VRSTA_DOK: vrstaPart,
    ST_FAKTURE: invoicePart,
    ST_INTERNE: stInternePart,
    ST_DOBAVITELJA: stDobaviteljaPart,
    NASLOVNIK: naslovnikPart,
    OPIS: storitevPart,
    VRSTA_STORITVE: storitevPart,
    STORITEV: storitevPart,
    ZADEVA: storitevPart,
    ZNESEK: amountPart,
    BRUTO: amountPart,
    ZNESEK_EUR: znesekWithCurrencyPart,
    ZNESEK_VALUTA: znesekWithCurrencyPart,
    VALUTA: currencyCode,
    NETO: netoPart,
    DDV: ddvPart,
    PODJETJE: podjetjePart,
    SIFRA: sifraPart,
    SIFRA_PODJETJA: sifraPart,
    DATUM: datumPart,
    DATUM_PREJEMA: datumPart,
    DATUM_DOKUMENTA: datumDokumentaPart,
    DATUM_IZDAJE: datumDokumentaPart,
    DATUM_A: datumAPart,
    DATUM_ISO: datumAPart,
    MESEC: mesecPart,
    MESEC_OBRACUNA: mesecPart,
    PLACANO: placanoPart,
    ZALOZENA: zalozenaPart,
  };

  const rendered = templateWithoutExt.replace(
    /\{([A-Za-z0-9_ČŠŽčšž]+)\}/g,
    (fullMatch, rawKey: string) => {
      const normalizedKey = rawKey
        .toUpperCase()
        .replace(/Č/g, "C")
        .replace(/Š/g, "S")
        .replace(/Ž/g, "Z");
      if (rawKey.toUpperCase() in tokenMap) {
        return tokenMap[rawKey.toUpperCase()] ?? "";
      }
      if (normalizedKey in tokenMap) {
        return tokenMap[normalizedKey] ?? "";
      }
      return fullMatch;
    }
  );

  let stem = sanitizeFilenameSegment(rendered).replace(/^[.\-\s]+|[.\s]+$/g, "");
  if (options?.caseStyle === "lower") {
    stem = stem.toLowerCase();
  } else if (options?.caseStyle === "upper") {
    stem = stem.toUpperCase();
  }

  if (!stem) {
    stem = `dokument_${idPart || "neimenovan"}`;
  }

  return `${stem}${outputExt}`;
}

export const UNCERTAIN_FIELD_NAMES = [
  "datumPrejema",
  "datumDokumenta",
  "vrstaDokumenta",
  "podjetje",
  "sifraPodjetja",
  "stInterneFakture",
  "stDobaviteljeveFakture",
  "naslovnik",
  "vrstaStoritve",
  "neto",
  "ddv",
  "bruto",
  "valuta",
  "placano",
  "zalozenaSredstva",
] as const;

export type UncertainFieldName = (typeof UNCERTAIN_FIELD_NAMES)[number];

/**
 * Tolerantna Zod shema za validacijo surovega AI odgovora pred pretvorbo v obrazec.
 */
export const AiRawExtractionSchema = z.object({
  datumPrejema: z.string().max(200).nullable().optional(),
  datumDokumenta: z.string().max(200).nullable().optional(),
  vrstaDokumenta: z.enum(VRSTE_DOKUMENTOV).nullable().optional(),
  podjetje: z.string().max(200).nullable().optional(),
  stInterneFakture: z.string().max(200).nullable().optional(),
  stDobaviteljeveFakture: z.string().max(200).nullable().optional(),
  naslovnik: z.string().max(200).nullable().optional(),
  vrstaStoritve: z.string().max(200).nullable().optional(),
  neto: z.number().finite().nullable().optional(),
  ddv: z.number().finite().nullable().optional(),
  bruto: z.number().finite().nullable().optional(),
  valuta: z.string().max(32).nullable().optional(),
  placano: z.enum(PLACANO_VALUES).nullable().optional(),
  zalozenaSredstva: z.enum(ZALOZENA_VALUES).nullable().optional(),
  hasHandwriting: z.boolean().nullable().optional(),
  handwritingNote: z.string().trim().max(400).nullable().optional(),
  uncertainFields: z.array(z.string().max(60)).max(20).nullable().optional(),
});

export type AiRawExtraction = z.infer<typeof AiRawExtractionSchema>;

export const ExportExcelRequestSchema = z.object({
  documents: z
    .array(DocumentMetadataSchema)
    .min(1, "Za izvoz v Excel izberite vsaj en potrjen dokument.")
    .max(500, "Največje število dokumentov na en izvoz je 500."),
  filenameTemplate: z.string().trim().max(240).optional(),
  filenameCaseStyle: z.enum(FILENAME_CASE_STYLES).optional(),
});

export const ExportZipManifestItemSchema = z.object({
  fileKey: z.string().min(1),
  document: DocumentMetadataSchema,
});

export const ExportZipManifestSchema = z
  .array(ExportZipManifestItemSchema)
  .min(1, "Za izvoz v ZIP arhiv izberite vsaj en dokument.")
  .max(500, "Največje število dokumentov na en izvoz je 500.");

/**
 * Tolerantnejša shema za prenos vseh pregledanih datotek z Delovne mize v ZIP arhivu
 * (omogoča prenos tudi dokumentov, ki še nimajo izpolnjenih vseh obveznih polj).
 */
export const ExportZipDraftDocumentSchema = z.object({
  id: z.coerce
    .number({ invalid_type_error: "ID mora biti celo število." })
    .int("ID mora biti celo število.")
    .min(1, "ID mora biti pozitiven."),
  datumA: z.string().trim().default(""),
  datumPrejema: z.string().trim().default(""),
  datumDokumenta: z.string().trim().default(""),
  mesecObracuna: z.string().trim().default(""),
  vrstaDokumenta: z.enum(VRSTE_DOKUMENTOV).default("POŠTA"),
  podjetje: z.string().trim().max(120).default("INPRO GROUP D.O.O."),
  sifraPodjetja: z.string().trim().max(64).default(MAIN_COMPANY_CODE),
  stInterneFakture: z.string().trim().max(80).default(""),
  stDobaviteljeveFakture: z.string().trim().max(80).default(""),
  naslovnik: z
    .string()
    .trim()
    .max(160)
    .default("")
    .transform((v) => v.toUpperCase()),
  vrstaStoritve: z
    .string()
    .trim()
    .max(240)
    .default("")
    .transform((v) => v.toUpperCase()),
  neto: z.number().finite().min(0).nullable().default(null),
  ddv: z.number().finite().min(0).nullable().default(null),
  bruto: z.number().finite().min(0).nullable().default(null),
  valuta: CurrencyFieldSchema.default(DEFAULT_VALUTA),
  placano: z.enum(PLACANO_VALUES).default(""),
  zalozenaSredstva: z.enum(ZALOZENA_VALUES).default(""),
  vkljuciVTerminskiPlan: z.boolean().default(false),
  imeDatotekePoMeri: z.string().trim().max(180).optional(),
  fileExtension: z.string().trim().max(16).nullable().optional(),
});

/**
 * Izbere izključno dokumente, ki jih je uporabnik ročno obkljukal za Terminski plan.
 */
export function selectDocumentsForTerminskiPlan<T>(
  items: readonly T[],
  getMeta: (item: T) => { vkljuciVTerminskiPlan?: boolean }
): T[] {
  return items.filter((item) => Boolean(getMeta(item).vkljuciVTerminskiPlan));
}

export const ExportZipDraftManifestItemSchema = z.object({
  fileKey: z.string().min(1),
  document: ExportZipDraftDocumentSchema,
});

export const ExportZipDraftManifestSchema = z
  .array(ExportZipDraftManifestItemSchema)
  .min(1, "Za izvoz v ZIP arhiv izberite vsaj en dokument.")
  .max(500, "Največje število dokumentov na en izvoz je 500.");

export const ExportZipJsonRequestSchema = z.object({
  documentIds: z
    .array(z.string().trim().min(1))
    .min(1, "Za izvoz v ZIP arhiv izberite vsaj en dokument.")
    .max(500, "Največje število dokumentov na en izvoz je 500.")
    .optional(),
  batchDate: z.string().trim().optional(),
  filenameTemplate: z.string().trim().max(240).optional(),
  filenameCaseStyle: z.enum(FILENAME_CASE_STYLES).optional(),
});
