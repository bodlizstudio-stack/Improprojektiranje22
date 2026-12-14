import {
  DEFAULT_COMPANIES,
  extractEmailFromHeader,
  isEmailDocumentContext,
  isInproEmailSender,
  isValidSlovenianDate,
  type AiRawExtraction,
  type CompanyOption,
  type VrstaDokumenta,
} from "@/lib/schemas/document";
import { normalizeRawExtractionToResult } from "./normalize";
import type { AiAdapterInput, ExtractionResult } from "./types";

function parseSlovenianNumber(raw: string): number | null {
  let cleaned = raw.replace(/\s+/g, "").replace(/EUR|€/gi, "").trim();
  if (!cleaned) return null;

  // Če vsebuje tako piko kot vejico (npr. 1.234,56 -> 1234.56)
  if (cleaned.includes(".") && cleaned.includes(",")) {
    cleaned = cleaned.replace(/\./g, "").replace(",", ".");
  } else if (cleaned.includes(",")) {
    cleaned = cleaned.replace(",", ".");
  }

  const num = Number(cleaned);
  return Number.isFinite(num) ? Math.round(num * 100) / 100 : null;
}

function extractSlovenianDate(text: string): string | null {
  const labeledMatch =
    /(?:Datum\s+(?:prejema|izdaje|dokumenta|računa)|Prejeto\s+dne|Datum)\s*:?\s*(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/i.exec(
      text
    );
  if (labeledMatch) {
    const candidate = `${labeledMatch[1]!.padStart(2, "0")}.${labeledMatch[2]!.padStart(2, "0")}.${labeledMatch[3]!}`;
    if (isValidSlovenianDate(candidate)) return candidate;
  }

  const allDates = text.matchAll(/\b(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})\b/g);
  for (const m of allDates) {
    const candidate = `${m[1]!.padStart(2, "0")}.${m[2]!.padStart(2, "0")}.${m[3]!}`;
    if (isValidSlovenianDate(candidate)) return candidate;
  }
  return null;
}

function detectCompanyFromText(
  text: string,
  companies: CompanyOption[]
): CompanyOption | null {
  const pool = companies.length > 0 ? companies : DEFAULT_COMPANIES;
  const upper = text.toUpperCase();

  let bestMatch: CompanyOption | null = null;
  let bestLength = 0;

  for (const company of pool) {
    for (const candidate of [company.name, ...company.aliases]) {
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

function detectDocumentType(
  text: string,
  fileName: string,
  matchedCompany: CompanyOption | null
): VrstaDokumenta {
  if (isEmailDocumentContext(fileName, text)) {
    const fromHeader = extractEmailFromHeader(text);
    if (fromHeader) {
      return isInproEmailSender(fromHeader) ? "DOPIS" : "POŠTA";
    }
    return "POŠTA";
  }

  const combined = `${fileName}\n${text}`.toUpperCase();

  const isIssuedExplicit =
    /IZDANI\s+RAČUN|IZDANI\s+RACUN|I_RAČUN|INTERNA\s+FAKTURA|ŠT\.\s*INTERNE/i.test(
      combined
    );
  const isReceivedExplicit =
    /PREJETI\s+RAČUN|PREJETI\s+RACUN|P_RAČUN|DOBAVITELJ/i.test(combined);
  const hasInvoiceWords =
    /\b(RAČUN|RACUN|FAKTURA|DDV|OSNOVA|ZA\s+PLAČILO|SKUPAJ\s+EUR)\b/i.test(
      combined
    );

  if (isIssuedExplicit) return "I_RAČUN";
  if (isReceivedExplicit) return "P_RAČUN";

  if (hasInvoiceWords) {
    if (matchedCompany) {
      const firstLines = text.slice(0, 320).toUpperCase();
      const companyTerms = [
        matchedCompany.name.toUpperCase(),
        ...matchedCompany.aliases.map((a) => a.toUpperCase()),
      ];
      const companyInHeader = companyTerms.some(
        (term) =>
          firstLines.includes(`IZDAJATELJ: ${term}`) ||
          firstLines.startsWith(term)
      );
      if (companyInHeader && !/PREJEMNIK\s*:/i.test(firstLines.split("\n")[0] ?? "")) {
        return "I_RAČUN";
      }
    }
    return "P_RAČUN";
  }

  if (/\b(DOPIS|VLOGA|DOPOLNITEV|ODLOČBA|POZIV|OBČINA|OBCINA|UPRAVNA\s+ENOTA)\b/i.test(combined)) {
    return "DOPIS";
  }

  return "POŠTA";
}

function extractAmountByLabels(text: string, patterns: RegExp[]): number | null {
  for (const pattern of patterns) {
    const match = pattern.exec(text);
    if (match?.[1]) {
      const parsed = parseSlovenianNumber(match[1]);
      if (parsed !== null) return parsed;
    }
  }
  return null;
}

function cleanLineValue(raw: string): string {
  return raw.replace(/\s+/g, " ").trim();
}

const STOP_BEFORE_NEXT_FIELD =
  "(?=\\s+(?:Prejemnik|Kupec|Naročnik|Stranka|Dobavitelj|Pošiljatelj|Izdajatelj|Datum|Račun\\s+št|Št\\.|Zadeva|Predmet|Opis\\s+storitve|Osnova|Neto|DDV|Skupaj|Za\\s+plačilo|Status|Oddelek)\\b|\\r|\\n|$)";

function extractSenderOrRecipient(
  text: string,
  vrsta: VrstaDokumenta,
  matchedCompany: CompanyOption | null
): string {
  const senderRe = new RegExp(
    `(?:Pošiljatelj|Dobavitelj|Izdajatelj)\\s*:\\s*(.+?)${STOP_BEFORE_NEXT_FIELD}`,
    "i"
  );
  const recipientRe = new RegExp(
    `(?:Prejemnik|Kupec|Naročnik|Stranka)\\s*:\\s*(.+?)${STOP_BEFORE_NEXT_FIELD}`,
    "i"
  );

  const isOurCompany = (val: string) =>
    Boolean(
      matchedCompany &&
        (val.toUpperCase().includes(matchedCompany.name.toUpperCase()) ||
          matchedCompany.aliases.some((a) =>
            val.toUpperCase().includes(a.toUpperCase())
          ))
    );

  const senderMatch = senderRe.exec(text);
  const recipientMatch = recipientRe.exec(text);

  if (senderMatch?.[1]) {
    const senderVal = cleanLineValue(senderMatch[1]);
    if (!isOurCompany(senderVal)) {
      return senderVal.toUpperCase();
    }
  }

  if (recipientMatch?.[1]) {
    const recipientVal = cleanLineValue(recipientMatch[1]);
    if (!isOurCompany(recipientVal)) {
      return recipientVal.toUpperCase();
    }
  }

  if (vrsta === "DOPIS" || vrsta === "POŠTA") {
    const municipality =
      /\b((?:MESTNA\s+)?OBČINA\s+[A-ZČŠŽa-zčšž\-\s]{2,40}|UPRAVNA\s+ENOTA\s+[A-ZČŠŽa-zčšž\-\s]{2,40})/i.exec(
        text
      );
    if (municipality?.[1]) return cleanLineValue(municipality[1]).toUpperCase();
  }

  const companyMatch =
    /\b([A-ZČŠŽ0-9][A-ZČŠŽa-zčšž0-9\s\.\-&]{2,60}\s+(?:D\.O\.O\.|D\.D\.|S\.P\.))/i.exec(
      text
    );
  if (companyMatch?.[1]) {
    const candidate = cleanLineValue(companyMatch[1]).toUpperCase();
    if (!isOurCompany(candidate)) return candidate;
  }

  return "";
}

function extractSubject(text: string): string {
  const subjectRe = new RegExp(
    `(?:Zadeva|Predmet|Opis\\s+storitve|Storitev|Namen)\\s*:\\s*(.+?)${STOP_BEFORE_NEXT_FIELD}`,
    "i"
  );
  const match = subjectRe.exec(text);
  if (match?.[1]) {
    return cleanLineValue(match[1]).toUpperCase();
  }
  return "";
}

function extractInvoiceNumber(text: string, vrsta: VrstaDokumenta): string {
  if (vrsta !== "P_RAČUN" && vrsta !== "I_RAČUN") return "";
  const patterns = [
    /(?:Št\.\s*interne\s*fakture|Interna\s*št\.|Št\.\s*računa|Št\.\s*fakture|Račun\s*št\.|Faktura\s*št\.)\s*:?\s*([A-Z0-9\-\/\.]{2,40})/i,
    /(?:Številka\s+računa|Številka\s+dokumenta)\s*:?\s*([A-Z0-9\-\/\.]{2,40})/i,
  ];
  for (const pattern of patterns) {
    const m = pattern.exec(text);
    if (m?.[1]) return m[1].trim();
  }
  return "";
}

export function extractWithMockAdapter({
  text,
  fileName,
  companies,
}: AiAdapterInput): ExtractionResult {
  const trimmedText = text.trim();
  const textExtracted = trimmedText.length >= 15;

  const matchedCompany = detectCompanyFromText(trimmedText, companies);
  const isDxfFile = fileName.toLowerCase().endsWith(".dxf");
  const vrstaDokumenta = isDxfFile
    ? "POŠTA"
    : detectDocumentType(trimmedText, fileName, matchedCompany);
  const datumPrejema = extractSlovenianDate(trimmedText);
  const invoiceNumber = extractInvoiceNumber(trimmedText, vrstaDokumenta);

  const neto = extractAmountByLabels(trimmedText, [
    /(?:Osnova(?:\s+za\s+DDV)?|Neto(?:\s+znesek)?|Skupaj\s+brez\s+DDV)\s*:\s*([\d\.\s]+,\d{1,2}|\d+(?:\.\d{1,2})?)\s*(?:EUR|€)?/i,
  ]);
  const ddv = extractAmountByLabels(trimmedText, [
    /(?<!za\s)(?:Znesek\s+DDV|DDV(?:\s*\d+\s*%)?)\s*:\s*([\d\.\s]+,\d{1,2}|\d+(?:\.\d{1,2})?)\s*(?:EUR|€)?/i,
  ]);
  const bruto = extractAmountByLabels(trimmedText, [
    /(?:Skupaj\s+za\s+plačilo|Za\s+plačilo|Bruto(?:\s+znesek)?|Skupaj\s+z\s+DDV|Končni\s+znesek)\s*:\s*([\d\.\s]+,\d{1,2}|\d+(?:\.\d{1,2})?)\s*(?:EUR|€)?/i,
  ]);

  const naslovnik = extractSenderOrRecipient(
    trimmedText,
    vrstaDokumenta,
    matchedCompany
  );
  let vrstaStoritve = extractSubject(trimmedText);
  if (isDxfFile && !vrstaStoritve) {
    vrstaStoritve = /TOPOGRAFIJ|PARCEL|GEODET|ZK_TOCKE|MEJA/i.test(trimmedText)
      ? "GEODETSKI POSNETEK"
      : "TEHNIČNI NAČRT";
  }

  const isPaid = /\b(PLAČANO|PORAVNANO|PLAČILO\s+IZVEDENO)\b/i.test(trimmedText);
  const isAdvanced = /\bZALOŽENA\s+SREDSTVA\b/i.test(trimmedText);

  const raw: AiRawExtraction = {
    datumPrejema,
    vrstaDokumenta,
    podjetje: matchedCompany?.name ?? null,
    stInterneFakture: vrstaDokumenta === "I_RAČUN" ? invoiceNumber : null,
    stDobaviteljeveFakture: vrstaDokumenta === "P_RAČUN" ? invoiceNumber : null,
    naslovnik: naslovnik || null,
    vrstaStoritve: vrstaStoritve || null,
    neto,
    ddv,
    bruto,
    placano: isPaid ? "plačano" : "",
    zalozenaSredstva: isAdvanced ? "založena sredstva" : "",
  };

  return normalizeRawExtractionToResult(
    raw,
    companies,
    "mock",
    "Testni način (lokalna pravila)",
    textExtracted,
    { fileName, sourceText: text }
  );
}
