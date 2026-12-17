import { z } from "zod";
import {
  FILENAME_CASE_STYLES,
  FILENAME_TEMPLATE_TOKENS,
  type FilenameCaseStyle,
} from "@/lib/schemas/document";
import { generateGeminiJson } from "./gemini-adapter";
import { getAiRuntimeInfo } from "./index";
import type { AiProviderMode, AllowedGeminiModel } from "./types";

export const ParsedNamingRuleSchema = z.object({
  template: z.string().trim().min(1).max(240),
  caseStyle: z.enum(FILENAME_CASE_STYLES).default("as_is"),
  aiInstruction: z.string().trim().max(500).default(""),
  summary: z.string().trim().max(300).default(""),
});

export interface ParsedNamingRuleResult {
  template: string;
  caseStyle: FilenameCaseStyle;
  aiInstruction: string;
  summary: string;
  provider: AiProviderMode;
  providerLabel: string;
  warning?: string;
}

function normalizeAscii(input: string): string {
  return input
    .toLowerCase()
    .replace(/č/g, "c")
    .replace(/š/g, "s")
    .replace(/ž/g, "z");
}

const KNOWN_TOKEN_SET = new Set(
  FILENAME_TEMPLATE_TOKENS.map((t) => t.token.slice(1, -1).toUpperCase())
);

const TOKEN_ALIASES: Record<string, string> = {
  VRSTA: "{VRSTA_DOK}",
  VRSTA_DOKUMENTA: "{VRSTA_DOK}",
  TIP: "{VRSTA_DOK}",
  FAKTURA: "{ST_FAKTURE}",
  ST_FAKTURA: "{ST_FAKTURE}",
  RACUN: "{ST_FAKTURE}",
  INTERNA: "{ST_INTERNE}",
  DOBAVITELJEVA: "{ST_DOBAVITELJA}",
  STRANKA: "{NASLOVNIK}",
  DOBAVITELJ: "{NASLOVNIK}",
  POSILJATELJ: "{NASLOVNIK}",
  PREJEMNIK: "{NASLOVNIK}",
  VRSTA_STORITVE: "{OPIS}",
  STORITEV: "{OPIS}",
  ZADEVA: "{OPIS}",
  VSEBINA: "{OPIS}",
  BRUTO: "{ZNESEK}",
  CENA: "{ZNESEK}",
  VSOTA: "{ZNESEK}",
  ZNESK: "{ZNESEK}",
  BRUTO_EUR: "{ZNESEK_EUR}",
  ZNESEK_VALUTA: "{ZNESEK_EUR}",
  BRUTO_VALUTA: "{ZNESEK_EUR}",
  ZNESEK_USD: "{ZNESEK_EUR}",
  CURRENCY: "{VALUTA}",
  FIRMA: "{PODJETJE}",
  NASE_PODJETJE: "{PODJETJE}",
  SIFR: "{SIFRA}",
  SIFRA_PODJETJA: "{SIFRA}",
  KODA: "{SIFRA}",
  DATUM_PREJEMA: "{DATUM}",
  DATUMA: "{DATUM}",
  DATUM_ISO: "{DATUM_A}",
  MESEC_OBRACUNA: "{MESEC}",
  PLACILO: "{PLACANO}",
  ZALOZENA_SREDSTVA: "{ZALOZENA}",
};

function mapSegmentToTokenOrLiteral(rawSegment: string): string {
  const trimmed = rawSegment.trim();
  if (!trimmed) return "";

  const braceMatch = /^\{([A-Za-z0-9_ČŠŽčšž]+)\}$/.exec(trimmed);
  if (braceMatch?.[1]) {
    const upper = normalizeAscii(braceMatch[1]).toUpperCase();
    if (KNOWN_TOKEN_SET.has(upper)) return `{${upper}}`;
    if (upper in TOKEN_ALIASES) return TOKEN_ALIASES[upper]!;
    return trimmed;
  }

  const key = normalizeAscii(trimmed).replace(/[^a-z0-9_]/g, "");
  if (!key) return "";

  const upperKey = key.toUpperCase();
  if (KNOWN_TOKEN_SET.has(upperKey)) return `{${upperKey}}`;
  if (upperKey in TOKEN_ALIASES) return TOKEN_ALIASES[upperKey]!;

  // Delne/tipkarske oblike pogostih slovenskih besed
  if (key.startsWith("sifr")) return "{SIFRA}";
  if (key.startsWith("opis") || key.startsWith("storit") || key.startsWith("zadev")) {
    return "{OPIS}";
  }
  if (key.startsWith("naslov") || key.startsWith("strank") || key.startsWith("dobavitel")) {
    return "{NASLOVNIK}";
  }
  if (key.startsWith("podjet")) return "{PODJETJE}";
  if (key.startsWith("znes")) return "{ZNESEK}";
  if (key.startsWith("valut")) return "{VALUTA}";
  if (key.startsWith("datum")) return "{DATUM}";
  if (key.startsWith("mesec")) return "{MESEC}";
  if (key === "zaporedna" || key === "st") return "{ID}";

  return trimmed;
}

const STOP_WORDS = new Set([
  "hocem",
  "zelim",
  "bi",
  "da",
  "je",
  "se",
  "dokument",
  "dokumenti",
  "dokumentov",
  "dokumente",
  "od",
  "sedaj",
  "zdaj",
  "naprej",
  "shranjen",
  "shranjeni",
  "shranjuje",
  "shranjuj",
  "shranjeval",
  "shranjevou",
  "poimenovan",
  "poimenovani",
  "poimenuj",
  "imenuje",
  "imenuj",
  "kot",
  "naj",
  "bo",
  "bodo",
  "v",
  "obliki",
  "formatu",
  "z",
  "s",
  "malimi",
  "male",
  "velikimi",
  "velike",
  "crkami",
  "crke",
  "in",
  "tako",
  "ter",
  "pa",
  "prosim",
  "najprej",
  "potem",
  "nato",
  "pol",
  "nej",
  "use",
  "vse",
  "sam",
  "samo",
  "ga",
  "jih",
  "ta",
  "to",
  "te",
  "a",
  "ki",
]);

function detectCaseStyle(prompt: string): FilenameCaseStyle {
  const norm = normalizeAscii(prompt);
  if (/\bmal(imi|e)\s+crk(ami|e)\b|\blowercase\b/.test(norm)) {
    return "lower";
  }
  if (/\bvelik(imi|e)\s+crk(ami|e)\b|\buppercase\b/.test(norm)) {
    return "upper";
  }
  return "as_is";
}

function normalizeExistingPlaceholders(input: string): string {
  return input.replace(/\{([A-Za-z0-9_ČŠŽčšž]+)\}/g, (full, key: string) => {
    const mapped = mapSegmentToTokenOrLiteral(`{${key}}`);
    return mapped || full;
  });
}

/**
 * Deterministični slovenski razčlenjevalnik pravil poimenovanja datotek.
 * Uporabi se v načinu `mock` ali kot varnostna rezerva ob napaki AI.
 */
export function parseNamingRuleLocally(prompt: string): ParsedNamingRuleResult {
  const trimmed = prompt.trim();
  const caseStyle = detectCaseStyle(trimmed);

  // 1. Če uporabnik že navede predlogo z oklepaji {...}, npr. "naj bo test_{OPIS}_{SIFRA}"
  const explicitBracePattern =
    /(?:[A-Za-z0-9_ČŠŽčšž-]*\{[A-Za-z0-9_ČŠŽčšž]+\}[A-Za-z0-9_ČŠŽčšž{} -]*)/;
  const braceMatch = explicitBracePattern.exec(trimmed);
  if (braceMatch?.[0]) {
    const cleaned = normalizeExistingPlaceholders(braceMatch[0])
      .replace(/\.pdf$/i, "")
      .trim();
    if (cleaned) {
      return {
        template: cleaned,
        caseStyle,
        aiInstruction: "",
        summary: `Predloga po meri: ${cleaned}.pdf`,
        provider: "mock",
        providerLabel: "Lokalni razčlenjevalnik",
      };
    }
  }

  // 2. Če uporabnik napiše vzorec s podčrtajem ali vezajem, npr. "test_opis_sifra"
  const delimitedMatch =
    /([A-Za-z0-9ČŠŽčšž]+(?:_[A-Za-z0-9ČŠŽčšž]+)+)/.exec(trimmed);
  if (delimitedMatch?.[1]) {
    const parts = delimitedMatch[1]
      .replace(/\.pdf$/i, "")
      .split("_")
      .map((part) => mapSegmentToTokenOrLiteral(part))
      .filter(Boolean);

    if (parts.length > 0) {
      const template = parts.join("_");
      return {
        template,
        caseStyle,
        aiInstruction: "",
        summary: `Predloga po meri: ${template}.pdf`,
        provider: "mock",
        providerLabel: "Lokalni razčlenjevalnik",
      };
    }
  }

  // 3. Prost slovenski opis brez podčrtajev: izlušči ključne besede v vrstnem redu
  const words = trimmed
    .replace(/\.pdf/gi, "")
    .split(/[\s,;:+|/]+/)
    .map((w) => w.replace(/^["'«»„“]+|["'«»„”.,!?]+$/g, ""))
    .filter(Boolean);

  const meaningfulParts: string[] = [];
  for (const word of words) {
    const norm = normalizeAscii(word);
    if (!norm || STOP_WORDS.has(norm)) continue;
    const mapped = mapSegmentToTokenOrLiteral(word);
    if (mapped) meaningfulParts.push(mapped);
  }

  const template =
    meaningfulParts.length > 0
      ? meaningfulParts.join("_")
      : "{ID}_{VRSTA_DOK}_{NASLOVNIK}_{OPIS}";

  return {
    template,
    caseStyle,
    aiInstruction: "",
    summary: `Predloga po meri: ${template}.pdf`,
    provider: "mock",
    providerLabel: "Lokalni razčlenjevalnik",
  };
}

function buildNamingRuleSystemPrompt(): string {
  const tokenDocs = FILENAME_TEMPLATE_TOKENS.map(
    (t) => `- ${t.token} — ${t.label} (primer: ${t.example})`
  ).join("\n");

  return `Si pomočnik v aplikaciji INPRO GROUP Dokumentni center.
Uporabnik ti bo v prosti slovenščini opisal, kako želi poimenovati in shranjevati PDF dokumente od sedaj naprej.
Pretvori njegovo navodilo v veljaven JSON objekt brez markdown oznak.

Dovoljeni žetoni (placeholderji), ki se zamenjajo s podatki posameznega dokumenta:
${tokenDocs}

Vse ostalo besedilo zunaj zavitih oklepajev {...} ostane dobesedno v imenu datoteke (npr. predpona "test_" ali ločilo "_" ali "-").
Končnice ".pdf" NE dodajaj v "template" (doda se samodejno).

Polja JSON objekta:
{
  "template": "niz s predlogo brez .pdf (npr. test_{OPIS}_{SIFRA})",
  "caseStyle": "as_is | upper | lower",
  "aiInstruction": "opcijsko kratko navodilo za AI ekstrakcijo (npr. kako naj AI oblikuje opis storitve), sicer prazen niz \"\"",
  "summary": "kratek jasen slovenski povzetek pravila (1 stavek)"
}

Primeri:
1. Vhod: "hočem da je dokument od sedaj naprej shranjen test_opis_sifra"
   Izhod: {"template":"test_{OPIS}_{SIFRA}","caseStyle":"as_is","aiInstruction":"","summary":"Dokumenti se bodo shranjevali v obliki test_<opis>_<šifra podjetja>.pdf."}
2. Vhod: "naj bo id, naslovnik, znesek v eur z malimi črkami, opis naj bo zelo kratek (največ 3 besede)"
   Izhod: {"template":"{ID}_{NASLOVNIK}_{ZNESEK_EUR}","caseStyle":"lower","aiInstruction":"Polje vrstaStoritve napiši zelo jedrnato, največ 3 besede.","summary":"Ime datoteke z ID-jem, naslovnikom in zneskom z malimi črkami ter zelo kratkim opisom."}
3. Vhod: "shranjuj kot {DATUM}_{PODJETJE}_{OPIS}"
   Izhod: {"template":"{DATUM}_{PODJETJE}_{OPIS}","caseStyle":"as_is","aiInstruction":"","summary":"Ime datoteke z datumom prejema, podjetjem in opisom storitve."}`;
}

function stripJsonFences(raw: string): string {
  const trimmed = raw.trim();
  const fenced = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(trimmed);
  return fenced?.[1] ? fenced[1].trim() : trimmed;
}

export async function parseNamingRuleWithAi(
  prompt: string,
  requestedModel?: AllowedGeminiModel
): Promise<ParsedNamingRuleResult> {
  const runtime = getAiRuntimeInfo();
  const systemPrompt = buildNamingRuleSystemPrompt();

  if (runtime.mode === "gemini") {
    try {
      const { rawText, usedModel } = await generateGeminiJson({
        systemPrompt,
        userParts: [{ text: prompt }],
        model: requestedModel,
      });
      const parsed = ParsedNamingRuleSchema.parse(JSON.parse(rawText));
      const cleanTemplate = normalizeExistingPlaceholders(
        parsed.template.replace(/\.pdf$/i, "").trim()
      );
      return {
        template: cleanTemplate || "{ID}_{OPIS}_{SIFRA}",
        caseStyle: parsed.caseStyle,
        aiInstruction: parsed.aiInstruction,
        summary: parsed.summary || `Predloga po meri: ${cleanTemplate}.pdf`,
        provider: "gemini",
        providerLabel: `Gemini (${usedModel.replace(/^gemini-/, "")})`,
      };
    } catch (err) {
      const fallback = parseNamingRuleLocally(prompt);
      const reason =
        err instanceof Error && err.message ? err.message : "neznana napaka";
      return {
        ...fallback,
        warning: `Gemini ni uspel (${reason}); uporabljen je bil lokalni razčlenjevalnik.`,
      };
    }
  }

  if (runtime.mode === "openai") {
    try {
      const apiKey = process.env.OPENAI_API_KEY?.trim();
      if (!apiKey) throw new Error("OPENAI_API_KEY ni nastavljen.");
      const model = process.env.OPENAI_MODEL || "gpt-4o-mini";
      const response = await fetch("https://api.openai.com/v1/chat/completions", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          Authorization: `Bearer ${apiKey}`,
        },
        body: JSON.stringify({
          model,
          temperature: 0.1,
          response_format: { type: "json_object" },
          messages: [
            { role: "system", content: systemPrompt },
            { role: "user", content: prompt },
          ],
        }),
      });
      if (!response.ok) {
        throw new Error(`OpenAI API (${response.status})`);
      }
      const data = (await response.json()) as {
        choices?: Array<{ message?: { content?: string } }>;
      };
      const rawText = data.choices?.[0]?.message?.content;
      if (!rawText) throw new Error("Prazen odgovor OpenAI.");
      const parsed = ParsedNamingRuleSchema.parse(
        JSON.parse(stripJsonFences(rawText))
      );
      const cleanTemplate = normalizeExistingPlaceholders(
        parsed.template.replace(/\.pdf$/i, "").trim()
      );
      return {
        template: cleanTemplate || "{ID}_{OPIS}_{SIFRA}",
        caseStyle: parsed.caseStyle,
        aiInstruction: parsed.aiInstruction,
        summary: parsed.summary || `Predloga po meri: ${cleanTemplate}.pdf`,
        provider: "openai",
        providerLabel: "OpenAI",
      };
    } catch (err) {
      const fallback = parseNamingRuleLocally(prompt);
      const reason =
        err instanceof Error && err.message ? err.message : "neznana napaka";
      return {
        ...fallback,
        warning: `OpenAI ni uspel (${reason}); uporabljen je bil lokalni razčlenjevalnik.`,
      };
    }
  }

  if (runtime.mode === "ollama") {
    try {
      const baseUrl = (
        process.env.OLLAMA_BASE_URL || "http://localhost:11434"
      ).replace(/\/+$/, "");
      const model = process.env.OLLAMA_MODEL || "llama3.1:8b";
      const response = await fetch(`${baseUrl}/api/chat`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model,
          stream: false,
          format: "json",
          options: { temperature: 0.1 },
          messages: [
            { role: "system", content: systemPrompt },
            { role: "user", content: prompt },
          ],
        }),
      });
      if (!response.ok) {
        throw new Error(`Ollama (${response.status})`);
      }
      const data = (await response.json()) as {
        message?: { content?: string };
      };
      const rawText = data.message?.content;
      if (!rawText) throw new Error("Prazen odgovor Ollama.");
      const parsed = ParsedNamingRuleSchema.parse(
        JSON.parse(stripJsonFences(rawText))
      );
      const cleanTemplate = normalizeExistingPlaceholders(
        parsed.template.replace(/\.pdf$/i, "").trim()
      );
      return {
        template: cleanTemplate || "{ID}_{OPIS}_{SIFRA}",
        caseStyle: parsed.caseStyle,
        aiInstruction: parsed.aiInstruction,
        summary: parsed.summary || `Predloga po meri: ${cleanTemplate}.pdf`,
        provider: "ollama",
        providerLabel: `Ollama (${model})`,
      };
    } catch (err) {
      const fallback = parseNamingRuleLocally(prompt);
      const reason =
        err instanceof Error && err.message ? err.message : "neznana napaka";
      return {
        ...fallback,
        warning: `Ollama ni uspel (${reason}); uporabljen je bil lokalni razčlenjevalnik.`,
      };
    }
  }

  return parseNamingRuleLocally(prompt);
}
