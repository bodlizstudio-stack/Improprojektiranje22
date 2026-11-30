/**
 * Generator veljavnih PDF dokumentov v pomnilniku za takojšnje testiranje delovne mize.
 * Vsak PDF ima veljavno glavo %PDF-1.4, kodiranje z podporo za šumnike ter čisto vektorsko besedilo.
 */

const CHAR_BYTE_MAP: Record<string, number> = {
  Č: 0xc8,
  č: 0xe8,
  Š: 0x8a,
  š: 0x9a,
  Ž: 0x8e,
  ž: 0x9e,
  Ć: 0xc6,
  ć: 0xe6,
  Đ: 0xd0,
  đ: 0xf0,
  "€": 0x80,
};

function encodePdfStringBytes(text: string): number[] {
  const bytes: number[] = [];
  for (const ch of text) {
    if (ch in CHAR_BYTE_MAP) {
      bytes.push(CHAR_BYTE_MAP[ch]!);
    } else {
      const code = ch.charCodeAt(0);
      if (code >= 32 && code <= 126) {
        if (ch === "(" || ch === ")" || ch === "\\") {
          bytes.push(0x5c);
        }
        bytes.push(code);
      } else {
        bytes.push(0x20);
      }
    }
  }
  return bytes;
}

function buildTextPdfBytes(title: string, lines: string[]): Uint8Array {
  const contentParts: number[] = [];
  const pushAscii = (str: string) => {
    for (let i = 0; i < str.length; i++) {
      contentParts.push(str.charCodeAt(i));
    }
  };

  pushAscii("BT\n/F1 15 Tf\n48 780 Td\n(");
  contentParts.push(...encodePdfStringBytes(title));
  pushAscii(") Tj\n/F1 10.5 Tf\n0 -28 Td\n");

  lines.forEach((line, index) => {
    if (index > 0) {
      pushAscii("0 -17 Td\n");
    }
    pushAscii("(");
    contentParts.push(...encodePdfStringBytes(line));
    pushAscii(") Tj\n");
  });
  pushAscii("ET\n");

  const streamBytes = new Uint8Array(contentParts);

  const objects: Uint8Array[] = [];
  const enc = new TextEncoder();

  objects.push(enc.encode("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"));
  objects.push(enc.encode("2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n"));
  objects.push(
    enc.encode(
      "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n"
    )
  );
  objects.push(
    enc.encode(
      "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [128 /Euro 138 /Scaron 142 /Zcaron 154 /scaron 158 /zcaron 200 /Ccaron 232 /ccaron] >> >>\nendobj\n"
    )
  );

  const streamHeader = enc.encode(
    `5 0 obj\n<< /Length ${streamBytes.length} >>\nstream\n`
  );
  const streamFooter = enc.encode("\nendstream\nendobj\n");
  const obj5 = new Uint8Array(
    streamHeader.length + streamBytes.length + streamFooter.length
  );
  obj5.set(streamHeader, 0);
  obj5.set(streamBytes, streamHeader.length);
  obj5.set(streamFooter, streamHeader.length + streamBytes.length);
  objects.push(obj5);

  const header = enc.encode("%PDF-1.4\n");
  const chunks: Uint8Array[] = [header];
  const offsets: number[] = [0];
  let currentOffset = header.length;

  for (const obj of objects) {
    offsets.push(currentOffset);
    chunks.push(obj);
    currentOffset += obj.length;
  }

  const xrefStart = currentOffset;
  let xref = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i++) {
    xref += `${String(offsets[i]!).padStart(10, "0")} 00000 n \n`;
  }
  xref += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  chunks.push(enc.encode(xref));

  const totalLen = chunks.reduce((acc, c) => acc + c.length, 0);
  const pdf = new Uint8Array(totalLen);
  let pos = 0;
  for (const c of chunks) {
    pdf.set(c, pos);
    pos += c.length;
  }
  return pdf;
}

export function createDemoPdfFiles(): File[] {
  const sample1Bytes = buildTextPdfBytes("PREJETI RAČUN - GEO-MERITVE D.O.O.", [
    "Dobavitelj: GEO-MERITVE GEODETSKE STORITVE D.O.O.",
    "Prejemnik: PROJEKTIVA 26 D.O.O., Cesta v Gorice 12, Ljubljana",
    "Datum prejema: 12.11.2026",
    "Račun št.: 412/3",
    "Zadeva: Geodetski načrt in zakoličba objekta, parcela 1245/2",
    "Osnova za DDV: 650,00 EUR",
    "DDV 22%: 143,00 EUR",
    "Skupaj za plačilo: 793,00 EUR",
    "Status: Plačano po predračunu",
  ]);

  const sample2Bytes = buildTextPdfBytes("URADNI DOPIS - OBČINA LJUBLJANA", [
    "Pošiljatelj: MESTNA OBČINA LJUBLJANA",
    "Prejemnik: PROJEKTIVA STUDIO 26",
    "Datum prejema: 14.11.2026",
    "Zadeva: Dopolnitev vloge za odmero komunalnega prispevka, Tomaž Zupan",
    "Oddelek za urejanje prostora prosi za dopolnitev projektne dokumentacije",
    "v roku 15 dni od prejema tega dopisa.",
  ]);

  const sample3Bytes = buildTextPdfBytes("IZDANI RAČUN - INPRO GROUP D.O.O.", [
    "Izdajatelj: INPRO GROUP D.O.O.",
    "Naročnik: GRADNJE KOPER D.O.O.",
    "Datum prejema: 18.11.2026",
    "Št. interne fakture: IR-2026-089",
    "Zadeva: Izdelava PZI dokumentacije za poslovni objekt",
    "Osnova: 1000,00 EUR",
    "DDV 22%: 220,00 EUR",
    "Skupaj za plačilo: 1250,00 EUR",
  ]);

  const toArrayBuffer = (u8: Uint8Array): ArrayBuffer =>
    u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;

  return [
    new File([toArrayBuffer(sample1Bytes)], "racun_geomeritve_412-3.pdf", {
      type: "application/pdf",
    }),
    new File([toArrayBuffer(sample2Bytes)], "dopis_obcina_ljubljana.pdf", {
      type: "application/pdf",
    }),
    new File([toArrayBuffer(sample3Bytes)], "izdani_racun_IR-2026-089.pdf", {
      type: "application/pdf",
    }),
  ];
}
