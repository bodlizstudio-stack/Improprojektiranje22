/**
 * Pravi brskalniški E2E test za INPRO GROUP Dokumentni center.
 * Uporablja začasno LOCAL_DATA_DIR mapo in nikoli ne piše v ./data.
 */
import { spawn, type ChildProcess } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { chromium, type Browser, type Page } from "playwright";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { EXCEL_COLUMNS } from "../src/lib/excel-export";

const ACCESS_CODE = "INPRO-E2E-2026";
const SESSION_SECRET = "e2e-session-secret-key-32chars-min!!";
const START_ID = 70850;

type StorageMode = "local" | "browser";

interface IssueLog {
  consoleErrors: string[];
  pageErrors: string[];
  httpErrors: string[];
}

function assert(condition: unknown, message: string): asserts condition {
  if (!condition) {
    throw new Error(message);
  }
}

function bufferToArrayBuffer(buf: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(buf.byteLength);
  copy.set(buf);
  return copy.buffer;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function buildTextPdf(lines: string[]): Buffer {
  const content = lines
    .map((line, idx) => `BT /F1 12 Tf 50 ${750 - idx * 16} Td (${line.replace(/[()\\]/g, " ")}) Tj ET`)
    .join("\n");
  const objects = [
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n",
    `4 0 obj << /Length ${Buffer.byteLength(content)} >> stream\n${content}\nendstream endobj\n`,
    "5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(pdf));
    pdf += obj;
  }
  const xrefStart = Buffer.byteLength(pdf);
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i += 1) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  return Buffer.from(pdf, "utf8");
}

function buildScannedPdf(): Buffer {
  const content = "q 200 0 0 200 50 500 cm /Im0 Do Q";
  const objects = [
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /Im0 5 0 R >> >> >> endobj\n",
    `4 0 obj << /Length ${content.length} >> stream\n${content}\nendstream endobj\n`,
    "5 0 obj << /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 1 >> stream\n\x00\nendstream endobj\n",
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(pdf));
    pdf += obj;
  }
  const xrefStart = Buffer.byteLength(pdf);
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i += 1) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  return Buffer.from(pdf, "latin1");
}

const MINI_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
  "base64"
);

const MINI_JPEG = Buffer.from(
  "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/wAALCAABAAEBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAACf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AVN//2Q==",
  "base64"
);

async function writeDocx(filePath: string, text: string): Promise<void> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`
  );
  await fs.writeFile(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function writeZipWithFiveDocs(filePath: string): Promise<void> {
  const zip = new JSZip();
  for (let i = 1; i <= 5; i += 1) {
    zip.file(
      `paket/zip_doc_${i}.pdf`,
      buildTextPdf([
        "PREJETI RACUN",
        "Dobavitelj: ZIP DOBAVITELJ D.O.O.",
        "Prejemnik: INPRO GROUP D.O.O.",
        `Racun st.: Z-${i}`,
        "Skupaj za placilo: 50,00 EUR",
      ])
    );
  }
  await fs.writeFile(filePath, await zip.generateAsync({ type: "nodebuffer" }));
}

async function writeLargeJpeg(filePath: string, sizeBytes: number): Promise<void> {
  const payload = Buffer.alloc(sizeBytes, 0x41);
  MINI_JPEG.copy(payload, 0);
  payload[payload.length - 2] = 0xff;
  payload[payload.length - 1] = 0xd9;
  await fs.writeFile(filePath, payload);
}

async function writeExistingIgorTerminskiPlanExcel(filePath: string): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("List1", {
    views: [{ state: "frozen", ySplit: 7 }],
  });
  ws.getCell("A1").value = "IGOR PISARNA REŽIJE";
  ws.getRow(6).getCell(1).value = "Elektro";
  ws.getRow(6).getCell(2).value = "Petrol - plin";
  ws.getRow(6).getCell(3).value = "Odpadki";
  ws.getRow(6).getCell(4).value = "Kanalizacija";
  for (let c = 1; c <= 4; c += 1) {
    ws.getRow(7).getCell(c).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF92D050" },
    };
  }
  ws.getRow(7).getCell(1).value = "25.6.201";

  const sampleRows: Array<[string, Date, string]> = [
    ["TELEKOM SLOVENIJE, PL. 38 E", new Date(Date.UTC(2026, 11, 21)), ""],
    ["KLEMEN VAMPELJ, VLOŽI ZA PROJEKTNE POGOJE", new Date(Date.UTC(2026, 11, 22)), ""],
    ["IZS, PL. 182 E", new Date(Date.UTC(2026, 11, 24)), ""],
    ["ALOJZ POVHE, OBL. M", new Date(Date.UTC(2027, 0, 3)), "10.00"],
    ["ZOB. ORD. MAT.", new Date(Date.UTC(2027, 0, 12)), "07.00"],
    ["DOMOVANJE, INPRO-PROJEKTIRANJE, GOSTOVANJE, POTEK", new Date(Date.UTC(2027, 0, 14)), ""],
    ["OKRAJNO SODIŠČE V ŠMARJU PRI JELŠAH, OBREHT", new Date(Date.UTC(2027, 0, 28)), "13.00"],
  ];

  sampleRows.forEach(([opis, dateVal, ura], idx) => {
    const r = ws.getRow(8 + idx);
    r.getCell(1).value = opis;
    r.getCell(2).value = dateVal;
    r.getCell(2).numFmt = "dd.mm.yyyy";
    r.getCell(3).value = ura;
    r.getCell(3).numFmt = "@";
  });

  await fs.writeFile(filePath, Buffer.from(await wb.xlsx.writeBuffer()));
}

async function writeExistingExcel(filePath: string): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Evidenca dokumentov");
  ws.addRow(EXCEL_COLUMNS.map((c) => c.header));
  for (let id = 70001; id <= 70900; id += 1) {
    ws.addRow([
      id,
      "2026-12-01",
      "01.12.2026",
      "1.12.2026",
      6,
      "P_RAČUN",
      `F-${id}`,
      "",
      "OBSTOJECI DOBAVITELJ",
      "REDNO DELO",
      100,
      22,
      122,
      "",
      "",
      new Date(Date.UTC(2026, 10, 30)),
      "INPRO GROUP D.O.O.",
      `datoteka_${id}.pdf`,
    ]);
  }
  const buf = Buffer.from(await wb.xlsx.writeBuffer());
  const zip = await JSZip.loadAsync(buf);
  zip.file("xl/media/pad.bin", Buffer.alloc(9 * 1024 * 1024, 3), {
    compression: "STORE",
  });
  const padded = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
  });
  assert(
    padded.byteLength >= 9 * 1024 * 1024,
    `Testni Excel mora biti vsaj 9 MB, dobil ${padded.byteLength}`
  );
  await fs.writeFile(filePath, padded);
}

async function waitForServer(url: string, timeoutMs: number): Promise<void> {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    try {
      const res = await fetch(url, { redirect: "manual" });
      if (res.status > 0) return;
    } catch {
      // še ni pripravljen
    }
    await sleep(400);
  }
  throw new Error(`Strežnik se ni zagnal v ${timeoutMs} ms: ${url}`);
}

async function startApp(options: {
  port: number;
  storageMode: StorageMode;
  dataDir: string;
  archiveDir: string;
}): Promise<ChildProcess> {
  const nextBin = path.join(process.cwd(), "node_modules", "next", "dist", "bin", "next");
  const child = spawn(process.execPath, [nextBin, "dev", "-p", String(options.port)], {
    cwd: process.cwd(),
    env: {
      ...process.env,
      ACCESS_CODE,
      DISABLE_AUTH: "false",
      SESSION_SECRET,
      STORAGE_MODE: options.storageMode,
      AI_PROVIDER: "mock",
      GEMINI_API_KEY: "",
      LOCAL_DATA_DIR: options.dataDir,
      LOCAL_ARCHIVE_DIR: options.archiveDir,
      NODE_ENV: "development",
    },
    stdio: ["ignore", "pipe", "pipe"],
    windowsHide: true,
  });
  child.stdout?.on("data", (chunk) => {
    const text = String(chunk);
    process.stdout.write(text);
  });
  child.stderr?.on("data", (chunk) => {
    process.stderr.write(String(chunk));
  });
  await waitForServer(`http://localhost:${options.port}/login`, 120_000);
  return child;
}

async function stopApp(child: ChildProcess | null): Promise<void> {
  if (!child || child.killed) return;
  if (process.platform === "win32" && child.pid) {
    spawn("taskkill", ["/pid", String(child.pid), "/T", "/F"], {
      stdio: "ignore",
      windowsHide: true,
    });
  } else {
    child.kill("SIGTERM");
  }
  await sleep(800);
}

function attachIssueCollectors(page: Page, log: IssueLog, baseUrl: string): void {
  page.on("console", (msg) => {
    if (msg.type() === "error") {
      const loc = msg.location();
      const where = loc?.url ? ` @ ${loc.url}` : "";
      log.consoleErrors.push(`${msg.text()}${where}`);
    }
  });
  page.on("pageerror", (err) => {
    log.pageErrors.push(err.message);
  });
  page.on("response", (res) => {
    const status = res.status();
    const url = res.url();
    if (!url.startsWith(baseUrl)) return;
    if (status >= 500) {
      const line = `${status} ${url}`;
      log.httpErrors.push(line);
      console.error(`HTTP ${line}`);
      return;
    }
    if (status === 401 && url.includes("/api/documents") && !url.includes("/login")) {
      return;
    }
    if (status === 401 && url.includes("/api/")) {
      return;
    }
    if (status >= 400 && status !== 401 && status !== 404) {
      log.httpErrors.push(`${status} ${url}`);
    }
  });
}

async function login(page: Page, baseUrl: string): Promise<void> {
  await page.goto(`${baseUrl}/login`, { waitUntil: "networkidle" });
  await page.locator("#login-access-code").waitFor({ timeout: 20_000 });
  await page.locator("#login-access-code").fill("NAPACNA-KODA");
  await page.getByRole("button", { name: "Vstopi" }).click();
  await page.getByText("Napačna dostopna koda.").waitFor({ timeout: 10_000 });
  await page.locator("#login-access-code").fill(ACCESS_CODE);
  await page.getByRole("button", { name: "Vstopi" }).click();
  await page.waitForURL("**/dashboard", { timeout: 20_000 });
}

async function openSettings(page: Page): Promise<void> {
  await page.getByRole("button", { name: "Nastavitve" }).click();
  await page.getByRole("dialog", { name: "Nastavitve delovne mize" }).waitFor();
}

async function readSettingsId(page: Page): Promise<string> {
  await openSettings(page);
  const value = await page.locator("#starting-id").inputValue();
  await page.getByRole("button", { name: "Zapri nastavitve" }).click();
  return value;
}

async function waitForDeskCount(page: Page, expected: number, timeoutMs = 60_000): Promise<void> {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    const text = await page.locator("text=Na mizi:").innerText().catch(() => "");
    const match = text.match(/Na mizi:\s*(\d+)\/(\d+)/);
    if (match && Number(match[2]) >= expected) return;
    await sleep(250);
  }
  throw new Error(`Na mizi ni bilo ${expected} dokumentov.`);
}

async function waitForAiIdle(page: Page, timeoutMs = 90_000): Promise<void> {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    const queued = await page.getByText("V čakalni vrsti").count();
    const processing = await page.getByText("V obdelavi").count();
    const reading = await page.getByText("Berem").count();
    if (queued === 0 && processing === 0 && reading === 0) return;
    await sleep(300);
  }
  throw new Error("AI čakalna vrsta se ni izpraznila.");
}

async function fillMissingRequiredFields(page: Page): Promise<void> {
  const recipient = page.locator("#meta-naslovnik");
  if (await recipient.count()) {
    const value = await recipient.inputValue();
    if (!value.trim() || value.trim().toUpperCase() === "NEZNANO") {
      await recipient.fill("TESTNI NASLOVNIK");
    }
  }
  const service = page.locator("#meta-storitev");
  if (await service.count()) {
    const value = await service.inputValue();
    if (!value.trim()) {
      await service.fill("TESTNI OPIS");
    }
  }
}

async function confirmAllDeskDocuments(page: Page): Promise<void> {
  for (let i = 0; i < 20; i += 1) {
    const deskText = await page.locator("text=Na mizi:").innerText();
    const match = deskText.match(/Na mizi:\s*(\d+)\/(\d+)/);
    if (!match || Number(match[1]) >= Number(match[2])) return;

    const confirmBtn = page.getByRole("button", { name: "Potrdi dokument" });
    if (!(await confirmBtn.isVisible().catch(() => false))) {
      const pendingDot = page.locator(
        "[title='Za pregled'], [title='Opozorilo – potreben pregled'], [title='Ročni vnos'], [title='Napaka pri AI branju']"
      ).first();
      await pendingDot.click();
    }

    await page.locator("#meta-naslovnik").waitFor({ timeout: 10_000 });
    await fillMissingRequiredFields(page);
    await page.getByRole("button", { name: "Potrdi dokument" }).click();
    await sleep(300);
  }
}

async function runScenario(options: {
  storageMode: StorageMode;
  port: number;
  filesDir: string;
  downloadDir: string;
}): Promise<{ scenarios: number; issues: IssueLog }> {
  const issues: IssueLog = { consoleErrors: [], pageErrors: [], httpErrors: [] };
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), `inpro-e2e-data-${options.storageMode}-`));
  const archiveDir = path.join(dataDir, "arhiv");
  await fs.mkdir(archiveDir, { recursive: true });
  const baseUrl = `http://localhost:${options.port}`;
  let server: ChildProcess | null = null;
  let browser: Browser | null = null;
  let scenarios = 0;

  try {
    server = await startApp({
      port: options.port,
      storageMode: options.storageMode,
      dataDir,
      archiveDir,
    });
    browser = await chromium.launch({ headless: true });
    const context = await browser.newContext({
      acceptDownloads: true,
      viewport: { width: 1366, height: 768 },
    });
    const page = await context.newPage();
    attachIssueCollectors(page, issues, baseUrl);

    // 1. Neavtoriziran dostop
    const unauthDash = await page.goto(`${baseUrl}/dashboard`, { waitUntil: "networkidle" });
    assert(page.url().includes("/login"), "Neprijavljen /dashboard mora preusmeriti na prijavo");
    await page.goto(`${baseUrl}/evidenca`, { waitUntil: "networkidle" });
    assert(page.url().includes("/login"), "Neprijavljen /evidenca mora preusmeriti na prijavo");
    const unauthApi = await page.request.get(`${baseUrl}/api/documents`);
    assert(unauthApi.status() === 401, `/api/documents mora vrniti 401, dobil ${unauthApi.status()}`);
    void unauthDash;
    scenarios += 1;

    // 2. Prijava
    await login(page, baseUrl);
    scenarios += 1;

    // 3. 3-stolpčna miza + file chooser
    await page.getByRole("heading", { name: "Dokumenti" }).waitFor();
    await page.getByText("Predogled dokumenta").waitFor();
    await page.getByText("Urejevalnik metapodatkov").waitFor();
    const addBtn = page.getByRole("button", { name: "Dodaj datoteke", exact: true });
    await addBtn.waitFor();
    const chooserPromise = page.waitForEvent("filechooser", { timeout: 8_000 });
    await addBtn.click();
    const chooser = await chooserPromise;
    assert(chooser.isMultiple(), "Dodaj datoteke mora odpreti večkratni izbor datotek");
    await page.keyboard.press("Escape");
    const overlayBlocks = await page.locator(".fixed.inset-0.z-50").count();
    assert(overlayBlocks === 0, "Neviden Drag & Drop overlay ne sme biti aktiven brez vlečenja");
    scenarios += 1;

    // 4. Nastavitve + trajni nextId
    await openSettings(page);
    await page.locator("#new-company-code").fill("9");
    await page.locator("#new-company-name").fill("TESTNO PODJETJE D.O.O.");
    await page.getByRole("button", { name: "Dodaj podjetje" }).click();
    await page.locator("#starting-id").fill(String(START_ID));
    await page.getByRole("button", { name: "Shrani nastavitve" }).click();
    await page.getByRole("dialog", { name: "Nastavitve delovne mize" }).waitFor({ state: "hidden" });
    await page.reload({ waitUntil: "networkidle" });
    await openSettings(page);
    const persistedId = await page.locator("#starting-id").inputValue();
    assert(persistedId === String(START_ID), `Po F5 mora nextId ostati ${START_ID}, dobil ${persistedId}`);
    await page.getByText("TESTNO PODJETJE D.O.O.").waitFor();
    await page.getByRole("button", { name: "Zapri nastavitve" }).click();
    scenarios += 1;

    // 5. Bulk nalaganje
    const uploadPaths = [
      path.join(options.filesDir, "racun.pdf"),
      path.join(options.filesDir, "sken.pdf"),
      path.join(options.filesDir, "interni.eml"),
      path.join(options.filesDir, "zunanji.eml"),
      path.join(options.filesDir, "dopis.docx"),
      path.join(options.filesDir, "slika.jpg"),
      path.join(options.filesDir, "velika.jpg"),
      path.join(options.filesDir, "paket.zip"),
      path.join(options.filesDir, "ponarejen.pdf"),
    ];
    const bulkChooserPromise = page.waitForEvent("filechooser");
    await addBtn.click();
    const bulkChooser = await bulkChooserPromise;
    await bulkChooser.setFiles(uploadPaths);
    await page.getByText(/ponarejen\.pdf/i).first().waitFor({ timeout: 30_000 });
    const rejectText = await page.locator("body").innerText();
    assert(
      /ponarejen\.pdf/i.test(rejectText) && /ni veljaven PDF|ni dovoljen|Zavrnjen/i.test(rejectText),
      `Lažni PDF mora biti zavrnjen z jasnim obvestilom, dobil: ${rejectText.slice(0, 500)}`
    );
    // 7 posameznih + 5 iz ZIP = 12 veljavnih
    await waitForDeskCount(page, 12);
    const deskText = await page.locator("text=Na mizi:").innerText();
    const deskMatch = deskText.match(/Na mizi:\s*(\d+)\/(\d+)/);
    assert(deskMatch && Number(deskMatch[2]) === 12, `Pričakovanih 12 veljavnih datotek, dobil ${deskText}`);
    await waitForAiIdle(page);
    await page.getByText("racun.pdf").first().click();
    await page.locator("#meta-podjetje").waitFor({ timeout: 15_000 });
    await page.getByTitle("Povečaj").waitFor({ timeout: 15_000 });
    const companyOptions = await page.locator("#meta-podjetje option").allTextContents();
    assert(
      companyOptions.some((opt) => opt.includes("TESTNO PODJETJE")),
      "Novo podjetje mora biti v spustnem meniju Podjetje"
    );
    await fillMissingRequiredFields(page);
    // Obkljukaj prvi dokument za Terminski plan že na Delovni mizi
    const deskPlanCheckbox = page
      .locator("label", { hasText: "Dodaj v terminski plan" })
      .locator("input[type='checkbox']");
    await deskPlanCheckbox.check();
    assert(await deskPlanCheckbox.isChecked(), "Kljukica Dodaj v terminski plan na mizi mora delovati");
    await page.getByRole("button", { name: "Potrdi dokument" }).click();
    await waitForAiIdle(page);
    const confirmAll = page.getByRole("button", { name: /Potrdi vse/ });
    if (await confirmAll.isEnabled()) {
      await confirmAll.click();
      const reviewFirst = page.getByRole("button", { name: "Najprej preglej" });
      if (await reviewFirst.isVisible().catch(() => false)) {
        const onlyComplete = page.getByRole("button", { name: /Potrdi samo popolne/ });
        if (await onlyComplete.isEnabled()) {
          await onlyComplete.click();
        } else {
          await page
            .getByRole("dialog", { name: "Opozorilo pred skupinskim potrjevanjem" })
            .getByLabel("Zapri opozorilo")
            .click();
        }
      }
    }
    await confirmAllDeskDocuments(page);
    scenarios += 1;

    // 6. Velik Excel
    const excelChooserPromise = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: "Uvozi Excel" }).click();
    const excelChooser = await excelChooserPromise;
    await excelChooser.setFiles(path.join(options.filesDir, "obstojeca_evidenca.xlsx"));
    await page.getByText(/vrstic/).first().waitFor({ timeout: 60_000 });
    const linked = await page.locator("text=vrstic").first().innerText();
    assert(/900/.test(linked) || /900 vrstic/.test(await page.content()), `Excel mora pokazati obstoječe vrstice: ${linked}`);
    const idAfterExcel = await readSettingsId(page);
    assert(
      Number(idAfterExcel) >= 70901,
      `Po uvozu Excela mora biti nextId vsaj 70901, dobil ${idAfterExcel}`
    );
    const appendBtn = page.getByRole("button", { name: "Dodaj podatke v obstoječi Excel" });
    assert(await appendBtn.isEnabled(), "Gumb Dodaj podatke v obstoječi Excel mora biti omogočen");
    const appendDownloadPromise = page.waitForEvent("download", { timeout: 60_000 });
    await appendBtn.click();
    const appendDownload = await appendDownloadPromise;
    const appendSaved = path.join(options.downloadDir, appendDownload.suggestedFilename());
    await appendDownload.saveAs(appendSaved);
    const appendStat = await fs.stat(appendSaved);
    assert(appendStat.size > 1000, "Dopisani Excel mora biti neprazna .xlsx datoteka");
    scenarios += 1;

    // 7. Tabela & Izvoz
    await page.getByRole("link", { name: "Tabela & Izvoz" }).click();
    await page.waitForURL("**/evidenca");
    await page.getByPlaceholder("Išči po ID, naslovniku, storitvi, številki fakture...").fill("TESTNI");
    await page.getByPlaceholder("Išči po ID, naslovniku, storitvi, številki fakture...").fill("");
    await page.locator("select").nth(0).selectOption({ index: 0 }).catch(() => {});
    const evidencaRows = page.locator("table tbody tr");
    await evidencaRows.first().waitFor({ timeout: 15_000 });
    const evidencaCount = await evidencaRows.count();
    assert(
      evidencaCount >= 12,
      `Evidenca mora vsebovati vsaj 12 potrjenih dokumentov, dobil ${evidencaCount}`
    );

    // Preveri, da na gumbu NI več oznake "Še v delu"
    const terminski = page.getByRole("button", { name: /Naredi terminski plan/i });
    await terminski.waitFor({ timeout: 8_000 });
    const terminskiBtnTextBefore = await terminski.innerText();
    assert(
      !terminskiBtnTextBefore.includes("Še v delu"),
      `Na gumbu Naredi terminski plan ne sme več biti 'Še v delu': ${terminskiBtnTextBefore}`
    );

    // V stolpcu PLAN v tabeli obkljukaj še 2 dodatna dokumenta
    const planRowCheckboxes = page.locator(
      "table tbody input[aria-label*='v terminski plan']"
    );
    const totalPlanCheckboxes = await planRowCheckboxes.count();
    assert(totalPlanCheckboxes >= 3, "Stolpec PLAN mora imeti kljukice v vrsticah");
    let checkedNow = 0;
    for (let i = 0; i < totalPlanCheckboxes && checkedNow < 3; i += 1) {
      const cb = planRowCheckboxes.nth(i);
      if (!(await cb.isChecked())) {
        await cb.check();
      }
      checkedNow += 1;
    }
    await sleep(300);
    const terminskiBtnTextAfter = await terminski.innerText();
    assert(
      /Naredi terminski plan\s*\(3\)/.test(terminskiBtnTextAfter),
      `Gumb mora pokazati števec obkljukanih (3), dobil: ${terminskiBtnTextAfter}`
    );

    // Odpri modal Terminskega plana, analiziraj, uredi celice, dodaj/izbriši vrstico in prenesi vse 3 oblike .xlsx
    await terminski.click();
    const tpDialog = page.getByRole("dialog", {
      name: /Terminski plan \(po Igorjevem Excelu\)/i,
    });
    await tpDialog.waitFor({ timeout: 10_000 });

    await tpDialog.locator("[data-testid='tp-analyze-btn']").click();
    const previewRows = tpDialog.locator("[data-testid='tp-preview-row']");
    await previewRows.first().waitFor({ timeout: 30_000 });
    const initialRowCount = await previewRows.count();
    assert(
      initialRowCount >= 3,
      `Predogled mora vsebovati vsaj 3 obkljukane vrstice, dobil ${initialRowCount}`
    );

    // Uredi 1. vrstico: opis, datum in uro ("7:00" -> po bluru "07.00")
    const firstRow = previewRows.first();
    const opisInput = firstRow.getByLabel("Opis zadeve");
    await opisInput.fill("ue domžale, dopolnitev vloge gd");
    await opisInput.blur();
    const datumInput = firstRow.getByLabel("Datum roka");
    await datumInput.fill("9.1.2027");
    await datumInput.blur();
    assert(
      (await datumInput.inputValue()) === "09.01.2027",
      "Datum v predogledu se mora normalizirati v 09.01.2027"
    );
    const uraInput = firstRow.getByLabel("Ura termina");
    await uraInput.fill("7:00");
    await uraInput.blur();
    assert(
      (await uraInput.inputValue()) === "07.00",
      "Ura v predogledu se mora normalizirati v 07.00"
    );

    // Dodaj novo vrstico in nato eno podvojeno izbriši
    await tpDialog.locator("[data-testid='tp-add-row-btn']").click();
    assert(
      (await previewRows.count()) === initialRowCount + 1,
      "Gumb + Dodaj vrstico mora dodati vrstico"
    );
    const addedRow = previewRows.last();
    await addedRow.getByLabel("Opis zadeve").fill("TELEKOM SLOVENIJE, PL. 38 E");
    await addedRow.getByLabel("Datum roka").fill("21.12.2026");
    await addedRow.getByLabel("Datum roka").blur();

    await addedRow.getByRole("button", { name: "Podvoji vrstico" }).click();
    assert(
      (await previewRows.count()) === initialRowCount + 2,
      "Podvoji vrstico mora dodati kopijo"
    );
    await previewRows
      .last()
      .getByRole("button", { name: "Izbriši vrstico" })
      .click();
    assert(
      (await previewRows.count()) === initialRowCount + 1,
      "Izbriši vrstico mora odstraniti vrstico"
    );

    // 1) Prenesi NOV Razširjeni Excel (A–I)
    await tpDialog.locator("[data-testid='tp-layout-extended']").click();
    const extDlPromise = page.waitForEvent("download", { timeout: 30_000 });
    await tpDialog.locator("[data-testid='tp-download-btn']").click();
    const extDl = await extDlPromise;
    const extPath = path.join(
      options.downloadDir,
      `ext_${options.storageMode}_${extDl.suggestedFilename()}`
    );
    await extDl.saveAs(extPath);
    const extWb = new ExcelJS.Workbook();
    await extWb.xlsx.load(bufferToArrayBuffer(await fs.readFile(extPath)));
    const extSheet = extWb.getWorksheet("Terminski plan");
    assert(Boolean(extSheet), "Razširjeni Excel mora vsebovati list 'Terminski plan'");
    assert(
      extSheet!.getRow(1).getCell(1).value === "OPIS / ZADEVA" &&
        extSheet!.getRow(1).getCell(9).value === "IME DATOTEKE",
      "Razširjeni Excel mora imeti 9 stolpcev A–I"
    );

    // 2) Prenesi NOV Kompaktni Excel (A–C)
    await tpDialog.locator("[data-testid='tp-layout-compact']").click();
    const cmpDlPromise = page.waitForEvent("download", { timeout: 30_000 });
    await tpDialog.locator("[data-testid='tp-download-btn']").click();
    const cmpDl = await cmpDlPromise;
    const cmpPath = path.join(
      options.downloadDir,
      `cmp_${options.storageMode}_${cmpDl.suggestedFilename()}`
    );
    await cmpDl.saveAs(cmpPath);
    const cmpWb = new ExcelJS.Workbook();
    await cmpWb.xlsx.load(bufferToArrayBuffer(await fs.readFile(cmpPath)));
    const cmpSheet = cmpWb.getWorksheet("Terminski plan");
    assert(Boolean(cmpSheet), "Kompaktni Excel mora vsebovati list 'Terminski plan'");
    assert(
      cmpSheet!.getRow(1).getCell(3).value === "URA" &&
        cmpSheet!.getRow(1).getCell(4).value === null,
      "Kompaktni Excel mora imeti samo stolpce A–C"
    );
    let foundTextTime07 = false;
    cmpSheet!.eachRow((row, rNum) => {
      if (rNum > 1 && row.getCell(3).value === "07.00" && row.getCell(3).numFmt === "@") {
        foundTextTime07 = true;
      }
    });
    assert(foundTextTime07, "Ura '07.00' mora biti zapisana kot tekst '@' v kompaktnem Excelu");

    // 3) Uvozi sintetični Igorjev obstoječi Terminski plan .xlsx (z zamrznjenimi vrsticami 1–7) in prenesi posodobljenega
    await tpDialog
      .locator("[data-testid='tp-existing-file-input']")
      .setInputFiles(path.join(options.filesDir, "igor_terminski_plan.xlsx"));
    const metaBanner = tpDialog.locator("[data-testid='tp-existing-meta']");
    await metaBanner.waitFor({ timeout: 15_000 });
    const metaText = await metaBanner.innerText();
    assert(
      metaText.includes("Prepoznanih 7 vrstic") &&
        metaText.includes("Zgornjih 7 fiksnih vrstic ostane nedotaknjenih"),
      `Napačen izpis analize obstoječega Excela: ${metaText}`
    );
    // Vrstica TELEKOM SLOVENIJE, PL. 38 E (21.12.2026) mora biti prepoznana kot dvojnik
    await tpDialog
      .locator("[data-testid='tp-duplicate-badge']")
      .first()
      .waitFor({ timeout: 8_000 });

    const updDlPromise = page.waitForEvent("download", { timeout: 30_000 });
    await tpDialog.locator("[data-testid='tp-download-btn']").click();
    const updDl = await updDlPromise;
    const updPath = path.join(
      options.downloadDir,
      `upd_${options.storageMode}_${updDl.suggestedFilename()}`
    );
    await updDl.saveAs(updPath);
    const updWb = new ExcelJS.Workbook();
    await updWb.xlsx.load(bufferToArrayBuffer(await fs.readFile(updPath)));
    const updSheet = updWb.getWorksheet("List1");
    assert(Boolean(updSheet), "Posodobljeni Igorjev Excel mora ohraniti list List1");
    assert(
      (updSheet!.views[0] as { ySplit?: number })?.ySplit === 7 &&
        updSheet!.getRow(6).getCell(1).value === "Elektro" &&
        updSheet!.getRow(6).getCell(2).value === "Petrol - plin" &&
        updSheet!.getRow(7).getCell(1).value === "25.6.201",
      "Zgornjih 7 zamrznjenih vrstic (Elektro / Petrol - plin / zelena vrstica) mora ostati nedotaknjenih"
    );
    assert(
      updSheet!.rowCount >= 17,
      `Posodobljeni Igorjev Excel mora vsebovati dopisane nove vrstice pod vrstico 14, dobil rowCount=${updSheet!.rowCount}`
    );

    await tpDialog.getByRole("button", { name: "Zapri", exact: true }).click();
    await tpDialog.waitFor({ state: "hidden", timeout: 8_000 });

    const excelExportBtn = page.getByRole("button", { name: /Izvozi v Excel|Dodaj podatke v obstoječi Excel/ }).first();
    assert(await excelExportBtn.isEnabled(), "Gumb za Excel izvoz mora biti omogočen");
    const excelDownloadPromise = page.waitForEvent("download", { timeout: 60_000 });
    await excelExportBtn.click();
    const excelDownload = await excelDownloadPromise;
    const excelSaved = path.join(options.downloadDir, excelDownload.suggestedFilename());
    await excelDownload.saveAs(excelSaved);
    const excelStat = await fs.stat(excelSaved);
    assert(excelStat.size > 1000, "Izvoženi Excel mora biti neprazna .xlsx datoteka");

    const zipBtn = page.getByRole("button", { name: /Prenesi preimenovane datoteke/ });
    assert(await zipBtn.isEnabled(), "Gumb za ZIP izvoz mora biti omogočen");
    const zipDownloadPromise = page.waitForEvent("download", { timeout: 60_000 });
    await zipBtn.click();
    const zipDownload = await zipDownloadPromise;
    const zipPath = path.join(options.downloadDir, zipDownload.suggestedFilename());
    await zipDownload.saveAs(zipPath);
    const zip = await JSZip.loadAsync(await fs.readFile(zipPath));
    const entries = Object.values(zip.files).filter((f) => !f.dir);
    assert(entries.length >= 12, `ZIP mora vsebovati vsaj 12 datotek, dobil ${entries.length}`);
    for (const entry of entries) {
      const bytes = await entry.async("uint8array");
      assert(bytes.byteLength > 0, `ZIP vnos ${entry.name} ne sme biti prazen`);
    }

    const editBtn = page.getByTitle("Uredi dokument").first();
    await editBtn.waitFor({ timeout: 8_000 });
    await editBtn.click();
    await page.getByText(/Uredi potrjen dokument/).waitFor({ timeout: 8_000 });
    await page.getByRole("button", { name: "Zapri urejanje dokumenta" }).click();

    await page.getByRole("button", { name: /Preklopi na (temno|svetlo) temo/ }).click();
    await page.setViewportSize({ width: 1920, height: 1080 });
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 2);
    assert(!overflow, "Pri 1920x1080 ne sme biti vodoravnega drsenja");

    await page.getByRole("button", { name: /Počisti tabelo/ }).first().click();
    await page.getByRole("button", { name: "Počisti tabelo" }).last().click();
    await sleep(800);
    await page.getByRole("button", { name: "Odjava" }).click();
    const browserLogout = page.getByRole("button", {
      name: /Odjava in izbris lokalnih dokumentov/,
    });
    try {
      await browserLogout.waitFor({ state: "visible", timeout: 2_500 });
      await browserLogout.click();
    } catch {
      // V lokalnem načinu ali po prazni mizi se odjava izvede takoj.
    }
    await page.waitForURL(/\/login(?:\?|$)/, { timeout: 20_000 });
    await login(page, baseUrl);
    const idAfterLogout = await readSettingsId(page);
    assert(
      Number(idAfterLogout) >= START_ID && idAfterLogout !== "70001",
      `Po odjavi nextId ne sme pasti na 70001, dobil ${idAfterLogout}`
    );
    scenarios += 1;

    const unexpectedConsole = issues.consoleErrors.filter(
      (msg) =>
        !/Download the React DevTools/i.test(msg) &&
        !/net::ERR_ABORTED/i.test(msg) &&
        !(/401 \(Unauthorized\)/.test(msg) && /\/api\/auth\/login/.test(msg))
    );
    assert(
      unexpectedConsole.length === 0,
      `console.error: ${unexpectedConsole.join(" | ")}`
    );
    assert(issues.pageErrors.length === 0, `pageerror: ${issues.pageErrors.join(" | ")}`);
    const unexpectedHttp = issues.httpErrors.filter((item) => !item.startsWith("401 "));
    assert(unexpectedHttp.length === 0, `HTTP napake: ${unexpectedHttp.join(" | ")}`);

    await context.close();
  } finally {
    await browser?.close().catch(() => {});
    await stopApp(server);
    await fs.rm(dataDir, { recursive: true, force: true }).catch(() => {});
  }

  return { scenarios, issues };
}

async function prepareFixtures(dir: string): Promise<void> {
  await fs.mkdir(dir, { recursive: true });
  await fs.writeFile(
    path.join(dir, "racun.pdf"),
    buildTextPdf([
      "PREJETI RACUN",
      "Dobavitelj: PETROL D.D.",
      "Prejemnik: INPRO GROUP D.O.O.",
      "Racun st.: P-2026-1",
      "Datum prejema: 20.12.2026",
      "Skupaj za placilo: 122,00 EUR",
    ])
  );
  await fs.writeFile(path.join(dir, "sken.pdf"), buildScannedPdf());
  await fs.writeFile(
    path.join(dir, "interni.eml"),
    Buffer.from(
      "From: pisarna@inpro.si\nTo: info@inpro-group.si\nSubject: Interni dopis\n\nPozdravljeni, interni email INPRO.\n",
      "utf8"
    )
  );
  await fs.writeFile(
    path.join(dir, "zunanji.eml"),
    Buffer.from(
      "From: dobavitelj@petrol.si\nTo: info@inpro-group.si\nSubject: Zunanja posta\n\nPozdravljeni, zunanji email.\n",
      "utf8"
    )
  );
  await writeDocx(path.join(dir, "dopis.docx"), "Dopis Obcine za INPRO GROUP D.O.O.");
  await fs.writeFile(path.join(dir, "slika.jpg"), MINI_JPEG);
  await fs.writeFile(path.join(dir, "slika.png"), MINI_PNG);
  await writeLargeJpeg(path.join(dir, "velika.jpg"), 6.2 * 1024 * 1024);
  await writeZipWithFiveDocs(path.join(dir, "paket.zip"));
  await fs.writeFile(path.join(dir, "ponarejen.pdf"), Buffer.from("TO NI PDF DATOTEKA", "utf8"));
  await writeExistingExcel(path.join(dir, "obstojeca_evidenca.xlsx"));
  await writeExistingIgorTerminskiPlanExcel(
    path.join(dir, "igor_terminski_plan.xlsx")
  );
}

async function main() {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), "inpro-e2e-"));
  const filesDir = path.join(root, "fixtures");
  const downloadDir = path.join(root, "downloads");
  await fs.mkdir(downloadDir, { recursive: true });
  console.log("Pripravljam testne datoteke...");
  await prepareFixtures(filesDir);

  try {
    console.log("E2E lokalni nacin (STORAGE_MODE=local)...");
    const local = await runScenario({
      storageMode: "local",
      port: 7010,
      filesDir,
      downloadDir,
    });
    console.log(`Lokalni E2E: ${local.scenarios} sklopov OK`);

    console.log("E2E brskalniski nacin (STORAGE_MODE=browser)...");
    const browser = await runScenario({
      storageMode: "browser",
      port: 7011,
      filesDir,
      downloadDir,
    });
    console.log(`Brskalniski E2E: ${browser.scenarios} sklopov OK`);
    console.log("VSI E2E SCENARIJI SO USPESNO OPRAVLJENI.");
  } finally {
    await fs.rm(root, { recursive: true, force: true }).catch(() => {});
  }
}

main().catch((err) => {
  console.error("E2E napaka:", err);
  process.exit(1);
});
