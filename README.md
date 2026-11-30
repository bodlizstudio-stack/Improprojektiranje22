# INPRO GROUP d.o.o. – Sistem za pametno urejanje in evidenco dokumentacije

Produkcijsko čista, varna in moderna spletna aplikacija za slovensko projektantsko in inženirsko podjetje **INPRO GROUP d.o.o.** (prej INPRO 22 / Inovativno Projektiranje 22). Aplikacija omogoča samodejno branje, razvrščanje, pregled in deterministično preimenovanje vhodnih in izhodnih PDF dokumentov ter izvoz v urejeno Excel evidenco (`.xlsx`) in ZIP arhiv (`.zip`).

---

## Glavne funkcionalnosti

- **Delovna miza (`/dashboard`)**:
  - Povleci-in-spusti nalaganje več PDF datotek hkrati (omejitev `15 MB`, strogo preverjanje `Magic Bytes %PDF-`).
  - Tri-stolpčni deljen pogled (`20 % / 45 % / 35 %`): seznam dokumentov s statusi (*V obdelavi*, *Za pregled*, *Opozorilo*, *Potrjeno*), vgrajen PDF predogled z zoomom in obračanjem ter urejevalnik metapodatkov.
  - Samodejni izračun `mesec obračuna` (`1.MM.LLLL`), povezava `podjetje -> šifra` (`2`, `4`, `5`), kontrola `neto + ddv == bruto` ter predogled končnega imena datoteke v živo.
- **Tabela & Izvoz (`/evidenca`)**:
  - Iskalnik in filtri po vrsti dokumenta, podjetju in statusu plačila.
  - Izvoz v Excel (`.xlsx`) z zamrznjeno glavo, filtri, širinami stolpcev in slovenskim valutnim formatom (`#,##0.00 €`).
  - Izvoz v ZIP arhiv (`.zip`) z deterministično preimenovanimi in sanitiziranimi PDF datotekami.
- **Svetla in temna tema (Light / Dark / System)**:
  - Takojšen preklop v zgornji vrstici brez utripanja ob osvežitvi strani.

---

## Hitri zagon

### 1. Namestitev odvisnosti
```bash
npm install
```
*(Na sistemu Windows, kjer PowerShell omejuje `.ps1` skripte, uporabite `npm.cmd install`.)*

### 2. Nastavitev okolja (`.env.local`)
Kopirajte `.env.example` v `.env.local`:
```bash
cp .env.example .env.local
```

Nastavite ključne spremenljivke v `.env.local`:
- `SESSION_SECRET`: naključen 64-znakovni niz za podpisovanje sejnih piškotkov.
- `ADMIN_EMAIL`: prijavni e-poštni naslov (npr. `admin@inpro22.si`).
- `ADMIN_PASSWORD_HASH`: zgoščeno geslo, ki ga ustvarite z ukazom:
  ```bash
  npm run hash-password -- "VaseMocnoGeslo"
  ```

### 3. Zagon aplikacije
Za razvojni strežnik:
```bash
npm run dev
```
Za produkcijski zagon:
```bash
npm run build
npm run start
```
Aplikacija je nato dosegljiva na **http://localhost:3000**.

---

## Preklop med AI načini (`AI_PROVIDER`)

V `.env.local` nastavite spremenljivko `AI_PROVIDER`:

1. **`mock` (privzeto)**
   - Pametna lokalna ekstrakcija prek determinističnih regex pravil brez pošiljanja podatkov v oblak in brez stroškov.
2. **`ollama` (lokalni AI)**
   - Poveže se z lokalnim strežnikom Ollama (`OLLAMA_BASE_URL=http://localhost:11434`, `OLLAMA_MODEL=llama3.1:8b`). Podatki ne zapustijo vašega omrežja.
3. **`gemini` ali `openai` (oblačni API)**
   - Nastavite `AI_PROVIDER=gemini` in `GEMINI_API_KEY=...` (ali `AI_PROVIDER=openai` in `OPENAI_API_KEY=...`).
   - Vsi klici potekajo izključno na strežniku prek `/api/extract` – API ključ se **nikoli** ne pošlje v brskalnik.

---

## Varnostni mehanizmi

- **Zaščita poti (`src/middleware.ts`)**: Vse zaščitene strani (`/dashboard`, `/evidenca`) in vse `/api/*` poti zahtevajo veljavno sejo.
- **Varna seja**: Podpisan HMAC-SHA256 piškotek (`inpro22_session`) z zastavicami `HttpOnly`, `Secure`, `SameSite=Lax`.
- **Omejitev hitrosti (Rate Limiting)**: Zaščita pred grobo silo na `/api/auth/login` (`10` poskusov / `15 min`) in `/api/extract` (`30` zahtev / `1 min`).
- **Preverjanje PDF datotek**: Končnica `.pdf`, največ `15 MB` ter preverjanje podpisa **Magic Bytes (`%PDF-`)** v pomnilniku brez shranjevanja na javni disk (`public/`).
- **Varnostne glave (`next.config.ts`)**: `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: strict-origin-when-cross-origin`.

---

## Struktura projekta

```text
src/
├── app/
│   ├── (auth)/login/page.tsx        # Prijavni zaslon
│   ├── (protected)/
│   │   ├── layout.tsx               # Zaščitena lupina + DocumentStoreProvider
│   │   ├── dashboard/page.tsx       # Delovna miza (Dropzone + 20/45/35 Split View)
│   │   └── evidenca/page.tsx        # Evidenca in izvoz (Excel + ZIP)
│   └── api/
│       ├── auth/                    # login, logout, me
│       ├── extract/route.ts         # Strežniška PDF + AI ekstrakcija
│       ├── export-excel/route.ts    # Generiranje .xlsx z ExcelJS
│       └── export-zip/route.ts      # Generiranje .zip z JSZip
├── components/                      # UI komponente (glava, tema, PDF predogled, urejevalnik)
├── context/document-store.tsx       # Stanje dokumentov in nastavitev
├── lib/
│   ├── ai/                          # Modularni adapterji: mock, ollama, gemini, openai
│   ├── schemas/document.ts          # Zod sheme in deterministično poimenovanje
│   └── security/                    # Seje, gesla, omejitev hitrosti, PDF Magic Bytes
└── middleware.ts                    # Centralna zaščita strani in API-jev
```
