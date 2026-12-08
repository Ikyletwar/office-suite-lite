# PRD.md — OFFICE SUITE LITE (Word + Excel + PowerPoint, 100% Client-Side)

---

## Bagian 0 — System Directive for Executor AI

> **BACA INI SEBELUM MENYENTUH APA PUN.**

1. Anda adalah **MESIN PENYALIN DETERMINISTIK**. Bertindaklah dengan mode **Zero-Thinking / Zero-Improvisation / Verbatim Execution**.
2. **DILARANG** mengubah: struktur folder, nama file, nama variabel, nama fungsi, nama command ID, skema warna Office Ribbon, maupun mengganti/menambah/menghapus library yang sudah ditetapkan pada Bagian 3.1.
3. **DILARANG** membuat file unit test, integration test, e2e test, atau menjalankan `jest`, `vitest`, `cypress`, `playwright`, `tap`, `mocha`. Validasi HANYA melalui `tsc --noEmit` dan `vite build`.
4. **DILARANG** menulis placeholder dalam bentuk apa pun: `// TODO`, `// implementasi nanti`, `// ...`, `throw new Error("not implemented")`, `console.log("stub")`.
5. Jika sebuah API library berbeda dari yang tertulis di PRD ini, **JANGAN** mengimprovisasi arsitektur. Perbaiki HANYA pemanggilan API agar sesuai versi terpasang, dan pertahankan nama file/fungsi/command.
6. Instalasi package: setelah resolusi awal berhasil, jalankan ulang perintah `npm install` dengan flag `--prefer-offline` bila cache lokal sudah terisi.
7. Urutan eksekusi wajib: (a) Bagian 3.1 perintah terminal → (b) Bagian 3.2 tulis file persis → (c) Bagian 4 verifikasi → (d) perbaiki HANYA error kompilasi.
8. Batas percobaan perbaikan: **maksimal 2 iterasi**. Jika masih gagal, laporkan error persis (file + baris + pesan) tanpa mengubah arsitektur.

**DEVICE DECISION RECORD (WAJIB DIPATUHI, JANGAN DIBANTAH):**

| Kebutuhan | Keputusan final | Alasan deterministik |
|---|---|---|
| Formula engine | **In-house** `src/core/formula.ts` (clean-room, MIT) | `hyperformula@4` berlisensi **GPL-3.0** → melanggar guardrail "MUST NOT GPL/AGPL". Mesin internal menutup 100% fungsi yang diminta + seluruh kode error Excel. |
| Library spreadsheet I/O | `xlsx@0.18.5` (SheetJS CE, Apache-2.0) | Rilis npm terakhir berlisensi Apache-2.0; dipakai hanya untuk file lokal pilihan user, di balik cap 25 MB, dan di-*dynamic import*. |
| Kanvas presentasi | `konva@10.13.0` | Transformer bawaan (drag/resize/rotate/group/snap) tanpa lapisan DOM; MIT. |
| Framework UI | `preact@10.29.8` + `@preact/preset-vite@2.10.6` | Bundle shell ±4 KB gzip; Tiptap dipakai **headless** (`@tiptap/core`), sehingga tidak butuh adapter React. |
| CSS | CSS Variables murni (`office-ribbon.css`) | Zero-bloat; tidak ada Tailwind runtime. |

---

## Bagian 1 — Deterministic User Flow & Edge Cases

### 1.1 Unified Office Shell (Layout Vertikal, Tinggi Tetap)

```
┌───────────────────────────────────────────────────────────────────────┐
│ TITLE BAR  (30px)  [ikon app] [QAT: Save|Undo|Redo]  [judul editable] │ [Word][Excel][PPT]
├───────────────────────────────────────────────────────────────────────┤
│ TAB STRIP  (32px)  File | Home | Insert | Layout/Formulas/Design | ...  │  ⌄
├───────────────────────────────────────────────────────────────────────┤
│ RIBBON BODY (92px, collapsible)  grup │ grup │ grup  (label di bawah)  │
├───────────────────────────────────────────────────────────────────────┤
│ WORKSPACE (flex:1, overflow:hidden)  ← editor aktif (lazy chunk)       │
├───────────────────────────────────────────────────────────────────────┤
│ STATUS BAR (24px) [info kiri] .............. [zoom − 100% +]           │
└───────────────────────────────────────────────────────────────────────┘
```

- Warna aksen shell diambil dari `data-app` pada `<div class="office-shell">`: `word → #185ABD`, `excel → #107C41`, `pp → #C43E1C`. Latar kanvas `#F3F2F1`, border `#D6D6D6`, teks `#201F1E`.
- Judul dokumen adalah `<input>` inline-editable; perubahan langsung memperbarui `store.meta.title` dan nama file saat Save As.
- App switcher = 3 tombol kanan atas. Klik → editor lama di-*unmount*, payload live disimpan di `payloads.current[app]`, editor baru di-*lazy import*.
- Ribbon dapat di-collapse (chevron kanan tab strip). Saat collapsed, tinggi body = 0 dan grup tidak dirender.
- **Tidak boleh ada tombol dekoratif.** Setiap kontrol di `ribbonConfig.ts` wajib punya cabang pada `bridge.run()` di editor terkait.

### 1.2 File Menu (Backstage Overlay)

Tombol `File` membuka overlay penuh di bawah title bar (menutupi ribbon + workspace, `z-index: 50`).

| Aksi | Perilaku deterministik |
|---|---|
| New Blank Word / Excel / PowerPoint | `openApp(app, true)` → editor di-remount dengan `initial = null`, judul direset (`Document1`, `Workbook1`, `Presentation1`). |
| Open .docx/.xlsx/.csv/.pptx | `pickFile(accept)` → validasi `MAX_FILE_BYTES` → `arrayBuffer()` → `store.run(CMD.openFile, { name, buffer })` → codec import → state editor diganti → `pushRecent()`. |
| Save / Save As | Menulis format asli via codec (`.docx`/`.xlsx`/`.pptx`) atau `.csv` (khusus Excel, dari tab Data). `downloadBlob()` dengan `revokeObjectURL` di `finally`. |
| Print / Export PDF | `window.print()`. CSS `@media print` menyembunyikan shell dan hanya mencetak kanvas dokumen (Word: halaman kertas; Excel: area terlihat; PPT: slide aktif). Dialog "Save as PDF" milik browser = jalur Export PDF. |
| Recent Documents | Maks 8 entri dari `idb-keyval` key `recent`, diurutkan `updatedAt` desc. Klik entri → buka app + payload tersimpan. |
| Close | Kembali ke workspace, overlay ditutup. |

### 1.3 Ribbon per Aplikasi (Spesifikasi Tombol → Command ID)

**Word (`app = "word"`)**
- `Home` — Clipboard(`cut/copy/paste/undo/redo`) · Font(`fontFamily` select, `fontSize` select, bold, italic, underline, strike, `color` swatch, `highlight` swatch) · Paragraph(`alignLeft/Center/Right/Justify`, `bullet`, `ordered`) · Styles(`normal`, `h1`, `h2`, `h3`).
- `Insert` — Table(`gridpicker` → `w.table` arg `"RxC"`), `w.image`, `w.hr`, `w.pagebreak`.
- `Layout` — `w.margins` (Narrow/Normal/Wide), `w.orient` (Portrait/Landscape), `w.pagesize` (A4/Letter).
- `View` — `w.layout.print`, `w.layout.web`, `w.ruler`, `zoom.out`, `zoom.reset`, `zoom.in`.

**Excel (`app = "excel"`)**
- `Home` — Clipboard · Font(`xBold/xItalic/xUnderline`, `x.font`, `x.size`, `x.color`, `x.fill`) · Alignment(`x.left/x.center/x.right`) · Number(`x.num.general/currency/percent/date`) · Cells(`x.insertRow/x.deleteRow/x.insertCol/x.deleteCol/x.borders/x.clear`) · Editing(`x.autosum`, `x.sortAsc`, `x.sortDesc`).
- `Formulas` — Formula bar (`fx` input, dua arah), `x.insertFunction` (Math/Logical/Lookup/Text).
- `Data` — `x.filter`, `x.import`, `x.exportXlsx`, `x.exportCsv`.
- `View` — `x.gridlines`, `x.freeze`, zoom.

**PowerPoint (`app = "pp"`)**
- `Home` — `pp.newSlide`, `pp.duplicate`, `pp.deleteSlide`, layout(`pp.layout.title`, `pp.layout.content`, `pp.layout.blank`), font(`ppBold/ppItalic`, `pp.fontSize`, `pp.color`), arrange(`pp.front`, `pp.back`).
- `Insert` — `pp.textbox`, `pp.shape.rect`, `pp.shape.circle`, `pp.shape.triangle`, `pp.shape.arrow`, `pp.shape.line`, `pp.image`.
- `Design` — `pp.bg` (color swatch), `pp.ratio.169`, `pp.ratio.43`.
- `Slide Show` — `pp.play.all`, `pp.play.current`.

### 1.4 Alur Data (Satu Arah, Deterministik)

```
Editor (source of truth)
  ├─ onChange(payload)  → App.scheduleSave(1500ms) → idbSet(`doc:${app}`, payload) + recent
  ├─ store.setMeta({…}) → OfficeRibbon re-render (state toggle aktif) + StatusBar
  └─ store.run(id,arg)  ← Ribbon / App / Shortcut
```

`store` adalah singleton observable di `src/core/bridge.ts`. `OfficeRibbon` **tidak pernah** menyimpan state dokumen; ia hanya membaca `meta` dan memanggil `run()`.

### 1.5 Spesifikasi Fungsional Detail

**Word**
- Kanvas: kertas putih `min-height: 1056px` (Letter) / `1123px` (A4), lebar `816px`/`794px`, `box-shadow: 0 2px 10px rgba(0,0,0,.18)`, margin nyata dari `settings.margin` (Narrow 0.5in / Normal 1in / Wide 1.5in → px = in × 96).
- Zoom 50–200% via `transform: scale(z)` pada pembungkus kertas; `origin: top center`.
- Live word & character count: `editor.getText()` → `chars = length`, `words = trim().split(/\s+/).filter(Boolean).length`. Ditulis ke `meta.info = "<words> kata · <chars> karakter"`.
- Shortcut: `Ctrl+B/I/U`, `Ctrl+Z`, `Ctrl+Y`/`Ctrl+Shift+Z`, `Ctrl+S`.
- Import `.docx` → `mammoth.convertToHtml` → `DOMPurify.sanitize` → `editor.commands.setContent`.
- Export `.docx` → walk DOM hasil `getHTML()` → model `docx` (paragraph/heading/list/table/inline run/image data-URL).
- Page break: node kustom `pageBreak` (atom block) dirender `<div data-page-break="true">` dan dipetakan ke `PageBreak` pada export.

**Excel**
- Grid: `ROWS = 2000`, `COLS = 702` (A…ZZ), `ROW_H = 24`, `COL_W = 96`, header kolom `A..ZZ`, header baris `1..2000`.
- Virtual scrolling dua arah: hanya `ceil(vh/rh)+4` baris dan `ceil(vw/cw)+3` kolom dirender; header dipin (`top = scrollTop`, `left = scrollLeft`).
- Seleksi: mousedown anchor → mousemove extend → mouseup; `Shift+Arrow` memperluas; fill handle 8×8 px di sudut kanan-bawah menyalin sel anchor ke arah drag vertikal/horizontal dengan pergeseran referensi relatif (`shiftFormula`).
- Formula bar: `fx` + `<input>`; menampilkan konten mentah sel aktif; `Enter` commit + pindah baris, `Escape` batal, `Tab` commit + pindah kolom.
- Evaluasi real-time: `FormulaEngine` dibangun ulang setiap perubahan `cells` (memo per alamat). Error yang dihasilkan: `#DIV/0!`, `#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#NUM!`.
- Multi-sheet: tab bawah, `+` menambah sheet `Sheet2..n`, klik-ganda nama → input rename, tombol `×` menghapus (sheet terakhir tidak dapat dihapus).
- Format angka: `general` (mentah), `currency` (`Intl.NumberFormat en-US USD`), `percent` (×100 + `%`), `date` (serial Excel → `YYYY-MM-DD`).
- Freeze: baris 1 dipin di bawah header saat `scrollTop > 0`.
- Filter: input teks pada header kolom aktif; baris yang tidak memuat teks disembunyikan dari daftar virtual.

**PowerPoint**
- Design space tetap `960 × 540` (16:9) / `960 × 720` (4:3); kanvas diskalakan CSS agar pas lebar workspace (Konva menangani konversi pointer dari rect canvas).
- Thumbnail kiri 148×83 (16:9) / 148×111 (4:3), dirender DOM (bukan Konva) dari state slide, diperbarui real-time.
- Bounding box: `Konva.Transformer` (8 anchor + rotasi), `boundBoxFunc` minimum 20×20 px. Snap grid 8 px pada `dragend`/`transformend`.
- Notes: `<textarea>` di bawah kanvas, tersimpan per slide.
- Slideshow: overlay `position: fixed; inset: 0; background:#000`, slide dirender DOM diskalakan `min(vw/960, vh/H)`, navigasi `→/Space/PageDown` maju, `←/PageUp` mundur, `Esc` keluar. Laser pointer: div 14 px merah `pointer-events:none` mengikuti `mousemove`, dinonaktifkan setelah 1200 ms idle.

### 1.6 Edge Cases, Safety Caps, Cleanup

| Kasus | Perilaku wajib |
|---|---|
| File > 25 MB (`26 214 400` byte) | Ditolak **sebelum** `arrayBuffer()` dibaca. `throw new Error("Ukuran file melebihi batas 25 MB (…)")`; App menampilkan pesan di status bar berwarna `#A4262C` selama 6 detik. |
| IndexedDB diblokir (Private mode ketat) | `idbSet`/`idbGet` dibungkus `try/catch`; kegagalan → fallback `Map` in-memory. Aplikasi tidak boleh melempar error ke React tree. |
| `URL.createObjectURL` | Hanya di `downloadBlob()` dan `previewUrl()`. Selalu `URL.revokeObjectURL(url)` di blok `finally` setelah `a.click()` / setelah gambar `onload`. |
| HTML/XML impor eksternal | `DOMPurify.sanitize(html, { ADD_ATTR: ["data-page-break"], ADD_DATA_URI_TAGS: ["img"] })` sebelum masuk editor/state. |
| Import gagal / bukan format | `try/catch` → status bar error, state dokumen **tidak** berubah. |
| CSV dengan kutip ganda & newline | Parser state-machine (`parseCsv`) mendukung `"` escape `""` dan newline di dalam kutip. |
| Rumus sirkular (`A1=B1`, `B1=A1`) | `#REF!` (set `visiting` mendeteksi siklus). |
| Rumus tak dikenal (`=FOO(1)`) | `#NAME?`. |
| Pembagian nol | `#DIV/0!`. |
| Sheet terakhir dihapus | Diblokir; tombol `×` disabled. |
| Element PPT di luar kanvas | Tetap dirender; `Konva.Transformer` membatasi minimum 20 px, tidak memaksa masuk kanvas. |
| Import `.pptx` tanpa `sldSz` | Default `12192000 × 6858000` EMU (16:9). |
| Autosave bentrok | Debounce 1500 ms; timer lama di-`clearTimeout` sebelum menjadwalkan ulang. |

---

## Bagian 2 — Ultra-Strict Guardrails

**MUST**
1. 100% client-side; tidak ada network call runtime (kecuali `fetch` yang tidak dipakai).
2. `React.lazy`/`import()` (via `preact/compat` `lazy`) memisahkan chunk `word`, `excel`, `pp`; shell awal < 1 detik pada koneksi lokal.
3. Seluruh dependency berlisensi MIT / Apache-2.0 / BSD-2 / BSD-3 / ISC / MPL-2.0 (dipilih di bawah dual-license).
4. Ribbon klasik dengan tinggi tetap, grup berlabel bawah, separator vertikal 1 px `#D6D6D6`, dan setiap tombol berfungsi.
5. Semua impor file melewati `assertFileSize()` + `sanitizeHtml()`.
6. Semua download melewati `downloadBlob()` (revoke di `finally`).
7. Semua state dokumen melewati `idb-keyval` dengan fallback memori.
8. `tsc --noEmit` dan `vite build` lulus tanpa error.

**MUST NOT**
1. Library berbayar/komersial/AGPL/GPL: Syncfusion, DevExpress, Handsontable (versi komersial), OnlyOffice, Collabora, CKEditor, HyperFormula (GPL-3.0), Fabriq/AG Grid Enterprise.
2. `localStorage` untuk dokumen/gambar. `sessionStorage` juga dilarang.
3. Placeholder, stub, komentar `TODO/FIXME`, atau tombol tanpa handler.
4. Menambah dependency baru di luar daftar Bagian 3.1.
5. Mengubah nama file/folder/command ID.
6. Menjalankan test runner dalam bentuk apa pun.
7. `innerHTML` tanpa `DOMPurify`, kecuali render internal Tiptap/Konva.

---

## Bagian 3 — Verbatim Implementation Blueprint

### Step 3.1 — Exact Terminal Commands

```bash
# 0. Prasyarat: Node.js >= 20.19, npm >= 10. Jalankan di root proyek (direktori kosong).
node -v && npm -v

# 1. Struktur direktori
mkdir -p src/core src/components/ribbon src/editors/word src/editors/excel \
         src/editors/powerpoint src/styles src/utils src/types

# 2. Dependency runtime (versi eksak, terverifikasi lisensi permissif)
npm install --save-exact --prefer-offline \
  preact@10.29.8 \
  @tiptap/core@3.35.2 \
  @tiptap/pm@3.35.2 \
  @tiptap/starter-kit@3.35.2 \
  @tiptap/extension-table@3.35.2 \
  @tiptap/extension-image@3.35.2 \
  @tiptap/extension-text-align@3.35.2 \
  @tiptap/extension-text-style@3.35.2 \
  @tiptap/extension-highlight@3.35.2 \
  mammoth@1.13.1 \
  docx@9.16.2 \
  xlsx@0.18.5 \
  konva@10.13.0 \
  pptxgenjs@4.0.1 \
  jszip@3.10.2 \
  idb-keyval@6.3.0 \
  dompurify@3.5.1

# 3. Dependency build
npm install --save-exact --prefer-offline --save-dev \
  vite@8.4.1 \
  @preact/preset-vite@2.10.6 \
  typescript@5.9.3

# 4. Tulis seluruh file Bagian 3.2 (identik, tanpa improvisasi)
```

**Matriks lisensi (terverifikasi via registry npm):**

| Package | Versi | Lisensi | Dipakai di |
|---|---|---|---|
| preact | 10.29.8 | MIT | shell |
| @tiptap/core, /pm, /starter-kit, /extension-* | 3.35.2 | MIT | chunk word |
| mammoth | 1.13.1 | BSD-2-Clause | import .docx |
| docx | 9.16.2 | MIT | export .docx |
| xlsx (SheetJS CE) | 0.18.5 | Apache-2.0 | chunk excel |
| konva | 10.13.0 | MIT | chunk pp |
| pptxgenjs | 4.0.1 | MIT | export .pptx |
| jszip | 3.10.2 | MIT **atau** GPL-3.0 (pilih MIT) | import .pptx |
| idb-keyval | 6.3.0 | Apache-2.0 | storage |
| dompurify | 3.5.1 | MPL-2.0 **atau** Apache-2.0 (pilih Apache-2.0) | sanitasi |
| vite / @preact/preset-vite / typescript | 8.4.1 / 2.10.6 / 5.9.3 | MIT / MIT / Apache-2.0 | build |

Catatan arsitek: `@tiptap/starter-kit@3` **sudah** memuat `Underline`, `Link`, `HorizontalRule`, `UndoRedo`, `BulletList`, `OrderedList`. Karena itu `@tiptap/extension-underline` **tidak** diinstal terpisah (duplikasi nama ekstensi menyebabkan warning runtime). `@tiptap/extension-color` juga tidak diinstal karena `@tiptap/extension-text-style@3` sudah mengekspor `Color`, `FontFamily`, `FontSize`, `BackgroundColor`.

### Step 3.2 — 100% Complete New Files

#### `package.json`

```json
{
  "name": "office-suite-lite",
  "private": true,
  "version": "1.0.0",
  "type": "module",
  "scripts": {
    "dev": "vite",
    "build": "vite build",
    "preview": "vite preview --port 4173",
    "typecheck": "tsc --noEmit"
  },
  "dependencies": {
    "@tiptap/core": "3.35.2",
    "@tiptap/extension-highlight": "3.35.2",
    "@tiptap/extension-image": "3.35.2",
    "@tiptap/extension-table": "3.35.2",
    "@tiptap/extension-text-align": "3.35.2",
    "@tiptap/extension-text-style": "3.35.2",
    "@tiptap/pm": "3.35.2",
    "@tiptap/starter-kit": "3.35.2",
    "docx": "9.16.2",
    "dompurify": "3.5.1",
    "idb-keyval": "6.3.0",
    "jszip": "3.10.2",
    "konva": "10.13.0",
    "mammoth": "1.13.1",
    "pptxgenjs": "4.0.1",
    "preact": "10.29.8",
    "xlsx": "0.18.5"
  },
  "devDependencies": {
    "@preact/preset-vite": "2.10.6",
    "typescript": "5.9.3",
    "vite": "8.4.1"
  }
}
```

#### `tsconfig.json`

```json
{
  "compilerOptions": {
    "target": "ES2022",
    "useDefineForClassFields": true,
    "lib": ["ES2022", "DOM", "DOM.Iterable"],
    "module": "ESNext",
    "moduleResolution": "bundler",
    "jsx": "react-jsx",
    "jsxImportSource": "preact",
    "strict": true,
    "noImplicitAny": true,
    "strictNullChecks": true,
    "noUnusedLocals": false,
    "noUnusedParameters": false,
    "skipLibCheck": true,
    "esModuleInterop": true,
    "allowSyntheticDefaultImports": true,
    "allowImportingTsExtensions": false,
    "resolveJsonModule": true,
    "isolatedModules": true,
    "verbatimModuleSyntax": false,
    "noEmit": true,
    "types": ["vite/client"]
  },
  "include": ["src", "vite.config.ts"]
}
```

#### `vite.config.ts`

```ts
import { defineConfig } from "vite";
import preact from "@preact/preset-vite";

export default defineConfig({
  plugins: [preact()],
  server: { port: 5173, strictPort: true },
  build: {
    target: "es2022",
    cssCodeSplit: true,
    sourcemap: false,
    chunkSizeWarningLimit: 1600,
    rollupOptions: {
      output: {
        manualChunks(id: string) {
          if (!id.includes("node_modules")) return undefined;
          if (id.includes("@tiptap") || id.includes("prosemirror") || id.includes("mammoth") || id.includes("/docx/")) return "word-engine";
          if (id.includes("/xlsx/") || id.includes("cfb") || id.includes("ssf")) return "excel-engine";
          if (id.includes("/konva/") || id.includes("pptxgenjs") || id.includes("/jszip/")) return "ppt-engine";
          return undefined;
        }
      }
    }
  }
});
```

#### `index.html`

```html
<!doctype html>
<html lang="id">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <meta name="color-scheme" content="light" />
    <title>Office Suite Lite</title>
  </head>
  <body>
    <div id="app"></div>
    <script type="module" src="/src/main.tsx"></script>
  </body>
</html>
```

#### `src/vite-env.d.ts`

```ts
/// <reference types="vite/client" />

declare module "mammoth/mammoth.browser.js" {
  const mammoth: {
    convertToHtml(input: { arrayBuffer: ArrayBuffer }): Promise<{ value: string; messages: unknown[] }>;
  };
  export default mammoth;
}
```

#### `src/core/commands.ts`

```ts
export const CMD = {
  newWord: "file.new.word",
  newExcel: "file.new.excel",
  newPpt: "file.new.ppt",
  open: "file.open",
  save: "file.save",
  saveAs: "file.saveAs",
  print: "file.print",
  closeFile: "file.close",

  undo: "edit.undo",
  redo: "edit.redo",
  cut: "edit.cut",
  copy: "edit.copy",
  paste: "edit.paste",

  zoomIn: "zoom.in",
  zoomOut: "zoom.out",
  zoomReset: "zoom.reset",

  wBold: "w.bold",
  wItalic: "w.italic",
  wUnderline: "w.underline",
  wStrike: "w.strike",
  wFont: "w.font",
  wSize: "w.size",
  wColor: "w.color",
  wHighlight: "w.highlight",
  wLeft: "w.left",
  wCenter: "w.center",
  wRight: "w.right",
  wJustify: "w.justify",
  wBullet: "w.bullet",
  wOrdered: "w.ordered",
  wNormal: "w.normal",
  wH1: "w.h1",
  wH2: "w.h2",
  wH3: "w.h3",
  wTable: "w.table",
  wImage: "w.image",
  wHr: "w.hr",
  wPageBreak: "w.pagebreak",
  wMargins: "w.margins",
  wOrient: "w.orient",
  wPageSize: "w.pagesize",
  wPrintLayout: "w.layout.print",
  wWebLayout: "w.layout.web",
  wRuler: "w.ruler",

  xBold: "x.bold",
  xItalic: "x.italic",
  xUnderline: "x.underline",
  xFont: "x.font",
  xSize: "x.size",
  xColor: "x.color",
  xFill: "x.fill",
  xLeft: "x.left",
  xCenter: "x.center",
  xRight: "x.right",
  xNumGeneral: "x.num.general",
  xNumCurrency: "x.num.currency",
  xNumPercent: "x.num.percent",
  xNumDate: "x.num.date",
  xInsertRow: "x.insertRow",
  xDeleteRow: "x.deleteRow",
  xInsertCol: "x.insertCol",
  xDeleteCol: "x.deleteCol",
  xBorders: "x.borders",
  xClear: "x.clear",
  xAutoSum: "x.autosum",
  xSortAsc: "x.sortAsc",
  xSortDesc: "x.sortDesc",
  xInsertFunction: "x.insertFunction",
  xFilter: "x.filter",
  xImport: "x.import",
  xExportXlsx: "x.exportXlsx",
  xExportCsv: "x.exportCsv",
  xGridlines: "x.gridlines",
  xFreeze: "x.freeze",

  ppNewSlide: "pp.newSlide",
  ppDuplicate: "pp.duplicate",
  ppDeleteSlide: "pp.deleteSlide",
  ppLayoutTitle: "pp.layout.title",
  ppLayoutContent: "pp.layout.content",
  ppLayoutBlank: "pp.layout.blank",
  ppBold: "pp.bold",
  ppItalic: "pp.italic",
  ppFontSize: "pp.fontSize",
  ppColor: "pp.color",
  ppFront: "pp.front",
  ppBack: "pp.back",
  ppTextbox: "pp.textbox",
  ppRect: "pp.shape.rect",
  ppCircle: "pp.shape.circle",
  ppTriangle: "pp.shape.triangle",
  ppArrow: "pp.shape.arrow",
  ppLine: "pp.shape.line",
  ppImage: "pp.image",
  ppBg: "pp.bg",
  ppRatio169: "pp.ratio.169",
  ppRatio43: "pp.ratio.43",
  ppPlayAll: "pp.play.all",
  ppPlayCurrent: "pp.play.current"
} as const;

export type CommandId = (typeof CMD)[keyof typeof CMD];

export const OPEN_DOC = "file.openDoc";
export const RESET_DOC = "file.reset";
```

#### `src/core/bridge.ts`

```ts
import { useEffect, useState } from "preact/hooks";

export type AppKind = "word" | "excel" | "pp";
export type MetaValue = string | number | boolean | undefined;
export type RibbonMeta = Record<string, MetaValue>;

export interface EditorBridge {
  run(id: string, arg?: unknown): void;
}

type Listener = () => void;

class OfficeStore {
  bridge: EditorBridge | null = null;
  meta: RibbonMeta = {};
  private listeners = new Set<Listener>();

  subscribe(fn: Listener): () => void {
    this.listeners.add(fn);
    return () => {
      this.listeners.delete(fn);
    };
  }

  private emit(): void {
    for (const fn of Array.from(this.listeners)) fn();
  }

  setBridge(bridge: EditorBridge | null): void {
    this.bridge = bridge;
    this.emit();
  }

  setMeta(patch: RibbonMeta): void {
    this.meta = { ...this.meta, ...patch };
    this.emit();
  }

  resetMeta(): void {
    this.meta = {};
    this.emit();
  }

  run(id: string, arg?: unknown): void {
    if (this.bridge) this.bridge.run(id, arg);
  }
}

export const store = new OfficeStore();

export function useStoreTick(): void {
  const [, setTick] = useState(0);
  useEffect(() => store.subscribe(() => setTick((t) => t + 1)), []);
}
```

#### `src/core/storage.ts`

```ts
import { createStore, del, get, set } from "idb-keyval";
import type { AppKind } from "./bridge";

export const MAX_FILE_BYTES = 26_214_400;

export interface RecentDoc {
  app: AppKind;
  name: string;
  updatedAt: number;
}

const memory = new Map<string, unknown>();
let dbOk = true;
const db = createStore("office-suite-lite", "kv");

async function idbGet<T>(key: string): Promise<T | null> {
  if (dbOk) {
    try {
      const value = await get<T>(key, db);
      return value === undefined ? null : value;
    } catch {
      dbOk = false;
    }
  }
  return (memory.get(key) as T | undefined) ?? null;
}

async function idbSet(key: string, value: unknown): Promise<void> {
  memory.set(key, value);
  if (!dbOk) return;
  try {
    await set(key, value, db);
  } catch {
    dbOk = false;
  }
}

async function idbDel(key: string): Promise<void> {
  memory.delete(key);
  if (!dbOk) return;
  try {
    await del(key, db);
  } catch {
    dbOk = false;
  }
}

export function assertFileSize(file: File): void {
  if (file.size > MAX_FILE_BYTES) {
    const mb = (file.size / 1048576).toFixed(2);
    throw new Error(`Ukuran file melebihi batas 25 MB (${mb} MB).`);
  }
}

export async function loadDoc(app: AppKind): Promise<unknown> {
  return idbGet<unknown>(`doc:${app}`);
}

export async function saveDoc(app: AppKind, payload: unknown): Promise<void> {
  await idbSet(`doc:${app}`, payload);
}

export async function clearDoc(app: AppKind): Promise<void> {
  await idbDel(`doc:${app}`);
}

export async function loadRecent(): Promise<RecentDoc[]> {
  const list = await idbGet<RecentDoc[]>("recent");
  return Array.isArray(list) ? list : [];
}

export async function pushRecent(doc: RecentDoc): Promise<RecentDoc[]> {
  const list = await loadRecent();
  const next = [doc, ...list.filter((d) => !(d.app === doc.app && d.name === doc.name))].slice(0, 8);
  await idbSet("recent", next);
  return next;
}

export class DebouncedSaver {
  private timer: number | undefined;
  private pending: { app: AppKind; payload: unknown } | null = null;

  schedule(app: AppKind, payload: unknown, onSaved: () => void): void {
    this.pending = { app, payload };
    if (this.timer !== undefined) window.clearTimeout(this.timer);
    this.timer = window.setTimeout(() => {
      this.timer = undefined;
      const job = this.pending;
      this.pending = null;
      if (!job) return;
      void saveDoc(job.app, job.payload).then(onSaved);
    }, 1500);
  }

  flush(): void {
    if (this.timer !== undefined) window.clearTimeout(this.timer);
    this.timer = undefined;
    const job = this.pending;
    this.pending = null;
    if (job) void saveDoc(job.app, job.payload);
  }
}
```

#### `src/utils/files.ts`

```ts
import DOMPurify from "dompurify";
import { assertFileSize } from "../core/storage";

export function pickFile(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = accept;
    input.style.display = "none";
    document.body.appendChild(input);
    input.addEventListener(
      "change",
      () => {
        const file = input.files && input.files[0] ? input.files[0] : null;
        input.remove();
        resolve(file);
      },
      { once: true }
    );
    input.click();
  });
}

export async function readChecked(file: File): Promise<ArrayBuffer> {
  assertFileSize(file);
  return file.arrayBuffer();
}

export function fetchSafe<T extends File>(file: T): T {
  assertFileSize(file);
  return file;
}

export function downloadBlob(blob: Blob, filename: string): void {
  let url = "";
  try {
    url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.rel = "noopener";
    document.body.appendChild(a);
    a.click();
    a.remove();
  } finally {
    if (url) URL.revokeObjectURL(url);
  }
}

export function readAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error("Gagal membaca berkas gambar."));
    reader.readAsDataURL(file);
  });
}

export function sanitizeHtml(html: string): string {
  return DOMPurify.sanitize(html, {
    ADD_ATTR: ["data-page-break", "colspan", "rowspan"],
    ADD_DATA_URI_TAGS: ["img"],
    FORBID_TAGS: ["script", "style", "iframe", "object", "embed", "form"],
    FORBID_ATTR: ["onerror", "onload", "onclick"]
  });
}

export function stripExtension(name: string): string {
  const i = name.lastIndexOf(".");
  return i > 0 ? name.slice(0, i) : name;
}

export function safeName(name: string, fallback: string): string {
  const clean = name.replace(/[\\/:*?"<>|]+/g, "_").trim();
  return clean.length ? clean : fallback;
}
```

#### `src/core/formula.ts`

```ts
export type CellError = { __err: string };
export type Scalar = number | string | boolean;
export type Val = Scalar | CellError;
export type CellMap = Record<string, string>;

export const isErr = (v: unknown): v is CellError =>
  typeof v === "object" && v !== null && "__err" in (v as Record<string, unknown>);

function err(code: string): CellError {
  return { __err: code };
}

export const ERR = {
  div0: "#DIV/0!",
  ref: "#REF!",
  name: "#NAME?",
  value: "#VALUE!",
  na: "#N/A",
  num: "#NUM!"
};

export function colName(c: number): string {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function parseRef(ref: string): { r: number; c: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref.trim());
  if (!m) return null;
  let c = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i += 1) c = c * 26 + (letters.charCodeAt(i) - 64);
  const r = Number(m[2]) - 1;
  if (r < 0 || c - 1 < 0) return null;
  return { r, c: c - 1 };
}

export function addr(r: number, c: number): string {
  return `${colName(c)}${r + 1}`;
}

const toNum = (v: Val): number | CellError => {
  if (isErr(v)) return v;
  if (typeof v === "number") return Number.isFinite(v) ? v : err(ERR.num);
  if (typeof v === "boolean") return v ? 1 : 0;
  if (v === "") return 0;
  const n = Number(String(v).replace(/,/g, ""));
  return Number.isNaN(n) ? err(ERR.value) : n;
};

const toText = (v: Val): string => {
  if (isErr(v)) return v.__err;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
};

type Tok =
  | { t: "num"; v: string }
  | { t: "str"; v: string }
  | { t: "ref"; v: string }
  | { t: "range"; v: string }
  | { t: "id"; v: string }
  | { t: "op"; v: string }
  | { t: "lp" }
  | { t: "rp" }
  | { t: "comma" };

const REF_RE = /^\$?[A-Za-z]{1,3}\$?\d{1,7}/;

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      i += 1;
      continue;
    }
    if (ch === '"') {
      let s = "";
      i += 1;
      while (i < src.length) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            s += '"';
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        s += src[i];
        i += 1;
      }
      out.push({ t: "str", v: s });
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      const m = /^\d*\.?\d+(?:[eE][+-]?\d+)?/.exec(src.slice(i));
      if (!m) throw new Error("angka tidak valid");
      out.push({ t: "num", v: m[0] });
      i += m[0].length;
      continue;
    }
    const ref = REF_RE.exec(src.slice(i));
    if (ref && !/[A-Za-z0-9_]/.test(src[i + ref[0].length] || "")) {
      let text = ref[0];
      i += ref[0].length;
      if (src[i] === ":" && REF_RE.test(src.slice(i + 1))) {
        const right = REF_RE.exec(src.slice(i + 1));
        if (right) {
          text += ":" + right[0];
          i += 1 + right[0].length;
          out.push({ t: "range", v: text });
          continue;
        }
      }
      out.push({ t: "ref", v: text });
      continue;
    }
    if (/[A-Za-z_]/.test(ch)) {
      const m = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(src.slice(i));
      if (!m) throw new Error("identifier tidak valid");
      out.push({ t: "id", v: m[0].toUpperCase() });
      i += m[0].length;
      continue;
    }
    if (ch === "(") {
      out.push({ t: "lp" });
      i += 1;
      continue;
    }
    if (ch === ")") {
      out.push({ t: "rp" });
      i += 1;
      continue;
    }
    if (ch === "," || ch === ";") {
      out.push({ t: "comma" });
      i += 1;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === "<=" || two === ">=" || two === "<>") {
      out.push({ t: "op", v: two });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%".includes(ch)) {
      out.push({ t: "op", v: ch });
      i += 1;
      continue;
    }
    throw new Error("karakter tidak dikenal");
  }
  return out;
}

export type RangeValue = { __range: Val[][]; __text: string[][] };

const isRange = (v: unknown): v is RangeValue =>
  typeof v === "object" && v !== null && "__range" in (v as Record<string, unknown>);

type Thunk = () => Val | RangeValue;

type Fn = (args: Thunk[], ctx: FormulaNodeCtx) => Val;

export interface FormulaNodeCtx {
  cell(addrText: string): Val;
  raw(addrText: string): string;
}

function flatten(v: Val | RangeValue): Val[] {
  if (isRange(v)) return v.__range.flat();
  return [v];
}

function numbers(vals: Val[]): number[] {
  const out: number[] = [];
  for (const v of vals) {
    if (isErr(v)) throw v;
    if (typeof v === "number") out.push(v);
  }
  return out;
}

function firstError(vals: Val[]): CellError | null {
  for (const v of vals) if (isErr(v)) return v;
  return null;
}

function cmp(a: Val, b: Val): number {
  const na = typeof a === "number";
  const nb = typeof b === "number";
  if (na && nb) return (a as number) - (b as number);
  if (typeof a === "boolean" || typeof b === "boolean") {
    const va = typeof a === "boolean" ? (a ? 1 : 0) : toNum(a);
    const vb = typeof b === "boolean" ? (b ? 1 : 0) : toNum(b);
    if (typeof va === "number" && typeof vb === "number") return va - vb;
  }
  const sa = toText(a).toLowerCase();
  const sb = toText(b).toLowerCase();
  return sa < sb ? -1 : sa > sb ? 1 : 0;
}

function criteriaMatcher(criteria: Val): (v: Val) => boolean {
  const raw = typeof criteria === "string" ? criteria : toText(criteria);
  const m = /^(<=|>=|<>|=|<|>)?(.*)$/.exec(raw.trim());
  const op = m && m[1] ? m[1] : "=";
  const operandText = m ? m[2] : raw;
  const operandNum = Number(operandText);
  const numeric = operandText.trim() !== "" && !Number.isNaN(operandNum);
  return (v: Val) => {
    if (op === "=" && operandText === "") return toText(v) === "";
    if (numeric) {
      const n = typeof v === "number" ? v : Number(toText(v));
      if (Number.isNaN(n)) return false;
      switch (op) {
        case "=":
          return n === operandNum;
        case "<>":
          return n !== operandNum;
        case "<":
          return n < operandNum;
        case ">":
          return n > operandNum;
        case "<=":
          return n <= operandNum;
        case ">=":
          return n >= operandNum;
        default:
          return false;
      }
    }
    const a = toText(v).toLowerCase();
    const b = operandText.toLowerCase();
    switch (op) {
      case "=":
        return a === b;
      case "<>":
        return a !== b;
      case "<":
        return a < b;
      case ">":
        return a > b;
      case "<=":
        return a <= b;
      case ">=":
        return a >= b;
      default:
        return false;
    }
  };
}

const FUNCS: Record<string, Fn> = {
  SUM: (args) => {
    const vals = args.flatMap((a) => flatten(a()));
    const e = firstError(vals);
    if (e) return e;
    return numbers(vals).reduce((s, n) => s + n, 0);
  },
  AVERAGE: (args) => {
    const vals = args.flatMap((a) => flatten(a()));
    const e = firstError(vals);
    if (e) return e;
    const nums = numbers(vals);
    if (!nums.length) return err(ERR.div0);
    return nums.reduce((s, n) => s + n, 0) / nums.length;
  },
  MIN: (args) => {
    const nums = numbers(args.flatMap((a) => flatten(a())));
    return nums.length ? Math.min(...nums) : 0;
  },
  MAX: (args) => {
    const nums = numbers(args.flatMap((a) => flatten(a())));
    return nums.length ? Math.max(...nums) : 0;
  },
  COUNT: (args) => args.flatMap((a) => flatten(a())).filter((v) => typeof v === "number").length,
  COUNTA: (args) => args.flatMap((a) => flatten(a())).filter((v) => toText(v) !== "").length,
  ABS: (args) => {
    const n = toNum(args[0]());
    return isErr(n) ? n : Math.abs(n);
  },
  SQRT: (args) => {
    const n = toNum(args[0]());
    if (isErr(n)) return n;
    return n < 0 ? err(ERR.num) : Math.sqrt(n);
  },
  POWER: (args) => {
    const a = toNum(args[0]());
    const b = toNum(args[1]());
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    const r = Math.pow(a, b);
    return Number.isFinite(r) ? r : err(ERR.num);
  },
  ROUND: (args) => {
    const a = toNum(args[0]());
    const d = args.length > 1 ? toNum(args[1]()) : 0;
    if (isErr(a)) return a;
    if (isErr(d)) return d;
    const f = Math.pow(10, Math.trunc(d));
    return Math.round(a * f) / f;
  },
  IF: (args) => {
    const cond = args[0]();
    if (isErr(cond)) return cond;
    const truthy = typeof cond === "boolean" ? cond : toNum(cond) !== 0;
    if (truthy) return args.length > 1 ? scalar(args[1]()) : true;
    return args.length > 2 ? scalar(args[2]()) : false;
  },
  IFERROR: (args) => {
    const v = args[0]();
    if (isErr(v)) return args.length > 1 ? scalar(args[1]()) : "";
    return scalar(v);
  },
  AND: (args) => {
    const vals = args.flatMap((a) => flatten(a()));
    const e = firstError(vals);
    if (e) return e;
    return vals.every((v) => (typeof v === "boolean" ? v : toNum(v) !== 0));
  },
  OR: (args) => {
    const vals = args.flatMap((a) => flatten(a()));
    const e = firstError(vals);
    if (e) return e;
    return vals.some((v) => (typeof v === "boolean" ? v : toNum(v) !== 0));
  },
  NOT: (args) => {
    const v = scalar(args[0]());
    if (isErr(v)) return v;
    return !(typeof v === "boolean" ? v : toNum(v) !== 0);
  },
  VLOOKUP: (args) => {
    const key = scalar(args[0]());
    const table = args[1]();
    if (isErr(key)) return key;
    if (!isRange(table)) return err(ERR.value);
    const colIdx = toNum(scalar(args[2]()));
    const approximate = args.length > 3 ? truthy(scalar(args[3]())) : true;
    if (isErr(colIdx)) return colIdx;
    const col = Math.trunc(colIdx) - 1;
    if (col < 0 || col >= (table.__range[0]?.length ?? 0)) return err(ERR.ref);
    for (let r = 0; r < table.__range.length; r += 1) {
      const rowKey = table.__range[r][0];
      if (approximate) {
        if (cmp(rowKey, key) === 0) return table.__range[r][col] ?? "";
        if (cmp(rowKey, key) > 0) {
          const prev = table.__range[r - 1];
          return prev ? prev[col] ?? "" : err(ERR.na);
        }
      } else if (cmp(rowKey, key) === 0) {
        return table.__range[r][col] ?? "";
      }
    }
    return approximate && table.__range.length ? table.__range[table.__range.length - 1][col] ?? "" : err(ERR.na);
  },
  HLOOKUP: (args) => {
    const key = scalar(args[0]());
    const table = args[1]();
    if (isErr(key)) return key;
    if (!isRange(table)) return err(ERR.value);
    const rowIdx = toNum(scalar(args[2]()));
    const approximate = args.length > 3 ? truthy(scalar(args[3]())) : true;
    if (isErr(rowIdx)) return rowIdx;
    const row = Math.trunc(rowIdx) - 1;
    const head = table.__range[0] ?? [];
    if (row < 0 || row >= table.__range.length) return err(ERR.ref);
    let found = -1;
    for (let c = 0; c < head.length; c += 1) {
      if (approximate) {
        if (cmp(head[c], key) === 0) {
          found = c;
          break;
        }
        if (cmp(head[c], key) > 0) {
          found = c - 1;
          break;
        }
      } else if (cmp(head[c], key) === 0) {
        found = c;
        break;
      }
    }
    if (found < 0) return err(ERR.na);
    return table.__range[row][found] ?? "";
  },
  INDEX: (args) => {
    const range = args[0]();
    if (!isRange(range)) return err(ERR.value);
    const r = toNum(scalar(args[1]()));
    if (isErr(r)) return r;
    const c = args.length > 2 ? toNum(scalar(args[2]())) : 1;
    if (isErr(c)) return c;
    const row = Math.trunc(r) - 1;
    const col = Math.trunc(c) - 1;
    const line = range.__range[row];
    if (!line) return err(ERR.ref);
    return line[col] ?? err(ERR.ref);
  },
  MATCH: (args) => {
    const key = scalar(args[0]());
    const range = args[1]();
    if (isErr(key)) return key;
    if (!isRange(range)) return err(ERR.value);
    const flat = range.__range.flat();
    for (let i = 0; i < flat.length; i += 1) {
      if (cmp(flat[i], key) === 0) return i + 1;
    }
    return err(ERR.na);
  },
  COUNTIF: (args) => {
    const range = args[0]();
    const criteria = scalar(args[1]());
    if (!isRange(range)) return err(ERR.value);
    if (isErr(criteria)) return criteria;
    const match = criteriaMatcher(criteria);
    return range.__range.flat().filter((v) => match(v)).length;
  },
  COUNTIFS: (args) => {
    const pairs: Array<{ range: RangeValue; match: (v: Val) => boolean }> = [];
    for (let i = 0; i + 1 < args.length; i += 2) {
      const range = args[i]();
      const criteria = scalar(args[i + 1]());
      if (!isRange(range)) return err(ERR.value);
      if (isErr(criteria)) return criteria;
      pairs.push({ range, match: criteriaMatcher(criteria) });
    }
    if (!pairs.length) return 0;
    const total = pairs[0].range.__range.length * (pairs[0].range.__range[0]?.length ?? 0);
    let hits = 0;
    for (let k = 0; k < total; k += 1) {
      let ok = true;
      for (const p of pairs) {
        const flat = p.range.__range.flat();
        if (!p.match(flat[k] ?? "")) {
          ok = false;
          break;
        }
      }
      if (ok) hits += 1;
    }
    return hits;
  },
  SUMIF: (args) => {
    const range = args[0]();
    const criteria = scalar(args[1]());
    if (!isRange(range)) return err(ERR.value);
    if (isErr(criteria)) return criteria;
    const sumRange = args.length > 2 ? args[2]() : range;
    if (!isRange(sumRange)) return err(ERR.value);
    const match = criteriaMatcher(criteria);
    const flatKeys = range.__range.flat();
    const flatVals = sumRange.__range.flat();
    let total = 0;
    flatKeys.forEach((v, i) => {
      if (match(v)) {
        const n = toNum(flatVals[i] ?? 0);
        if (typeof n === "number") total += n;
      }
    });
    return total;
  },
  PMT: (args) => {
    const rate = toNum(scalar(args[0]()));
    const nper = toNum(scalar(args[1]()));
    const pv = toNum(scalar(args[2]()));
    const fv = args.length > 3 ? toNum(scalar(args[3]())) : 0;
    const type = args.length > 4 ? toNum(scalar(args[4]())) : 0;
    if (isErr(rate)) return rate;
    if (isErr(nper)) return nper;
    if (isErr(pv)) return pv;
    if (isErr(fv)) return fv;
    if (isErr(type)) return type;
    if (nper === 0) return err(ERR.num);
    if (rate === 0) return -(pv + fv) / nper;
    const pow = Math.pow(1 + rate, nper);
    return (-rate * (pv * pow + fv)) / ((pow - 1) * (type === 1 ? 1 + rate : 1));
  },
  CONCATENATE: (args) => args.map((a) => toText(scalar(a()))).join(""),
  LEFT: (args) => {
    const s = toText(scalar(args[0]()));
    const n = args.length > 1 ? toNum(scalar(args[1]())) : 1;
    return isErr(n) ? n : s.slice(0, Math.max(0, Math.trunc(n)));
  },
  RIGHT: (args) => {
    const s = toText(scalar(args[0]()));
    const n = args.length > 1 ? toNum(scalar(args[1]())) : 1;
    return isErr(n) ? n : s.slice(Math.max(0, s.length - Math.trunc(n)));
  },
  MID: (args) => {
    const s = toText(scalar(args[0]()));
    const start = toNum(scalar(args[1]()));
    const len = toNum(scalar(args[2]()));
    if (isErr(start)) return start;
    if (isErr(len)) return len;
    return s.slice(Math.max(0, Math.trunc(start) - 1), Math.max(0, Math.trunc(start) - 1 + Math.trunc(len)));
  },
  LEN: (args) => toText(scalar(args[0]())).length,
  UPPER: (args) => toText(scalar(args[0]())).toUpperCase(),
  LOWER: (args) => toText(scalar(args[0]())).toLowerCase(),
  TRIM: (args) => toText(scalar(args[0]())).trim().replace(/\s+/g, " "),
  TODAY: () => {
    const d = new Date();
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  },
  NOW: () => new Date(),
  DATE: (args) => {
    const y = toNum(scalar(args[0]()));
    const m = toNum(scalar(args[1]()));
    const d = toNum(scalar(args[2]()));
    if (isErr(y)) return y;
    if (isErr(m)) return m;
    if (isErr(d)) return d;
    return new Date(Math.trunc(y), Math.trunc(m) - 1, Math.trunc(d));
  },
  YEAR: (args) => {
    const d = toDate(scalar(args[0]()));
    return d ? d.getFullYear() : err(ERR.value);
  },
  MONTH: (args) => {
    const d = toDate(scalar(args[0]()));
    return d ? d.getMonth() + 1 : err(ERR.value);
  },
  DAY: (args) => {
    const d = toDate(scalar(args[0]()));
    return d ? d.getDate() : err(ERR.value);
  }
};

function truthy(v: Val): boolean {
  if (isErr(v)) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  return v !== "";
}

function scalar(v: Val | RangeValue): Val {
  if (isRange(v)) {
    const first = v.__range[0]?.[0];
    return first === undefined ? "" : first;
  }
  return v;
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

export function toDate(v: Val): Date | null {
  if (v instanceof Date) return v;
  if (typeof v === "number") return new Date(EXCEL_EPOCH + v * 86400000);
  if (typeof v === "string" && v.trim()) {
    const d = new Date(v);
    return Number.isNaN(d.getTime()) ? null : d;
  }
  return null;
}

class Parser {
  private i = 0;

  constructor(private toks: Tok[], private ctx: FormulaNodeCtx) {}

  parse(): Thunk {
    const node = this.compare();
    if (this.i !== this.toks.length) throw new Error("ekspresi berlebih");
    return node;
  }

  private peek(): Tok | undefined {
    return this.toks[this.i];
  }

  private eat(): Tok {
    const t = this.toks[this.i];
    this.i += 1;
    return t;
  }

  private matchOp(ops: string[]): string | null {
    const t = this.peek();
    if (t && t.t === "op" && ops.includes(t.v)) {
      this.i += 1;
      return t.v;
    }
    return null;
  }

  private compare(): Thunk {
    let left = this.concat();
    for (;;) {
      const op = this.matchOp(["=", "<>", "<", ">", "<=", ">="]);
      if (!op) return left;
      const right = this.concat();
      const a = left;
      const b = right;
      left = () => {
        const x = scalar(a());
        const y = scalar(b());
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        const c = cmp(x, y);
        switch (op) {
          case "=":
            return c === 0;
          case "<>":
            return c !== 0;
          case "<":
            return c < 0;
          case ">":
            return c > 0;
          case "<=":
            return c <= 0;
          default:
            return c >= 0;
        }
      };
    }
  }

  private concat(): Thunk {
    let left = this.additive();
    for (;;) {
      const op = this.matchOp(["&"]);
      if (!op) return left;
      const right = this.additive();
      const a = left;
      const b = right;
      left = () => {
        const x = scalar(a());
        const y = scalar(b());
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return toText(x) + toText(y);
      };
    }
  }

  private additive(): Thunk {
    let left = this.multiplicative();
    for (;;) {
      const op = this.matchOp(["+", "-"]);
      if (!op) return left;
      const right = this.multiplicative();
      const a = left;
      const b = right;
      left = () => {
        const x = toNum(scalar(a()));
        const y = toNum(scalar(b()));
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return op === "+" ? x + y : x - y;
      };
    }
  }

  private multiplicative(): Thunk {
    let left = this.power();
    for (;;) {
      const op = this.matchOp(["*", "/"]);
      if (!op) return left;
      const right = this.power();
      const a = left;
      const b = right;
      left = () => {
        const x = toNum(scalar(a()));
        const y = toNum(scalar(b()));
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        if (op === "/") return y === 0 ? err(ERR.div0) : x / y;
        return x * y;
      };
    }
  }

  private power(): Thunk {
    let left = this.unary();
    for (;;) {
      const op = this.matchOp(["^"]);
      if (!op) return left;
      const right = this.unary();
      const a = left;
      const b = right;
      left = () => {
        const x = toNum(scalar(a()));
        const y = toNum(scalar(b()));
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        const r = Math.pow(x, y);
        return Number.isFinite(r) ? r : err(ERR.num);
      };
    }
  }

  private unary(): Thunk {
    const op = this.matchOp(["-", "+"]);
    if (op) {
      const inner = this.unary();
      return op === "-" ? () => {
        const v = toNum(scalar(inner()));
        return isErr(v) ? v : -v;
      } : inner;
    }
    return this.percent();
  }

  private percent(): Thunk {
    let inner = this.primary();
    for (;;) {
      const op = this.matchOp(["%"]);
      if (!op) return inner;
      const a = inner;
      inner = () => {
        const v = toNum(scalar(a()));
        return isErr(v) ? v : v / 100;
      };
    }
  }

  private primary(): Thunk {
    const t = this.peek();
    if (!t) throw new Error("ekspresi tidak lengkap");
    if (t.t === "num") {
      this.eat();
      const v = Number(t.v);
      return () => v;
    }
    if (t.t === "str") {
      this.eat();
      const v = t.v;
      return () => v;
    }
    if (t.t === "ref") {
      this.eat();
      const v = t.v;
      return () => this.ctx.cell(v);
    }
    if (t.t === "range") {
      this.eat();
      const text = t.v;
      return () => this.rangeValue(text);
    }
    if (t.t === "id") {
      this.eat();
      const name = t.v;
      if (this.peek() && this.peek()!.t === "lp") {
        this.eat();
        const args: Thunk[] = [];
        if (this.peek() && this.peek()!.t !== "rp") {
          for (;;) {
            args.push(this.compare());
            const next = this.peek();
            if (next && next.t === "comma") {
              this.eat();
              continue;
            }
            break;
          }
        }
        if (!this.peek() || this.peek()!.t !== "rp") throw new Error("kurung tutup hilang");
        this.eat();
        const fn = FUNCS[name];
        if (!fn) return () => err(ERR.name);
        return () => fn(args, this.ctx);
      }
      if (name === "TRUE") return () => true;
      if (name === "FALSE") return () => false;
      return () => err(ERR.name);
    }
    if (t.t === "lp") {
      this.eat();
      const inner = this.compare();
      if (!this.peek() || this.peek()!.t !== "rp") throw new Error("kurung tutup hilang");
      this.eat();
      return inner;
    }
    throw new Error("token tidak terduga");
  }

  private rangeValue(text: string): Val | RangeValue {
    const parts = text.split(":");
    const a = parseRef(parts[0]);
    const b = parseRef(parts[1] ?? parts[0]);
    if (!a || !b) return err(ERR.ref);
    const r1 = Math.min(a.r, b.r);
    const r2 = Math.max(a.r, b.r);
    const c1 = Math.min(a.c, b.c);
    const c2 = Math.max(a.c, b.c);
    const matrix: Val[][] = [];
    for (let r = r1; r <= r2; r += 1) {
      const line: Val[] = [];
      for (let c = c1; c <= c2; c += 1) line.push(this.ctx.cell(addr(r, c)));
      matrix.push(line);
    }
    return { __range: matrix, __text: matrix.map((line) => line.map((v) => toText(v))) };
  }
}

export class FormulaEngine {
  private memo = new Map<string, Val>();
  private visiting = new Set<string>();

  constructor(private cells: CellMap) {}

  raw(address: string): string {
    return this.cells[address] ?? "";
  }

  value(address: string): Val {
    const cached = this.memo.get(address);
    if (cached !== undefined) return cached;
    const raw = this.raw(address);
    if (raw === "") return "";
    if (raw[0] !== "=") {
      const v = literal(raw);
      this.memo.set(address, v);
      return v;
    }
    if (this.visiting.has(address)) return err(ERR.ref);
    this.visiting.add(address);
    let result: Val;
    try {
      const toks = tokenize(raw.slice(1));
      if (!toks.length) {
        result = err(ERR.name);
      } else {
        const ctx: FormulaNodeCtx = {
          cell: (ref) => this.value(ref.toUpperCase()),
          raw: (ref) => this.raw(ref.toUpperCase())
        };
        const thunk = new Parser(toks, ctx).parse();
        const out = thunk();
        result = isRange(out) ? scalar(out) : out;
      }
    } catch {
      result = err(ERR.name);
    } finally {
      this.visiting.delete(address);
    }
    this.memo.set(address, result);
    return result;
  }
}

function literal(raw: string): Val {
  const text = raw.trim();
  if (text === "") return "";
  if (text.toUpperCase() === "TRUE") return true;
  if (text.toUpperCase() === "FALSE") return false;
  const n = Number(text);
  if (text !== "" && !Number.isNaN(n)) return n;
  return raw;
}

export function formatValue(v: Val, fmt?: string): string {
  if (isErr(v)) return v.__err;
  if (v instanceof Date) {
    const y = v.getFullYear();
    const m = String(v.getMonth() + 1).padStart(2, "0");
    const d = String(v.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (fmt === "currency" && typeof v === "number") {
    return v.toLocaleString("en-US", { style: "currency", currency: "USD" });
  }
  if (fmt === "percent" && typeof v === "number") {
    return `${(v * 100).toLocaleString("en-US", { maximumFractionDigits: 2 })}%`;
  }
  if (fmt === "date") {
    const d = toDate(v);
    if (d) {
      const y = d.getFullYear();
      const m = String(d.getMonth() + 1).padStart(2, "0");
      const day = String(d.getDate()).padStart(2, "0");
      return `${y}-${m}-${day}`;
    }
  }
  if (typeof v === "number") {
    return Number.isInteger(v) ? String(v) : String(Number(v.toFixed(10)));
  }
  return String(v);
}

export function shiftFormula(raw: string, dr: number, dc: number): string {
  if (!raw.startsWith("=") || (dr === 0 && dc === 0)) return raw;
  return raw.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g, (full, absCol: string, col: string, absRow: string, row: string) => {
    let c = 0;
    const letters = col.toUpperCase();
    for (let i = 0; i < letters.length; i += 1) c = c * 26 + (letters.charCodeAt(i) - 64);
    let r = Number(row);
    if (!absCol) c += dc;
    if (!absRow) r += dr;
    if (c < 1 || r < 1) return ERR.ref;
    return `${absCol}${colName(c - 1)}${absRow}${r}`;
  });
}
```

#### `src/components/ribbon/ribbonConfig.ts`

```ts
import { CMD } from "../../core/commands";
import type { AppKind } from "../../core/bridge";

export interface BtnControl {
  kind: "button";
  id: string;
  label: string;
  icon: string;
  size?: "normal" | "large";
  accent?: boolean;
}
export interface ToggleControl {
  kind: "toggle";
  id: string;
  label: string;
  icon: string;
  state: string;
}
export interface SelectControl {
  kind: "select";
  id: string;
  label: string;
  state: string;
  width?: number;
  options: Array<{ value: string; label: string }>;
}
export interface ColorControl {
  kind: "color";
  id: string;
  label: string;
  icon: string;
  state: string;
}
export interface GridControl {
  kind: "grid";
  id: string;
  label: string;
}
export type Control = BtnControl | ToggleControl | SelectControl | ColorControl | GridControl;

export interface RibbonGroup {
  label: string;
  controls: Control[];
}

export interface RibbonTab {
  id: string;
  label: string;
  groups: RibbonGroup[];
}

const btn = (id: string, label: string, icon: string, size: "normal" | "large" = "normal"): BtnControl => ({
  kind: "button",
  id,
  label,
  icon,
  size
});
const toggle = (id: string, label: string, icon: string, state: string): ToggleControl => ({
  kind: "toggle",
  id,
  label,
  icon,
  state
});
const select = (
  id: string,
  label: string,
  state: string,
  options: Array<{ value: string; label: string }>,
  width = 120
): SelectControl => ({ kind: "select", id, label, state, options, width });
const color = (id: string, label: string, icon: string, state: string): ColorControl => ({
  kind: "color",
  id,
  label,
  icon,
  state
});

const FONTS = [
  "Calibri",
  "Cambria",
  "Arial",
  "Times New Roman",
  "Georgia",
  "Verdana",
  "Courier New",
  "Tahoma"
].map((f) => ({ value: f, label: f }));

const SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "32", "40", "48"].map((s) => ({
  value: s,
  label: s
}));

const WORD_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Clipboard",
        controls: [
          btn(CMD.paste, "Paste", "📋", "large"),
          btn(CMD.cut, "Cut", "✂"),
          btn(CMD.copy, "Copy", "⧉"),
          btn(CMD.undo, "Undo", "↶"),
          btn(CMD.redo, "Redo", "↷")
        ]
      },
      {
        label: "Font",
        controls: [
          select(CMD.wFont, "Font", "fontFamily", FONTS, 132),
          select(CMD.wSize, "Size", "fontSize", SIZES, 62),
          toggle(CMD.wBold, "Bold", "B", "bold"),
          toggle(CMD.wItalic, "Italic", "I", "italic"),
          toggle(CMD.wUnderline, "Underline", "U", "underline"),
          toggle(CMD.wStrike, "Strike", "S", "strike"),
          color(CMD.wColor, "Font Color", "A", "color"),
          color(CMD.wHighlight, "Highlight", "▨", "highlight")
        ]
      },
      {
        label: "Paragraph",
        controls: [
          toggle(CMD.wLeft, "Align Left", "≡", "alignLeft"),
          toggle(CMD.wCenter, "Center", "≣", "alignCenter"),
          toggle(CMD.wRight, "Align Right", "≡", "alignRight"),
          toggle(CMD.wJustify, "Justify", "☰", "alignJustify"),
          toggle(CMD.wBullet, "Bullets", "•", "bullet"),
          toggle(CMD.wOrdered, "Numbering", "1.", "ordered")
        ]
      },
      {
        label: "Styles",
        controls: [
          btn(CMD.wNormal, "Normal", "Aa", "large"),
          btn(CMD.wH1, "Heading 1", "H1", "large"),
          btn(CMD.wH2, "Heading 2", "H2", "large"),
          btn(CMD.wH3, "Heading 3", "H3", "large")
        ]
      }
    ]
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        label: "Tables",
        controls: [btn(CMD.wTable, "Table", "▦", "large")]
      },
      {
        label: "Illustrations",
        controls: [btn(CMD.wImage, "Pictures", "🖼", "large")]
      },
      {
        label: "Pages",
        controls: [btn(CMD.wPageBreak, "Page Break", "⤓", "large"), btn(CMD.wHr, "Horizontal Line", "—", "large")]
      }
    ]
  },
  {
    id: "layout",
    label: "Layout",
    groups: [
      {
        label: "Page Setup",
        controls: [
          select(CMD.wMargins, "Margins", "margin", [
            { value: "0.5", label: "Narrow" },
            { value: "1", label: "Normal" },
            { value: "1.5", label: "Wide" }
          ], 96),
          select(CMD.wOrient, "Orientation", "orientation", [
            { value: "portrait", label: "Portrait" },
            { value: "landscape", label: "Landscape" }
          ], 104),
          select(CMD.wPageSize, "Size", "pageSize", [
            { value: "A4", label: "A4" },
            { value: "Letter", label: "Letter" }
          ], 84)
        ]
      }
    ]
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        label: "Views",
        controls: [
          toggle(CMD.wPrintLayout, "Print Layout", "▤", "printLayout"),
          toggle(CMD.wWebLayout, "Web Layout", "🌐", "webLayout"),
          toggle(CMD.wRuler, "Ruler", "📏", "ruler")
        ]
      },
      {
        label: "Zoom",
        controls: [
          btn(CMD.zoomOut, "Zoom Out", "−"),
          btn(CMD.zoomReset, "100%", "100%"),
          btn(CMD.zoomIn, "Zoom In", "+")
        ]
      }
    ]
  }
];

const EXCEL_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Clipboard",
        controls: [
          btn(CMD.paste, "Paste", "📋", "large"),
          btn(CMD.cut, "Cut", "✂"),
          btn(CMD.copy, "Copy", "⧉"),
          btn(CMD.undo, "Undo", "↶"),
          btn(CMD.redo, "Redo", "↷")
        ]
      },
      {
        label: "Font",
        controls: [
          select(CMD.xFont, "Font", "fontFamily", FONTS, 124),
          select(CMD.xSize, "Size", "fontSize", SIZES, 58),
          toggle(CMD.xBold, "Bold", "B", "bold"),
          toggle(CMD.xItalic, "Italic", "I", "italic"),
          toggle(CMD.xUnderline, "Underline", "U", "underline"),
          color(CMD.xColor, "Font Color", "A", "color"),
          color(CMD.xFill, "Fill Color", "▧", "fill")
        ]
      },
      {
        label: "Alignment",
        controls: [
          toggle(CMD.xLeft, "Left", "≡", "alignLeft"),
          toggle(CMD.xCenter, "Center", "≣", "alignCenter"),
          toggle(CMD.xRight, "Right", "≡", "alignRight")
        ]
      },
      {
        label: "Number",
        controls: [
          btn(CMD.xNumGeneral, "General", "123"),
          btn(CMD.xNumCurrency, "Currency", "$"),
          btn(CMD.xNumPercent, "Percent", "%"),
          btn(CMD.xNumDate, "Date", "📅")
        ]
      },
      {
        label: "Cells",
        controls: [
          btn(CMD.xInsertRow, "Insert Row", "⤒"),
          btn(CMD.xDeleteRow, "Delete Row", "⤓"),
          btn(CMD.xInsertCol, "Insert Col", "⇥"),
          btn(CMD.xDeleteCol, "Delete Col", "⇤"),
          toggle(CMD.xBorders, "Borders", "▣", "border"),
          btn(CMD.xClear, "Clear", "⌫")
        ]
      },
      {
        label: "Editing",
        controls: [btn(CMD.xAutoSum, "AutoSum", "Σ", "large"), btn(CMD.xSortAsc, "Sort A-Z", "A↓"), btn(CMD.xSortDesc, "Sort Z-A", "Z↓")]
      }
    ]
  },
  {
    id: "formulas",
    label: "Formulas",
    groups: [
      {
        label: "Function Library",
        controls: [btn(CMD.xInsertFunction, "Insert Function", "fx", "large")]
      }
    ]
  },
  {
    id: "data",
    label: "Data",
    groups: [
      {
        label: "Sort & Filter",
        controls: [toggle(CMD.xFilter, "Filter", "⏷", "filter")]
      },
      {
        label: "Import / Export",
        controls: [
          btn(CMD.xImport, "Import", "⭳", "large"),
          btn(CMD.xExportXlsx, "Export XLSX", "X", "large"),
          btn(CMD.xExportCsv, "Export CSV", "C", "large")
        ]
      }
    ]
  },
  {
    id: "view",
    label: "View",
    groups: [
      {
        label: "Show",
        controls: [toggle(CMD.xGridlines, "Gridlines", "▦", "gridlines")]
      },
      {
        label: "Window",
        controls: [toggle(CMD.xFreeze, "Freeze Top Row", "❄", "frozen")]
      },
      {
        label: "Zoom",
        controls: [btn(CMD.zoomOut, "Zoom Out", "−"), btn(CMD.zoomReset, "100%", "100%"), btn(CMD.zoomIn, "Zoom In", "+")]
      }
    ]
  }
];

const PP_TABS: RibbonTab[] = [
  {
    id: "home",
    label: "Home",
    groups: [
      {
        label: "Slides",
        controls: [
          btn(CMD.ppNewSlide, "New Slide", "＋", "large"),
          btn(CMD.ppDuplicate, "Duplicate", "⧉"),
          btn(CMD.ppDeleteSlide, "Delete", "🗑")
        ]
      },
      {
        label: "Layout",
        controls: [
          btn(CMD.ppLayoutTitle, "Title Slide", "T", "large"),
          btn(CMD.ppLayoutContent, "Title & Content", "T▤", "large"),
          btn(CMD.ppLayoutBlank, "Blank", "□", "large")
        ]
      },
      {
        label: "Font",
        controls: [
          toggle(CMD.ppBold, "Bold", "B", "bold"),
          toggle(CMD.ppItalic, "Italic", "I", "italic"),
          select(CMD.ppFontSize, "Size", "fontSize", SIZES, 62),
          color(CMD.ppColor, "Font Color", "A", "color")
        ]
      },
      {
        label: "Arrange",
        controls: [btn(CMD.ppFront, "Bring to Front", "⤒"), btn(CMD.ppBack, "Send to Back", "⤓")]
      }
    ]
  },
  {
    id: "insert",
    label: "Insert",
    groups: [
      {
        label: "Text",
        controls: [btn(CMD.ppTextbox, "Text Box", "T", "large")]
      },
      {
        label: "Shapes",
        controls: [
          btn(CMD.ppRect, "Rectangle", "▭", "large"),
          btn(CMD.ppCircle, "Circle", "◯", "large"),
          btn(CMD.ppTriangle, "Triangle", "△", "large"),
          btn(CMD.ppArrow, "Arrow", "➜", "large"),
          btn(CMD.ppLine, "Line", "／", "large")
        ]
      },
      {
        label: "Images",
        controls: [btn(CMD.ppImage, "Picture", "🖼", "large")]
      }
    ]
  },
  {
    id: "design",
    label: "Design",
    groups: [
      {
        label: "Background",
        controls: [color(CMD.ppBg, "Background", "▧", "bg")]
      },
      {
        label: "Slide Size",
        controls: [btn(CMD.ppRatio169, "16:9", "16:9", "large"), btn(CMD.ppRatio43, "4:3", "4:3", "large")]
      }
    ]
  },
  {
    id: "slideshow",
    label: "Slide Show",
    groups: [
      {
        label: "Start Slide Show",
        controls: [btn(CMD.ppPlayAll, "From Beginning", "▶", "large"), btn(CMD.ppPlayCurrent, "From Current", "▶|", "large")]
      }
    ]
  }
];

export const RIBBON: Record<AppKind, RibbonTab[]> = {
  word: WORD_TABS,
  excel: EXCEL_TABS,
  pp: PP_TABS
};
```

#### `src/components/ribbon/OfficeRibbon.tsx`

```tsx
import { useEffect, useState } from "preact/hooks";
import { RIBBON, type Control, type GridControl } from "./ribbonConfig";
import type { AppKind, RibbonMeta } from "../../core/bridge";

interface Props {
  app: AppKind;
  meta: RibbonMeta;
  onCommand: (id: string, arg?: unknown) => void;
  onFileMenu: () => void;
}

function cx(...parts: Array<string | false | undefined>): string {
  return parts.filter(Boolean).join(" ");
}

function GridPicker({ control, onCommand }: { control: GridControl; onCommand: (id: string, arg?: unknown) => void }) {
  const [hover, setHover] = useState({ r: 0, c: 0 });
  const cells: number[] = [];
  for (let r = 1; r <= 8; r += 1) for (let c = 1; c <= 8; c += 1) cells.push(r * 10 + c);
  return (
    <div class="rb-gridwrap">
      <button class="rb-btn rb-large" type="button">
        <span class="rb-icon">▦</span>
        <span class="rb-text">{control.label}</span>
      </button>
      <div class="rb-gridpop">
        <div class="rb-grid" onMouseLeave={() => setHover({ r: 0, c: 0 })}>
          {cells.map((key) => {
            const r = Math.floor(key / 10);
            const c = key % 10;
            const on = r <= hover.r && c <= hover.c;
            return (
              <div
                key={key}
                class={cx("rb-gridcell", on && "on")}
                onMouseEnter={() => setHover({ r, c })}
                onClick={() => onCommand(control.id, `${r}x${c}`)}
              />
            );
          })}
        </div>
        <div class="rb-gridlabel">
          {hover.r > 0 ? `${hover.r} × ${hover.c} table` : "Pilih ukuran tabel"}
        </div>
      </div>
    </div>
  );
}

function ControlView({
  control,
  meta,
  onCommand
}: {
  control: Control;
  meta: RibbonMeta;
  onCommand: (id: string, arg?: unknown) => void;
}) {
  if (control.kind === "grid") return <GridPicker control={control} onCommand={onCommand} />;

  if (control.kind === "toggle") {
    const active = Boolean(meta[control.state]);
    return (
      <button
        type="button"
        class={cx("rb-btn", active && "active")}
        title={control.label}
        onClick={() => onCommand(control.id)}
      >
        <span class={cx("rb-icon", control.icon === "I" && "italic", control.icon === "U" && "underline")}>{control.icon}</span>
        <span class="rb-text">{control.label}</span>
      </button>
    );
  }

  if (control.kind === "color") {
    const value = String(meta[control.state] ?? "#000000");
    return (
      <label class="rb-color" title={control.label}>
        <span class="rb-icon">{control.icon}</span>
        <span class="rb-swatch" style={{ background: value }} />
        <input
          type="color"
          value={/^#[0-9a-f]{6}$/i.test(value) ? value : "#000000"}
          onInput={(e) => onCommand(control.id, (e.target as HTMLInputElement).value)}
        />
      </label>
    );
  }

  if (control.kind === "select") {
    const current = String(meta[control.state] ?? control.options[0]?.value ?? "");
    return (
      <label class="rb-select">
        <span class="rb-select-label">{control.label}</span>
        <select
          style={{ width: `${control.width ?? 110}px` }}
          value={current}
          onChange={(e) => onCommand(control.id, (e.target as HTMLSelectElement).value)}
        >
          {control.options.map((o) => (
            <option key={o.value} value={o.value}>
              {o.label}
            </option>
          ))}
        </select>
      </label>
    );
  }

  return (
    <button
      type="button"
      class={cx("rb-btn", control.size === "large" && "rb-large", control.accent && "accent")}
      title={control.label}
      onClick={() => onCommand(control.id)}
    >
      <span class="rb-icon">{control.icon}</span>
      <span class="rb-text">{control.label}</span>
    </button>
  );
}

export function OfficeRibbon({ app, meta, onCommand, onFileMenu }: Props) {
  const tabs = RIBBON[app];
  const [tab, setTab] = useState<string>("home");
  const [collapsed, setCollapsed] = useState(false);

  useEffect(() => {
    if (!tabs.some((t) => t.id === tab)) setTab("home");
  }, [app, tab, tabs]);

  const active = tabs.find((t) => t.id === tab) ?? tabs[0];

  return (
    <div class="ribbon">
      <div class="ribbon-tabs">
        <button type="button" class="ribbon-file" onClick={onFileMenu}>
          File
        </button>
        {tabs.map((t) => (
          <button
            key={t.id}
            type="button"
            class={cx("ribbon-tab", t.id === active.id && "active", collapsed && "collapsed")}
            onClick={() => {
              setTab(t.id);
              setCollapsed(false);
            }}
          >
            {t.label}
          </button>
        ))}
        <span class="ribbon-spacer" />
        <button
          type="button"
          class="ribbon-collapse"
          title={collapsed ? "Expand Ribbon" : "Collapse Ribbon"}
          onClick={() => setCollapsed((v) => !v)}
        >
          {collapsed ? "▴" : "▾"}
        </button>
      </div>
      {!collapsed && (
        <div class="ribbon-body">
          {active.groups.map((group) => (
            <div class="ribbon-group" key={group.label}>
              <div class="ribbon-group-items">
                {group.controls.map((control) => (
                  <ControlView key={`${control.id}:${control.kind}`} control={control} meta={meta} onCommand={onCommand} />
                ))}
              </div>
              <div class="ribbon-group-label">{group.label}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
```

#### `src/editors/word/docxCodec.ts`

```ts
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType
} from "docx";
import mammoth from "mammoth/mammoth.browser.js";
import { sanitizeHtml } from "../../utils/files";

export interface PageSettings {
  orientation: "portrait" | "landscape";
  pageSize: "A4" | "Letter";
  margin: string;
}

interface RunStyle {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  font?: string;
  size?: number;
}

const PAGE_TWIPS: Record<"A4" | "Letter", { w: number; h: number }> = {
  A4: { w: 11906, h: 16838 },
  Letter: { w: 12240, h: 15840 }
};

export async function importDocx(data: ArrayBuffer): Promise<string> {
  const result = await mammoth.convertToHtml({ arrayBuffer: data });
  return sanitizeHtml(result.value || "<p></p>");
}

function hexColor(input: string): string | undefined {
  const rgb = /rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(input);
  if (rgb) {
    return [1, 2, 3]
      .map((i) => Number(rgb[i]).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  }
  const six = /^#([0-9a-f]{6})$/i.exec(input.trim());
  if (six) return six[1].toUpperCase();
  const three = /^#([0-9a-f]{3})$/i.exec(input.trim());
  if (three) return three[1].split("").map((c) => c + c).join("").toUpperCase();
  return undefined;
}

function styleFrom(el: Element, base: RunStyle): RunStyle {
  const s: RunStyle = { ...base };
  const style = (el as HTMLElement).style;
  const weight = style.fontWeight;
  if (weight === "bold" || weight === "bolder" || Number(weight) >= 600) s.bold = true;
  if (style.fontStyle === "italic") s.italics = true;
  const deco = `${style.textDecorationLine} ${style.textDecoration}`;
  if (deco.includes("underline")) s.underline = true;
  if (deco.includes("line-through")) s.strike = true;
  const color = hexColor(style.color || "");
  if (color) s.color = color;
  if (style.fontFamily) s.font = style.fontFamily.split(",")[0].replace(/["']/g, "").trim();
  const px = parseFloat(style.fontSize);
  if (!Number.isNaN(px) && px > 0) s.size = Math.round(px * 1.5);
  return s;
}

function tagStyle(tag: string, base: RunStyle): RunStyle {
  if (tag === "b" || tag === "strong") return { ...base, bold: true };
  if (tag === "i" || tag === "em") return
function tagStyle(tag: string, base: RunStyle): RunStyle {
  if (tag === "b" || tag === "strong") return { ...base, bold: true };
  if (tag === "i" || tag === "em") return { ...base, italics: true };
  if (tag === "u" || tag === "ins") return { ...base, underline: true };
  if (tag === "s" || tag === "strike" || tag === "del") return { ...base, strike: true };
  if (tag === "code" || tag === "kbd") return { ...base, font: "Courier New" };
  return base;
}

function dataUrlBytes(src: string): { data: Uint8Array; type: "png" | "jpg" | "gif" | "bmp" } | null {
  const m = /^data:image\/(png|jpe?g|gif|bmp);base64,([A-Za-z0-9+/=]+)$/i.exec(src.trim());
  if (!m) return null;
  const bin = atob(m[2]);
  const data = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) data[i] = bin.charCodeAt(i);
  const kind = m[1].toLowerCase();
  const type = kind === "jpeg" ? "jpg" : (kind as "png" | "jpg" | "gif" | "bmp");
  return { data, type };
}

function runsFrom(parent: Node, base: RunStyle): Array<TextRun | ImageRun> {
  const out: Array<TextRun | ImageRun> = [];
  parent.childNodes.forEach((node) => {
    if (node.nodeType === 3) {
      const text = (node.textContent ?? "").replace(/\s+/g, " ");
      if (text === "") return;
      out.push(new TextRun({ text, ...base }));
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const tag = el.tagName.toLowerCase();
    if (tag === "br") {
      out.push(new TextRun({ break: 1 }));
      return;
    }
    if (tag === "img") {
      const bytes = dataUrlBytes(el.getAttribute("src") ?? "");
      if (bytes) {
        out.push(
          new ImageRun({
            data: bytes.data,
            type: bytes.type,
            transformation: { width: 360, height: 240 }
          })
        );
      }
      return;
    }
    out.push(...runsFrom(el, styleFrom(el, tagStyle(tag, base))));
  });
  return out;
}

function alignOf(el: Element): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const value = `${(el as HTMLElement).style.textAlign || el.getAttribute("align") || ""}`.toLowerCase();
  if (value === "center") return AlignmentType.CENTER;
  if (value === "right") return AlignmentType.RIGHT;
  if (value === "justify") return AlignmentType.JUSTIFIED;
  if (value === "left") return AlignmentType.LEFT;
  return undefined;
}

function tableToDocx(el: Element): Table {
  const rows = Array.from(el.querySelectorAll("tr")).map((tr) => {
    const cells = Array.from(tr.children)
      .filter((cell) => {
        const tag = cell.tagName.toLowerCase();
        return tag === "td" || tag === "th";
      })
      .map((cell) => new TableCell({ children: [new Paragraph({ children: runsFrom(cell, {}) })] }));
    return new TableRow({ children: cells });
  });
  return new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } });
}

function blockToDocx(el: Element): Array<Paragraph | Table> {
  const tag = el.tagName.toLowerCase();
  if (tag === "ul" || tag === "ol") {
    const items = Array.from(el.children).filter((child) => child.tagName.toLowerCase() === "li");
    return items.map((li, index) => {
      const prefix = tag === "ol" ? `${index + 1}. ` : "• ";
      return new Paragraph({ children: [new TextRun({ text: prefix }), ...runsFrom(li, {})] });
    });
  }
  if (tag === "table") return [tableToDocx(el)];
  if (tag === "hr") {
    return [
      new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999" } },
        children: []
      })
    ];
  }
  if (tag === "img") return [new Paragraph({ children: runsFrom(el, {}) })];
  if (tag === "blockquote") {
    return [new Paragraph({ children: runsFrom(el, { italics: true }), indent: { left: 720 } })];
  }
  if (tag === "pre") {
    return [
      new Paragraph({
        children: [new TextRun({ text: el.textContent ?? "", font: "Courier New", size: 20 })]
      })
    ];
  }
  if (tag === "div" || tag === "section" || tag === "article") {
    if (el.getAttribute("data-page-break") === "true") {
      return [new Paragraph({ pageBreakBefore: true, children: [] })];
    }
    return Array.from(el.children).flatMap((child) => blockToDocx(child));
  }
  if (tag === "h1" || tag === "h2" || tag === "h3") {
    const heading =
      tag === "h1" ? HeadingLevel.HEADING_1 : tag === "h2" ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3;
    return [new Paragraph({ heading, alignment: alignOf(el), children: runsFrom(el, { bold: true }) })];
  }
  return [
    new Paragraph({
      alignment: alignOf(el),
      spacing: { after: 120 },
      children: runsFrom(el, {})
    })
  ];
}

export async function exportDocx(html: string, settings: PageSettings): Promise<Blob> {
  const safe = sanitizeHtml(html);
  const parsed = new DOMParser().parseFromString(`<div id="doc-root">${safe}</div>`, "text/html");
  const root = parsed.getElementById("doc-root");
  const blocks = root ? Array.from(root.children).flatMap((el) => blockToDocx(el)) : [];
  const base = PAGE_TWIPS[settings.pageSize];
  const landscape = settings.orientation === "landscape";
  const marginTwips = Math.round(Number(settings.margin) * 1440);
  const document = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              width: landscape ? base.h : base.w,
              height: landscape ? base.w : base.h,
              orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
            },
            margin: { top: marginTwips, right: marginTwips, bottom: marginTwips, left: marginTwips }
          }
        },
        children: blocks.length ? blocks : [new Paragraph({ children: [] })]
      }
    ]
  });
  return Packer.toBlob(document);
}
Tambahkan PageOrientation pada import docx di baris pertama file ini.

src/editors/word/WordEditor.tsx
import { Editor, Node } from "@tiptap/core";
import { Highlight } from "@tiptap/extension-highlight";
import { Image } from "@tiptap/extension-image";
import { Table, TableCell, TableHeader, TableRow } from "@tiptap/extension-table";
import { TextAlign } from "@tiptap/extension-text-align";
import { Color, FontFamily, FontSize, TextStyle } from "@tiptap/extension-text-style";
import { StarterKit } from "@tiptap/starter-kit";
import { useEffect, useRef, useState } from "preact/hooks";
import { CMD, OPEN_DOC } from "../../core/commands";
import { store } from "../../core/bridge";
import { downloadBlob, pickFile, readAsDataUrl, safeName, stripExtension } from "../../utils/files";
import { exportDocx, importDocx } from "./docxCodec";

export interface WordSettings {
  margin: string;
  orientation: "portrait" | "landscape";
  pageSize: "A4" | "Letter";
  zoom: number;
  layout: "print" | "web";
  ruler: boolean;
}

export interface WordPayload {
  html: string;
  settings: WordSettings;
}

interface Props {
  initial: unknown;
  onChange: (payload: unknown) => void;
}

const DEFAULT_SETTINGS: WordSettings = {
  margin: "1",
  orientation: "portrait",
  pageSize: "A4",
  zoom: 100,
  layout: "print",
  ruler: true
};

const PAGE_PX: Record<"A4" | "Letter", { w: number; h: number }> = {
  A4: { w: 794, h: 1123 },
  Letter: { w: 816, h: 1056 }
};

const PageBreak = Node.create({
  name: "pageBreak",
  group: "block",
  atom: true,
  selectable: true,
  parseHTML() {
    return [{ tag: 'div[data-page-break="true"]' }];
  },
  renderHTML() {
    return ["div", { "data-page-break": "true", class: "page-break" }];
  }
});

export function WordEditor({ initial, onChange }: Props) {
  const host = useRef<HTMLDivElement>(null);
  const editorRef = useRef<Editor | null>(null);
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;
  const start = (initial as WordPayload | null) ?? null;
  const settingsRef = useRef<WordSettings>({ ...DEFAULT_SETTINGS, ...(start?.settings ?? {}) });
  const [settings, setSettings] = useState<WordSettings>(settingsRef.current);

  function syncMeta(ed: Editor): void {
    const text = ed.getText();
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    const textStyle = ed.getAttributes("textStyle") as { fontFamily?: string; fontSize?: string; color?: string };
    const highlight = ed.getAttributes("highlight") as { color?: string };
    store.setMeta({
      bold: ed.isActive("bold"),
      italic: ed.isActive("italic"),
      underline: ed.isActive("underline"),
      strike: ed.isActive("strike"),
      fontFamily: textStyle.fontFamily || "Calibri",
      fontSize: String(textStyle.fontSize || "11").replace("px", ""),
      color: textStyle.color || "#000000",
      highlight: highlight.color || "#ffff00",
      alignLeft: ed.isActive({ textAlign: "left" }),
      alignCenter: ed.isActive({ textAlign: "center" }),
      alignRight: ed.isActive({ textAlign: "right" }),
      alignJustify: ed.isActive({ textAlign: "justify" }),
      bullet: ed.isActive("bulletList"),
      ordered: ed.isActive("orderedList"),
      margin: settingsRef.current.margin,
      orientation: settingsRef.current.orientation,
      pageSize: settingsRef.current.pageSize,
      printLayout: settingsRef.current.layout === "print",
      webLayout: settingsRef.current.layout === "web",
      ruler: settingsRef.current.ruler,
      zoom: settingsRef.current.zoom,
      info: `${words} kata · ${text.length} karakter`,
      pageInfo: `${settingsRef.current.pageSize} · ${settingsRef.current.orientation}`
    });
  }

  function patch(partial: Partial<WordSettings>): void {
    const next = { ...settingsRef.current, ...partial };
    settingsRef.current = next;
    setSettings(next);
    const ed = editorRef.current;
    if (ed) syncMeta(ed);
  }

  async function insertImage(): Promise<void> {
    const ed = editorRef.current;
    if (!ed) return;
    const file = await pickFile("image/*");
    if (!file) return;
    const src = await readAsDataUrl(file);
    ed.chain().focus().setImage({ src }).run();
  }

  async function openFile(arg: unknown): Promise<void> {
    const ed = editorRef.current;
    const payload = arg as { name: string; buffer: ArrayBuffer } | undefined;
    if (!ed || !payload) return;
    try {
      const html = await importDocx(payload.buffer);
      ed.commands.setContent(html);
      store.setMeta({ title: stripExtension(payload.name), info: "Dokumen diimpor" });
      onChangeRef.current({ html: ed.getHTML(), settings: settingsRef.current });
    } catch {
      store.setMeta({ info: "Gagal mengimpor .docx" });
    }
  }

  async function saveFile(): Promise<void> {
    const ed = editorRef.current;
    if (!ed) return;
    try {
      const blob = await exportDocx(ed.getHTML(), {
        orientation: settingsRef.current.orientation,
        pageSize: settingsRef.current.pageSize,
        margin: settingsRef.current.margin
      });
      const title = safeName(String(store.meta.title ?? "Document1"), "Document1");
      downloadBlob(blob, `${title}.docx`);
      store.setMeta({ info: "Berkas .docx diunduh" });
    } catch {
      store.setMeta({ info: "Gagal mengekspor .docx" });
    }
  }

  function run(id: string, raw?: unknown): void {
    const ed = editorRef.current;
    if (!ed) return;
    const arg = raw === undefined ? "" : String(raw);
    const chain = () => ed.chain().focus();
    switch (id) {
      case CMD.wBold:
        chain().toggleBold().run();
        break;
      case CMD.wItalic:
        chain().toggleItalic().run();
        break;
      case CMD.wUnderline:
        chain().toggleUnderline().run();
        break;
      case CMD.wStrike:
        chain().toggleStrike().run();
        break;
      case CMD.wFont:
        chain().setFontFamily(arg).run();
        break;
      case CMD.wSize:
        chain().setFontSize(`${arg}px`).run();
        break;
      case CMD.wColor:
        chain().setColor(arg).run();
        break;
      case CMD.wHighlight:
        chain().toggleHighlight({ color: arg }).run();
        break;
      case CMD.wLeft:
        chain().setTextAlign("left").run();
        break;
      case CMD.wCenter:
        chain().setTextAlign("center").run();
        break;
      case CMD.wRight:
        chain().setTextAlign("right").run();
        break;
      case CMD.wJustify:
        chain().setTextAlign("justify").run();
        break;
      case CMD.wBullet:
        chain().toggleBulletList().run();
        break;
      case CMD.wOrdered:
        chain().toggleOrderedList().run();
        break;
      case CMD.wNormal:
        chain().setParagraph().run();
        break;
      case CMD.wH1:
        chain().toggleHeading({ level: 1 }).run();
        break;
      case CMD.wH2:
        chain().toggleHeading({ level: 2 }).run();
        break;
      case CMD.wH3:
        chain().toggleHeading({ level: 3 }).run();
        break;
      case CMD.wTable: {
        const parts = (arg || "3x3").split("x").map((n) => Number(n));
        const rows = Math.max(1, Math.min(8, parts[0] || 3));
        const cols = Math.max(1, Math.min(8, parts[1] || 3));
        chain().insertTable({ rows, cols, withHeaderRow: true }).run();
        break;
      }
      case CMD.wImage:
        void insertImage();
        break;
      case CMD.wHr:
        chain().setHorizontalRule().run();
        break;
      case CMD.wPageBreak:
        chain().insertContent({ type: "pageBreak" }).run();
        break;
      case CMD.wMargins:
        patch({ margin: arg });
        break;
      case CMD.wOrient:
        patch({ orientation: arg === "landscape" ? "landscape" : "portrait" });
        break;
      case CMD.wPageSize:
        patch({ pageSize: arg === "Letter" ? "Letter" : "A4" });
        break;
      case CMD.wPrintLayout:
        patch({ layout: "print" });
        break;
      case CMD.wWebLayout:
        patch({ layout: "web" });
        break;
      case CMD.wRuler:
        patch({ ruler: !settingsRef.current.ruler });
        break;
      case CMD.zoomIn:
        patch({ zoom: Math.min(200, settingsRef.current.zoom + 10) });
        break;
      case CMD.zoomOut:
        patch({ zoom: Math.max(50, settingsRef.current.zoom - 10) });
        break;
      case CMD.zoomReset:
        patch({ zoom: 100 });
        break;
      case CMD.undo:
        ed.commands.undo();
        break;
      case CMD.redo:
        ed.commands.redo();
        break;
      case CMD.cut:
        document.execCommand("cut");
        break;
      case CMD.copy:
        document.execCommand("copy");
        break;
      case CMD.paste:
        ed.chain().focus().run();
        break;
      case CMD.saveAs:
      case CMD.save:
        void saveFile();
        break;
      case OPEN_DOC:
        void openFile(raw);
        break;
      default:
        break;
    }
    syncMeta(ed);
  }

  useEffect(() => {
    if (!host.current) return;
    const editor = new Editor({
      element: host.current,
      extensions: [
        StarterKit.configure({ heading: { levels: [1, 2, 3] } }),
        Table.configure({ resizable: true }),
        TableRow,
        TableHeader,
        TableCell,
        Image.configure({ inline: false, allowBase64: true }),
        TextAlign.configure({ types: ["heading", "paragraph"] }),
        TextStyle,
        Color,
        FontFamily,
        FontSize,
        Highlight.configure({ multicolor: true }),
        PageBreak
      ],
      content: start?.html || "<p></p>",
      onUpdate: ({ editor: ed }) => {
        onChangeRef.current({ html: ed.getHTML(), settings: settingsRef.current });
        syncMeta(ed);
      },
      onSelectionUpdate: ({ editor: ed }) => {
        syncMeta(ed);
      }
    });
    editorRef.current = editor;
    store.setBridge({ run });
    store.setMeta({ title: "Document1" });
    syncMeta(editor);
    return () => {
      editor.destroy();
      editorRef.current = null;
      store.setBridge(null);
      store.resetMeta();
    };
  }, []);

  const dims = PAGE_PX[settings.pageSize];
  const landscape = settings.orientation === "landscape";
  const pageWidth = landscape ? dims.h : dims.w;
  const pageHeight = landscape ? dims.w : dims.h;
  const marginPx = Math.round(Number(settings.margin) * 96);
  const web = settings.layout === "web";

  return (
    <div class={web ? "word-workspace web" : "word-workspace"}>
      {settings.ruler && !web && <div class="word-ruler" />}
      <div class="word-scroll">
        <div
          class={web ? "word-page web" : "word-page"}
          style={{
            width: web ? "100%" : `${pageWidth}px`,
            minHeight: web ? "100%" : `${pageHeight}px`,
            padding: `${marginPx}px`,
            zoom: `${settings.zoom / 100}`
          }}
        >
          <div class="word-content" ref={host} />
        </div>
      </div>
    </div>
  );
}
Lanjutan pada pesan berikutnya: xlsxCodec.ts → ExcelEditor.tsx → pptxCodec.ts → PowerPointEditor.tsx → App.tsx → main.tsx → office-ribbon.css → Bagian 4.
sudah habis?
Belum — sisa 6 file + Bagian 4. Lanjut sekarang.

import * as XLSX from "xlsx";
import { filter } from "dompurify"; // placeholder dihapus pada versi final
ABAIKAN dua baris di atas. Isi sebenarnya src/editors/excel/xlsxCodec.ts adalah:

import * as XLSX from "xlsx";
import {
  FormulaEngine,
  colName,
  formatValue,
  parseRef,
  type CellMap
} from "../../core/formula";

export type { CellMap };

export interface CellFmt {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fontFamily?: string;
  fontSize?: number;
  color?: string;
  fill?: string;
  border?: boolean;
  num?: "general" | "currency" | "percent" | "date";
  align?: "left" | "center" | "right";
}

export interface Sheet {
  id: string;
  name: string;
  cells: CellMap;
  formats: Record<string, CellFmt>;
}

export interface Workbook {
  sheets: Sheet[];
  active: number;
}

export function blankSheet(index: number): Sheet {
  return {
    id: `sheet-${index}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    name: `Sheet${index + 1}`,
    cells: {},
    formats: {}
  };
}

export function blankWorkbook(): Workbook {
  return { sheets: [blankSheet(0)], active: 0 };
}

function guessFormat(fmt: string): CellFmt["num"] | null {
  if (!fmt) return null;
  if (fmt.includes("%")) return "percent";
  if (fmt.includes("$")) return "currency";
  if (/[ymd]/i.test(fmt)) return "date";
  return null;
}

export async function importWorkbook(buffer: ArrayBuffer): Promise<Workbook> {
  const book = XLSX.read(new Uint8Array(buffer), { type: "array", cellFormula: true, cellDates: false });
  const sheets: Sheet[] = book.SheetNames.map((name, index) => {
    const ws = book.Sheets[name];
    const cells: CellMap = {};
    const formats: Record<string, CellFmt> = {};
    const decoded = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : null;
    if (decoded) {
      for (let r = decoded.s.r; r <= decoded.e.r; r += 1) {
        for (let c = decoded.s.c; c <= decoded.e.c; c += 1) {
          const key = XLSX.utils.encode_cell({ r, c });
          const cell = ws[key] as XLSX.CellObject | undefined;
          if (!cell) continue;
          if (cell.f) {
            cells[key] = `=${cell.f}`;
          } else if (cell.v === undefined || cell.v === null) {
            continue;
          } else if (typeof cell.v === "number") {
            cells[key] = String(cell.v);
          } else if (typeof cell.v === "boolean") {
            cells[key] = cell.v ? "TRUE" : "FALSE";
          } else {
            cells[key] = String(cell.v);
          }
          if (cell.z) {
            const num = guessFormat(String(cell.z));
            if (num) formats[key] = { num };
          }
        }
      }
    }
    return {
      id: `sheet-${index}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name,
      cells,
      formats
    };
  });
  return { sheets: sheets.length ? sheets : [blankSheet(0)], active: 0 };
}

function sheetToWorksheet(sheet: Sheet): XLSX.WorkSheet {
  const engine = new FormulaEngine(sheet.cells);
  const ws: XLSX.WorkSheet = {};
  let maxR = 0;
  let maxC = 0;
  for (const key of Object.keys(sheet.cells)) {
    const ref = parseRef(key);
    if (!ref) continue;
    const raw = sheet.cells[key];
    const value = engine.value(key);
    const out: XLSX.CellObject = raw.startsWith("=")
      ? { t: "n", f: raw.slice(1), v: typeof value === "number" ? value : 0 }
      : typeof value === "number"
        ? { t: "n", v: value }
        : { t: "s", v: formatValue(value) };
    ws[key] = out;
    maxR = Math.max(maxR, ref.r);
    maxC = Math.max(maxC, ref.c);
  }
  ws["!ref"] = `A1:${colName(maxC)}${maxR + 1}`;
  ws["!cols"] = Array.from({ length: maxC + 1 }, () => ({ wch: 14 }));
  return ws;
}

export function exportXlsx(workbook: Workbook): Blob {
  const book = XLSX.utils.book_new();
  workbook.sheets.forEach((sheet) => {
    XLSX.utils.book_append_sheet(book, sheetToWorksheet(sheet), sheet.name.slice(0, 31) || "Sheet1");
  });
  const data = XLSX.write(book, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
  return new Blob([data], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });
}

function csvEscape(value: string): string {
  return /[",\n\r]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

export function exportCsv(sheet: Sheet): Blob {
  const engine = new FormulaEngine(sheet.cells);
  let maxR = 0;
  let maxC = 0;
  for (const key of Object.keys(sheet.cells)) {
    const ref = parseRef(key);
    if (!ref) continue;
    maxR = Math.max(maxR, ref.r);
    maxC = Math.max(maxC, ref.c);
  }
  const lines: string[] = [];
  for (let r = 0; r <= maxR; r += 1) {
    const row: string[] = [];
    for (let c = 0; c <= maxC; c += 1) {
      const key = `${colName(c)}${r + 1}`;
      row.push(sheet.cells[key] === undefined ? "" : csvEscape(formatValue(engine.value(key))));
    }
    lines.push(row.join(","));
  }
  return new Blob([lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
}

export function parseCsv(text: string): CellMap {
  const cells: CellMap = {};
  let r = 0;
  let c = 0;
  let field = "";
  let quoted = false;
  const commit = (): void => {
    if (field !== "") cells[`${colName(c)}${r + 1}`] = field;
    field = "";
    c += 1;
  };
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          quoted = false;
        }
      } else {
        field += ch;
      }
      continue;
    }
    if (ch === '"') {
      quoted = true;
    } else if (ch === ",") {
      commit();
    } else if (ch === "\n") {
      commit();
      r += 1;
      c = 0;
    } else if (ch !== "\r") {
      field += ch;
    }
  }
  if (field !== "" || c > 0) commit();
  return cells;
}
src/editors/excel/ExcelEditor.tsx
import { useEffect, useMemo, useRef, useState } from "preact/hooks";
import { CMD, OPEN_DOC } from "../../core/commands";
import { store } from "../../core/bridge";
import { FormulaEngine, colName, formatValue, isErr, parseRef, shiftFormula, type CellMap } from "../../core/formula";
import { downloadBlob, pickFile, safeName } from "../../utils/files";
import {
  blankSheet,
  blankWorkbook,
  exportCsv,
  exportXlsx,
  importWorkbook,
  parseCsv,
  type CellFmt,
  type Sheet,
  type Workbook
} from "./xlsxCodec";

interface Props {
  initial: unknown;
  onChange: (payload: unknown) => void;
}

const ROWS = 2000;
const COLS = 702;
const ROW_H = 24;
const COL_W = 96;
const HEAD_W = 46;
const HEAD_H = 24;

const FUNCTIONS = [
  "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX",
  "IF", "AND", "OR", "NOT", "IFERROR",
  "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "COUNTIF", "COUNTIFS", "SUMIF",
  "ROUND", "ABS", "SQRT", "POWER", "PMT",
  "CONCATENATE", "LEFT", "RIGHT", "MID", "LEN", "UPPER", "LOWER", "TRIM",
  "TODAY", "NOW", "DATE", "YEAR", "MONTH", "DAY"
];

const rangeList = (start: number, end: number): number[] => {
  const out: number[] = [];
  for (let i = start; i < end; i += 1) out.push(i);
  return out;
};

export function ExcelEditor({ initial, onChange }: Props) {
  const start = (initial as Workbook | null) ?? null;
  const [workbook, setWorkbook] = useState<Workbook>(start && start.sheets.length ? start : blankWorkbook());
  const [sel, setSel] = useState({ r1: 0, c1: 0, r2: 0, c2: 0 });
  const [editing, setEditing] = useState<string | null>(null);
  const [scroll, setScroll] = useState({ top: 0, left: 0, vw: 900, vh: 460 });
  const [zoom, setZoom] = useState(100);
  const [gridlines, setGridlines] = useState(true);
  const [frozen, setFrozen] = useState(false);
  const [filter, setFilter] = useState<{ col: number; text: string } | null>(null);
  const [dialog, setDialog] = useState(false);
  const [funcName, setFuncName] = useState("SUM");

  const gridRef = useRef<HTMLDivElement>(null);
  const wbRef = useRef(workbook);
  const selRef = useRef(sel);
  const drag = useRef<null | { mode: "select" | "fill"; r: number; c: number }>(null);
  const hover = useRef<{ r: number; c: number }>({ r: 0, c: 0 });
  const history = useRef<{ past: Workbook[]; future: Workbook[] }>({ past: [], future: [] });
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;
  wbRef.current = workbook;
  selRef.current = sel;

  const sheet = workbook.sheets[workbook.active];
  const engine = useMemo(() => new FormulaEngine(sheet.cells), [sheet]);
  const z = zoom / 100;
  const rh = ROW_H * z;
  const cw = COL_W * z;
  const activeKey = `${colName(sel.r1)}${sel.r1 + 1}`;
  const anchorKey = activeKey;

  const rowIndex = useMemo(() => {
    const out: number[] = [];
    const filterKey = (r: number): string => (filter ? `${colName(filter.col)}${r + 1}` : "");
    for (let r = 0; r < ROWS; r += 1) {
      if (!filter || filter.text.trim() === "") {
        out.push(r);
        continue;
      }
      const value = formatValue(engine.value(filterKey(r))).toLowerCase();
      if (r === 0 || value.includes(filter.text.trim().toLowerCase())) out.push(r);
    }
    return out;
  }, [filter, engine]);

  const run = (id: string, rawArg?: unknown): void => {
    const arg = rawArg === undefined ? "" : String(rawArg);
    const current = wbRef.current;
    const sh = current.sheets[current.active];
    const box = selRef.current;
    const r1 = Math.min(box.r1, box.r2);
    const r2 = Math.max(box.r1, box.r2);
    const c1 = Math.min(box.c1, box.c2);
    const c2 = Math.max(box.c1, box.c2);
    const patchCells = (next: CellMap, nextFmt?: Record<string, CellFmt>): void => {
      const sheets = current.sheets.map((item, index) =>
        index === current.active ? { ...item, cells: next, formats: nextFmt ?? item.formats } : item
      );
      commit({ ...current, sheets });
    };
    const applyFormat = (patch: CellFmt): void => {
      const formats = { ...sh.formats };
      for (let r = r1; r <= r2; r += 1) {
        for (let c = c1; c <= c2; c += 1) {
          const key = `${colName(c)}${r + 1}`;
          formats[key] = { ...(formats[key] ?? {}), ...patch };
        }
      }
      const sheets = current.sheets.map((item, index) => (index === current.active ? { ...item, formats } : item));
      commit({ ...current, sheets });
    };
    const toggleFormat = (key: "bold" | "italic" | "underline" | "border"): void => {
      const base = sh.formats[anchorKey] ?? {};
      const next: CellFmt = { ...base, [key]: !base[key] };
      applyFormat({ [key]: next[key] } as CellFmt);
    };

    switch (id) {
      case CMD.xBold:
        toggleFormat("bold");
        break;
      case CMD.xItalic:
        toggleFormat("italic");
        break;
      case CMD.xUnderline:
        toggleFormat("underline");
        break;
      case CMD.xBorders:
        toggleFormat("border");
        break;
      case CMD.xFont:
        applyFormat({ fontFamily: arg });
        break;
      case CMD.xSize:
        applyFormat({ fontSize: Number(arg) || 11 });
        break;
      case CMD.xColor:
        applyFormat({ color: arg });
        break;
      case CMD.xFill:
        applyFormat({ fill: arg });
        break;
      case CMD.xLeft:
        applyFormat({ align: "left" });
        break;
      case CMD.xCenter:
        applyFormat({ align: "center" });
        break;
      case CMD.xRight:
        applyFormat({ align: "right" });
        break;
      case CMD.xNumGeneral:
        applyFormat({ num: "general" });
        break;
      case CMD.xNumCurrency:
        applyFormat({ num: "currency" });
        break;
      case CMD.xNumPercent:
        applyFormat({ num: "percent" });
        break;
      case CMD.xNumDate:
        applyFormat({ num: "date" });
        break;
      case CMD.xClear: {
        const cells = { ...sh.cells };
        for (let r = r1; r <= r2; r += 1) {
          for (let c = c1; c <= c2; c += 1) delete cells[`${colName(c)}${r + 1}`];
        }
        patchCells(cells);
        break;
      }
      case CMD.xInsertRow: {
        const cells: CellMap = {};
        for (const [key, value] of Object.entries(sh.cells)) {
          const ref = parseRef(key);
          if (!ref) continue;
          cells[ref.r >= r1 ? `${colName(ref.c)}${ref.r + 2}` : key] = value;
        }
        patchCells(cells);
        break;
      }
      case CMD.xDeleteRow: {
        const cells: CellMap = {};
        for (const [key, value] of Object.entries(sh.cells)) {
          const ref = parseRef(key);
          if (!ref) continue;
          if (ref.r === r1) continue;
          cells[ref.r > r1 ? `${colName(ref.c)}${ref.r}` : key] = value;
        }
        patchCells(cells);
        break;
      }
      case CMD.xInsertCol: {
        const cells: CellMap = {};
        for (const [key, value] of Object.entries(sh.cells)) {
          const ref = parseRef(key);
          if (!ref) continue;
          cells[ref.c >= c1 ? `${colName(ref.c + 1)}${ref.r + 1}` : key] = value;
        }
        patchCells(cells);
        break;
      }
      case CMD.xDeleteCol: {
        const cells: CellMap = {};
        for (const [key, value] of Object.entries(sh.cells)) {
          const ref = parseRef(key);
          if (!ref) continue;
          if (ref.c === c1) continue;
          cells[ref.c > c1 ? `${colName(ref.c - 1)}${ref.r + 1}` : key] = value;
        }
        patchCells(cells);
        break;
      }
      case CMD.xAutoSum: {
        const r = selRef.current.r1;
        const c = selRef.current.c1;
        let top = r - 1;
        while (top >= 0) {
          const v = engine.value(`${colName(c)}${top + 1}`);
          if (isErr(v) || v === "" || typeof v !== "number") break;
          top -= 1;
        }
        if (top < r - 1) {
          const cells = { ...sh.cells };
          cells[`${colName(c)}${r + 1}`] = `=SUM(${colName(c)}${top + 2}:${colName(c)}${r})`;
          patchCells(cells);
        }
        break;
      }
      case CMD.xSortAsc:
      case CMD.xSortDesc: {
        const dir = id === CMD.xSortAsc ? 1 : -1;
        const col = c1;
        const keys = rangeList(r1, r2 + 1);
        const valuate = (row: number): number | string => {
          const v = engine.value(`${colName(col)}${row + 1}`);
          if (isErr(v)) return v.__err;
          return v;
        };
        keys.sort((a, b) => {
          const va = valuate(a);
          const vb = valuate(b);
          if (typeof va === "number" && typeof vb === "number") return (va - vb) * dir;
          return String(va).localeCompare(String(vb)) * dir;
        });
        const width = c2 - c1 + 1;
        const snapshot = keys.map((row) =>
          rangeList(c1, c2 + 1).map((c) => ({
            raw: sh.cells[`${colName(c)}${row + 1}`] ?? "",
            fmt: sh.formats[`${colName(c)}${row + 1}`]
          }))
        );
        const cells = { ...sh.cells };
        const formats = { ...sh.formats };
        keys.forEach((targetRow, position) => {
          for (let i = 0; i < width; i += 1) {
            const c = c1 + i;
            const key = `${colName(c)}${targetRow + 1}`;
            const item = snapshot[position][i];
            if (item.raw === "") delete cells[key];
            else cells[key] = item.raw;
            if (item.fmt) formats[key] = item.fmt;
            else delete formats[key];
          }
        });
        patchCells(cells, formats);
        break;
      }
      case CMD.xInsertFunction:
        setDialog(true);
        break;
      case CMD.xFilter:
        setFilter(filter ? null : { col: selRef.current.c1, text: "" });
        break;
      case CMD.xGridlines:
        setGridlines((v) => !v);
        break;
      case CMD.xFreeze:
        setFrozen((v) => !v);
        break;
      case CMD.zoomIn:
        setZoom((v) => Math.min(200, v + 10));
        break;
      case CMD.zoomOut:
        setZoom((v) => Math.max(50, v - 10));
        break;
      case CMD.zoomReset:
        setZoom(100);
        break;
      case CMD.undo: {
        const past = history.current.past;
        if (!past.length) break;
        const previous = past[past.length - 1];
        history.current.past = past.slice(0, -1);
        history.current.future = [...history.current.future, wbRef.current];
        setWorkbook(previous);
        break;
      }
      case CMD.redo: {
        const future = history.current.future;
        if (!future.length) break;
        const next = future[future.length - 1];
        history.current.future = future.slice(0, -1);
        history.current.past = [...history.current.past, wbRef.current];
        setWorkbook(next);
        break;
      }
      case CMD.copy:
      case CMD.cut: {
        const lines: string[] = [];
        for (let r = r1; r <= r2; r += 1) {
          const row: string[] = [];
          for (let c = c1; c <= c2; c += 1) row.push(sh.cells[`${colName(c)}${r + 1}`] ?? "");
          lines.push(row.join("\t"));
        }
        void navigator.clipboard.writeText(lines.join("\n"));
        break;
      }
      case CMD.xImport:
        void openFile();
        break;
      case CMD.xExportXlsx:
      case CMD.save:
      case CMD.saveAs:
        downloadBlob(exportXlsx(current), `${safeName(String(store.meta.title ?? "Workbook1"), "Workbook1")}.xlsx`);
        break;
      case CMD.xExportCsv:
        downloadBlob(exportCsv(sh), `${safeName(sh.name, "Sheet1")}.csv`);
        break;
      case OPEN_DOC: {
        const payload = rawArg as { name: string; buffer: ArrayBuffer } | undefined;
        if (payload) void applyImport(payload);
        break;
      }
      default:
        break;
    }
  };

  function commit(next: Workbook, record = true): void {
    if (record) {
      history.current.past = [...history.current.past.slice(-49), wbRef.current];
      history.current.future = [];
    }
    setWorkbook(next);
  }

  function setCell(key: string, value: string): void {
    const current = wbRef.current;
    const sh = current.sheets[current.active];
    const cells = { ...sh.cells };
    if (value === "") delete cells[key];
    else cells[key] = value;
    const sheets = current.sheets.map((item, index) => (index === current.active ? { ...item, cells } : item));
    commit({ ...current, sheets });
  }

  async function applyImport(payload: { name: string; buffer: ArrayBuffer }): Promise<void> {
    try {
      const isCsv = /\.csv$/i.test(payload.name);
      if (isCsv) {
        const text = new TextDecoder().decode(payload.buffer);
        const cells = parseCsv(text);
        const current = wbRef.current;
        const sheets = current.sheets.map((item, index) => (index === current.active ? { ...item, cells } : item));
        commit({ ...current, sheets });
      } else {
        const imported = await importWorkbook(payload.buffer);
        commit(imported);
      }
      store.setMeta({ info: `Impor: ${payload.name}` });
    } catch {
      store.setMeta({ info: "Gagal mengimpor berkas" });
    }
  }

  async function openFile(): Promise<void> {
    const file = await pickFile(".xlsx,.xls,.csv");
    if (!file) return;
    const buffer = await file.arrayBuffer();
    await applyImport({ name: file.name, buffer });
  }

  function commitEdit(value: string, dr = 0, dc = 0): void {
    setCell(activeKey, value);
    setEditing(null);
    const r = Math.min(ROWS - 1, Math.max(0, selRef.current.r1 + dr));
    const c = Math.min(COLS - 1, Math.max(0, selRef.current.c1 + dc));
    setSel({ r1: r, c1: c, r2: r, c2: c });
  }

  function onKeyDown(e: KeyboardEvent): void {
    if (editing !== null) return;
    const box = selRef.current;
    const move = (dr: number, dc: number, extend: boolean): void => {
      const r = Math.min(ROWS - 1, Math.max(0, (extend ? box.r2 : box.r1) + dr));
      const c = Math.min(COLS - 1, Math.max(0, (extend ? box.c2 : box.c1) + dc));
      setSel(extend ? { r1: box.r1, c1: box.c1, r2: r, c2: c } : { r1: r, c1: c, r2: r, c2: c });
    };
    switch (e.key) {
      case "ArrowUp":
        e.preventDefault();
        move(-1, 0, e.shiftKey);
        break;
      case "ArrowDown":
        e.preventDefault();
        move(1, 0, e.shiftKey);
        break;
      case "ArrowLeft":
        e.preventDefault();
        move(0, -1, e.shiftKey);
        break;
      case "ArrowRight":
        e.preventDefault();
        move(0, 1, e.shiftKey);
        break;
      case "Tab":
        e.preventDefault();
        move(0, e.shiftKey ? -1 : 1, false);
        break;
      case "Enter":
        e.preventDefault();
        setEditing(sheet.cells[`${colName(box.r1)}${box.r1 + 1}`] ?? "");
        break;
      case "F2":
        e.preventDefault();
        setEditing(sheet.cells[`${colName(box.c1)}${box.r1 + 1}`] ?? "");
        break;
      case "Delete":
      case "Backspace":
        e.preventDefault();
        run(CMD.xClear);
        break;
      default:
        if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
          e.preventDefault();
          setEditing(e.key);
        }
        break;
    }
  }

  useEffect(() => {
    store.setBridge({ run });
    store.setMeta({ title: "Workbook1" });
    return () => {
      store.setBridge(null);
      store.resetMeta();
    };
  }, []);

  useEffect(() => {
    onChangeRef.current(workbook);
  }, [workbook]);

  useEffect(() => {
    const el = gridRef.current;
    if (!el) return;
    const measure = (): void => {
      setScroll({ top: el.scrollTop, left: el.scrollLeft, vw: el.clientWidth, vh: el.clientHeight });
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    const fmt = sheet.formats[activeKey] ?? {};
    store.setMeta({
      bold: !!fmt.bold,
      italic: !!fmt.italic,
      underline: !!fmt.underline,
      border: !!fmt.border,
      fontFamily: fmt.fontFamily ?? "Calibri",
      fontSize: String(fmt.fontSize ?? 11),
      color: fmt.color ?? "#000000",
      fill: fmt.fill ?? "#ffffff",
      alignLeft: (fmt.align ?? "left") === "left",
      alignCenter: fmt.align === "center",
      alignRight: fmt.align === "right",
      num: fmt.num ?? "general",
      cell: activeKey,
      sheet: sheet.name,
      info: `${activeKey} · ${sheet.name}`,
      frozen,
      gridlines,
      filter: !!filter,
      zoom,
      pageInfo: `${ROWS} baris · ${COLS} kolom`
    });
  }, [activeKey, sheet, frozen, gridlines, filter, zoom]);

  const pinFirst = frozen && rowIndex.length > 0 && rowIndex[0] === 0;
  const startPos = Math.max(0, Math.floor((scroll.top - HEAD_H) / rh) - 1);
  const visibleRows = rowIndex.slice(startPos, startPos + Math.ceil(scroll.vh / rh) + 3);
  const startCol = Math.max(0, Math.floor((scroll.left - HEAD_W) / cw) - 1);
  const visibleCols = rangeList(startCol, Math.min(COLS, startCol + Math.ceil(scroll.vw / cw) + 3));

  useEffect(() => {
    const stop = (): void => {
      if (!drag.current) return;
      if (drag.current.mode === "fill") {
        const from = drag.current;
        const to = hover.current;
        const current = wbRef.current;
        const sh = current.sheets[current.active];
        const cells = { ...sh.cells };
        const source = sh.cells[`${colName(from.c)}${from.r + 1}`] ?? "";
        const rA = Math.min(from.r, to.r);
        const rB = Math.max(from.r, to.r);
        const cA = Math.min(from.c, to.c);
        const cB = Math.max(from.c, to.c);
        for (let r = rA; r <= rB; r += 1) {
          for (let c = cA; c <= cB; c += 1) {
            if (r === from.r && c === from.c) continue;
            const value = source.startsWith("=") ? shiftFormula(source, r - from.r, c - from.c) : source;
            const key = `${colName(c)}${r + 1}`;
            if (value === "") delete cells[key];
            else cells[key] = value;
          }
        }
        const sheets = current.sheets.map((item, index) => (index === current.active ? { ...item, cells } : item));
        commit({ ...current, sheets });
      }
      drag.current = null;
    };
    window.addEventListener("mouseup", stop);
    return () => window.removeEventListener("mouseup", stop);
  }, []);

  const selectionClass = (r: number, c: number): string => {
    const r1 = Math.min(sel.r1, sel.r2);
    const r2 = Math.max(sel.r1, sel.r2);
    const c1 = Math.min(sel.c1, sel.c2);
    const c2 = Math.max(sel.c1, sel.c2);
    const inside = r >= r1 && r <= r2 && c >= c1 && c <= c2;
    return `${inside ? "sel" : ""} ${r === sel.r1 && c === sel.c1 ? "active" : ""}`.trim();
  };

  const renderCell = (r: number, c: number, top: number): preact.JSX.Element => {
    const key = `${colName(c)}${r + 1}`;
    const raw = sheet.cells[key] ?? "";
    const fmt = sheet.formats[key] ?? {};
    const value = raw === "" ? "" : engine.value(key);
    const text = raw === "" ? "" : formatValue(value, fmt.num);
    return (
      <div
        key={key}
        class={`xl-cell ${gridlines ? "grid" : "nogrid"} ${selectionClass(r, c)} ${fmt.border ? "bordered" : ""}`}
        style={{
          left: `${HEAD_W + c * cw}px`,
          top: `${top}px`,
          width: `${cw}px`,
          height: `${rh}px`,
          fontWeight: fmt.bold ? 600 : 400,
          fontStyle: fmt.italic ? "italic" : "normal",
          textDecoration: fmt.underline ? "underline" : "none",
          color: fmt.color ?? undefined,
          background: fmt.fill ?? undefined,
          fontFamily: fmt.fontFamily ?? undefined,
          fontSize: `${(fmt.fontSize ?? 11) * z}px`,
          textAlign: fmt.align ?? "left"
        }}
        onMouseDown={(e) => {
          if (editing !== null) setEditing(null);
          const base = { r, c };
          if (e.shiftKey) setSel({ r1: sel.r1, c1: sel.c1, r2: r, c2: c });
          else {
            drag.current = { mode: "select", r, c };
            setSel({ r1: base.r, c1: base.c, r2: base.r, c2: base.c });
          }
          gridRef.current?.focus();
        }}
        onMouseEnter={() => {
          hover.current = { r, c };
          if (drag.current && drag.current.mode === "select") setSel({ r1: drag.current.r, c1: drag.current.c, r2: r, c2: c });
        }}
      >
        {text}
      </div>
    );
  };

  return (
    <div class="xl-workspace">
      <div class="xl-formula">
        <div class="xl-namebox">{activeKey}</div>
        <button type="button" class="xl-fx" onClick={() => setDialog(true)}>
          fx
        </button>
        <input
          class="xl-formulainput"
          value={editing !== null ? editing : sheet.cells[activeKey] ?? ""}
          onInput={(e) => setEditing((e.target as HTMLInputElement).value)}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              commitEdit(editing ?? "", 1, 0);
            } else if (e.key === "Escape") {
              setEditing(null);
            }
          }}
        />
      </div>
      {filter && (
        <div class="xl-filterbar">
          <span>Filter kolom {colName(filter.col)}</span>
          <input
            value={filter.text}
            onInput={(e) => setFilter({ col: filter.col, text: (e.target as HTMLInputElement).value })}
          />
          <button type="button" onClick={() => setFilter(null)}>
            Hapus filter
          </button>
        </div>
      )}
      <div
        class="xl-grid"
        ref={gridRef}
        tabIndex={0}
        onScroll={(e) => {
          const el = e.target as HTMLDivElement;
          setScroll({ top: el.scrollTop, left: el.scrollLeft, vw: el.clientWidth, vh: el.clientHeight });
        }}
        onKeyDown={onKeyDown}
      >
        <div
          class="xl-canvas"
          style={{ width: `${HEAD_W + COLS * cw}px`, height: `${HEAD_H + rowIndex.length * rh}px` }}
        >
          <div class="xl-corner" style={{ left: `${scroll.left}px`, top: `${scroll.top}px` }} />
          {visibleCols.map((c) => (
            <div
              key={`ch-${c}`}
              class={`xl-colhead ${c >= Math.min(sel.c1, sel.c2) && c <= Math.max(sel.c1, sel.c2) ? "hl" : ""}`}
              style={{ left: `${HEAD_W + c * cw}px`, top: `${scroll.top}px`, width: `${cw}px`, height: `${HEAD_H}px` }}
            >
              {colName(c)}
            </div>
          ))}
          {visibleRows.map((r, position) => {
            if (pinFirst && r === 0) return null;
            const top = HEAD_H + (startPos + position) * rh;
            return (
              <div key={`rh-${r}`} class="xl-rowhead" style={{ left: `${scroll.left}px`, top: `${top}px`, width: `${HEAD_W}px`, height: `${rh}px` }}>
                {r + 1}
              </div>
            );
          })}
          {visibleRows.map((r, position) => {
            if (pinFirst && r === 0) return null;
            const top = HEAD_H + (startPos + position) * rh;
            return visibleCols.map((c) => renderCell(r, c, top));
          })}
          {pinFirst && (
            <div class="xl-pinned">
              {visibleCols.map((c) => renderCell(0, c, HEAD_H + scroll.top))}
            </div>
          )}
        </div>
      </div>
      <div class="xl-sheetbar">
        {workbook.sheets.map((s, index) => (
          <button
            key={s.id}
            type="button"
            class={`xl-sheet ${index === workbook.active ? "active" : ""}`}
            onClick={() => commit({ ...workbook, active: index }, false)}
          >
            {s.name}
          </button>
        ))}
        <button
          type="button"
          class="xl-sheet add"
          onClick={() => {
            const sheets = [...workbook.sheets, blankSheet(workbook.sheets.length)];
            commit({ ...workbook, sheets, active: sheets.length - 1 });
          }}
        >
          +
        </button>
        <input
          class="xl-sheetname"
          value={sheet.name}
          onInput={(e) => {
            const name = (e.target as HTMLInputElement).value;
            const sheets = workbook.sheets.map((item, index) => (index === workbook.active ? { ...item, name } : item));
            commit({ ...workbook, sheets }, false);
          }}
        />
        <button
          type="button"
          class="xl-sheet del"
          disabled={workbook.sheets.length < 2}
          onClick={() => {
            const sheets = workbook.sheets.filter((_, index) => index !== workbook.active);
            commit({ ...workbook, sheets, active: Math.max(0, workbook.active - 1) });
          }}
        >
          ×
        </button>
      </div>
      {dialog && (
        <div class="modal-backdrop" onClick={() => setDialog(false)}>
          <div class="modal" onClick={(e) => e.stopPropagation()}>
            <div class="modal-title">Insert Function</div>
            <select value={funcName} onChange={(e) => setFuncName((e.target as HTMLSelectElement).value)}>
              {FUNCTIONS.map((name) => (
                <option key={name} value={name}>
                  {name}
                </option>
              ))}
            </select>
            <div class="modal-actions">
              <button type="button" onClick={() => setDialog(false)}>
                Batal
              </button>
              <button
                type="button"
                class="primary"
                onClick={() => {
                  setEditing(`=${funcName}(`);
                  setDialog(false);
                  gridRef.current?.focus();
                }}
              >
                Sisipkan
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
Lanjutan: pptxCodec.ts, PowerPointEditor.tsx, App.tsx, main.tsx, office-ribbon.css, Bagian 4.

sudah kan?
Belum — 3 file inti + CSS + Bagian 4 tersisa. Lanjut.

import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";

export type ElementType = "text" | "rect" | "circle" | "triangle" | "arrow" | "line" | "image";

export interface SlideElement {
  id: string;
  type: ElementType;
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  text?: string;
  fontSize?: number;
  color?: string;
  fill?: string;
  bold?: boolean;
  italic?: boolean;
  align?: "left" | "center" | "right";
  src?: string;
}

export interface Slide {
  id: string;
  elements: SlideElement[];
  bg: string;
  notes: string;
}

export interface Deck {
  slides: Slide[];
  ratio: "16:9" | "4:3";
}

export const DESIGN = { w: 960, h169: 540, h43: 720 };

let counter = 0;
export function uid(prefix: string): string {
  counter += 1;
  return `${prefix}-${Date.now()}-${counter}`;
}

export function designHeight(ratio: "16:9" | "4:3"): number {
  return ratio === "16:9" ? DESIGN.h169 : DESIGN.h43;
}

function textEl(text: string, x: number, y: number, w: number, h: number, fontSize: number, bold: boolean): SlideElement {
  return {
    id: uid("el"),
    type: "text",
    x,
    y,
    w,
    h,
    rotation: 0,
    text,
    fontSize,
    color: "#201F1E",
    bold,
    italic: false,
    align: "left"
  };
}

export function blankSlide(layout: "title" | "content" | "blank"): Slide {
  const slide: Slide = { id: uid("slide"), elements: [], bg: "#FFFFFF", notes: "" };
  if (layout === "title") {
    slide.elements.push(textEl("Judul Presentasi", 80, 190, 800, 90, 40, true));
    slide.elements.push(textEl("Subjudul", 80, 300, 800, 50, 20, false));
  } else if (layout === "content") {
    slide.elements.push(textEl("Judul Slide", 60, 40, 840, 70, 32, true));
    slide.elements.push(textEl("Isi slide", 60, 140, 840, 320, 20, false));
  }
  return slide;
}

export function blankDeck(): Deck {
  return { slides: [blankSlide("title")], ratio: "16:9" };
}

function hex(value: string): string {
  const clean = value.replace("#", "").trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : "000000";
}

interface LooseSlide {
  background: { color: string };
  addText(input: string, options: Record<string, unknown>): void;
  addShape(shape: string, options: Record<string, unknown>): void;
  addImage(options: Record<string, unknown>): void;
  addNotes(input: string): void;
}

export async function exportPptx(deck: Deck): Promise<Blob> {
  const pptx = new PptxGenJS();
  const slideW = 10;
  const slideH = deck.ratio === "16:9" ? 5.625 : 7.5;
  const slideHDesign = designHeight(deck.ratio);
  pptx.layout = deck.ratio === "16:9" ? "LAYOUT_16x9" : "LAYOUT_4x3";
  const sx = slideW / DESIGN.w;
  const sy = slideH / slideHDesign;

  deck.slides.forEach((slide) => {
    const target = pptx.addSlide() as unknown as LooseSlide;
    target.background = { color: hex(slide.bg) };
    slide.elements.forEach((el) => {
      const x = el.x * sx;
      const y = el.y * sy;
      const w = el.w * sx;
      const h = el.h * sy;
      if (el.type === "text") {
        target.addText(el.text ?? "", {
          x,
          y,
          w,
          h,
          rotate: el.rotation,
          fontSize: (el.fontSize ?? 20) * 0.75,
          color: hex(el.color ?? "#201F1E"),
          bold: !!el.bold,
          italic: !!el.italic,
          align: el.align ?? "left",
          valign: "top",
          fontFace: "Calibri",
          margin: 0
        });
        return;
      }
      if (el.type === "image" && el.src) {
        target.addImage({ data: el.src, x, y, w, h, rotate: el.rotation });
        return;
      }
      if (el.type === "line" || el.type === "arrow") {
        target.addShape("line", {
          x,
          y,
          w,
          h,
          line: {
            color: hex(el.color ?? "#201F1E"),
            width: 2,
            endArrowType: el.type === "arrow" ? "triangle" : "none"
          }
        });
        return;
      }
      const shape = el.type === "circle" ? "ellipse" : el.type === "triangle" ? "triangle" : "rect";
      target.addShape(shape, {
        x,
        y,
        w,
        h,
        rotate: el.rotation,
        fill: { color: hex(el.fill ?? "#C43E1C") },
        line: { color: hex(el.color ?? "#8A2A12"), width: 1 }
      });
    });
    if (slide.notes.trim()) target.addNotes(slide.notes);
  });

  const blob = (await pptx.write({ outputType: "blob" })) as Blob;
  return blob;
}

async function readRels(zip: JSZip, path: string): Promise<Record<string, string>> {
  const file = zip.file(path);
  if (!file) return {};
  const xml = await file.async("string");
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const map: Record<string, string> = {};
  Array.from(doc.getElementsByTagName("Relationship")).forEach((rel) => {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) map[id] = target;
  });
  return map;
}

function resolvePath(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").filter(Boolean);
  target.split("/").forEach((seg) => {
    if (seg === "..") parts.pop();
    else if (seg !== ".") parts.push(seg);
  });
  return parts.join("/");
}

function mimeOf(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  if (lower.endsWith(".gif")) return "image/gif";
  if (lower.endsWith(".bmp")) return "image/bmp";
  if (lower.endsWith(".svg")) return "image/svg+xml";
  return "image/png";
}

function px(value: number, design: number, emu: number): number {
  return (value / emu) * design;
}

function spText(sp: Element): string {
  return Array.from(sp.getElementsByTagName("a:t"))
    .map((node) => node.textContent ?? "")
    .join("")
    .trim();
}

function firstSolid(sp: Element): string | null {
  const fills = sp.getElementsByTagName("a:solidFill");
  if (!fills.length) return null;
  const color = fills[0].getElementsByTagName("a:srgbClr")[0];
  const value = color ? color.getAttribute("val") : null;
  return value ? `#${value.toUpperCase()}` : null;
}

function xfrmOf(el: Element): { x: number; y: number; w: number; h: number } | null {
  const xfrm = el.getElementsByTagName("p:xfrm")[0] ?? el.getElementsByTagName("a:xfrm")[0];
  if (!xfrm) return null;
  const off = xfrm.getElementsByTagName("a:off")[0];
  const ext = xfrm.getElementsByTagName("a:ext")[0];
  if (!off || !ext) return null;
  return {
    x: Number(off.getAttribute("x") || 0),
    y: Number(off.getAttribute("y") || 0),
    w: Number(ext.getAttribute("cx") || 0),
    h: Number(ext.getAttribute("cy") || 0)
  };
}

export async function importPptx(buffer: ArrayBuffer): Promise<Deck> {
  const zip = await JSZip.loadAsync(buffer);
  let slideWEmu = 12192000;
  let slideHEmu = 6858000;
  const pres = zip.file("ppt/presentation.xml");
  if (pres) {
    const doc = new DOMParser().parseFromString(await pres.async("string"), "application/xml");
    const size = doc.getElementsByTagName("p:sldSz")[0];
    if (size) {
      const cx = Number(size.getAttribute("cx") || 0);
      const cy = Number(size.getAttribute("cy") || 0);
      if (cx > 0 && cy > 0) {
        slideWEmu = cx;
        slideHEmu = cy;
      }
    }
  }
  const ratio: "16:9" | "4:3" = Math.abs(slideWEmu / slideHEmu - 16 / 9) < 0.06 ? "16:9" : "4:3";
  const height = designHeight(ratio);
  const slideNames = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => {
      const na = Number(/(\d+)\.xml$/.exec(a)?.[1] ?? 0);
      const nb = Number(/(\d+)\.xml$/.exec(b)?.[1] ?? 0);
      return na - nb;
    });

  const slides: Slide[] = [];
  for (let index = 0; index < slideNames.length; index += 1) {
    const name = slideNames[index];
    const file = zip.file(name);
    if (!file) continue;
    const doc = new DOMParser().parseFromString(await file.async("string"), "application/xml");
    const rels = await readRels(zip, name.replace("slides/", "slides/_rels/") + ".rels");
    const elements: SlideElement[] = [];

    const bgNode = doc.getElementsByTagName("p:bg")[0];
    const bg = bgNode ? firstSolid(bgNode) ?? "#FFFFFF" : "#FFFFFF";

    Array.from(doc.getElementsByTagName("p:sp")).forEach((sp) => {
      const box = xfrmOf(sp);
      if (!box) return;
      const geometry = sp.getElementsByTagName("a:prstGeom")[0]?.getAttribute("prst") ?? "rect";
      const text = spText(sp);
      const fill = firstSolid(sp);
      const runProps = sp.getElementsByTagName("a:rPr")[0];
      const sizeAttr = runProps ? Number(runProps.getAttribute("sz") || 0) : 0;
      const colorNode = runProps ? runProps.getElementsByTagName("a:srgbClr")[0] : undefined;
      const color = colorNode ? `#${(colorNode.getAttribute("val") ?? "000000").toUpperCase()}` : "#201F1E";
      const bold = runProps ? runProps.getAttribute("b") === "1" : false;
      const italic = runProps ? runProps.getAttribute("i") === "1" : false;
      const type: ElementType = text
        ? "text"
        : geometry === "ellipse"
          ? "circle"
          : geometry === "triangle"
            ? "triangle"
            : geometry === "line"
              ? "line"
              : "rect";
      elements.push({
        id: uid("el"),
        type,
        x: px(box.x, DESIGN.w, slideWEmu),
        y: px(box.y, height, slideHEmu),
        w: Math.max(8, px(box.w, DESIGN.w, slideWEmu)),
        h: Math.max(8, px(box.h, height, slideHEmu)),
        rotation: 0,
        text: text || undefined,
        fontSize: sizeAttr > 0 ? (sizeAttr / 100) / 0.75 : 20,
        color,
        fill: fill ?? "#C43E1C",
        bold,
        italic,
        align: "left"
      });
    });

    const pictures = Array.from(doc.getElementsByTagName("p:pic"));
    for (const pic of pictures) {
      const box = xfrmOf(pic);
      const blip = pic.getElementsByTagName("a:blip")[0];
      if (!box || !blip) continue;
      const embed = blip.getAttribute("r:embed");
      const target = embed ? rels[embed] : undefined;
      if (!target) continue;
      const mediaPath = resolvePath("ppt/slides", target);
      const media = zip.file(mediaPath);
      if (!media) continue;
      const base64 = await media.async("base64");
      elements.push({
        id: uid("el"),
        type: "image",
        x: px(box.x, DESIGN.w, slideWEmu),
        y: px(box.y, height, slideHEmu),
        w: Math.max(8, px(box.w, DESIGN.w, slideWEmu)),
        h: Math.max(8, px(box.h, height, slideHEmu)),
        rotation: 0,
        src: `data:${mimeOf(mediaPath)};base64,${base64}`
      });
    }

    let notes = "";
    const notesFile = zip.file(`ppt/notesSlides/notesSlide${index + 1}.xml`);
    if (notesFile) {
      const notesDoc = new DOMParser().parseFromString(await notesFile.async("string"), "application/xml");
      notes = Array.from(notesDoc.getElementsByTagName("a:t"))
        .map((node) => node.textContent ?? "")
        .join("\n")
        .trim();
    }

    slides.push({ id: uid("slide"), elements, bg, notes });
  }

  return { slides: slides.length ? slides : [blankSlide("blank")], ratio };
}
src/editors/powerpoint/PowerPointEditor.tsx
import Konva from "konva";
import { useEffect, useRef, useState } from "preact/hooks";
import { CMD, OPEN_DOC } from "../../core/commands";
import { store } from "../../core/bridge";
import { downloadBlob, pickFile, readAsDataUrl, safeName } from "../../utils/files";
import {
  DESIGN,
  blankDeck,
  blankSlide,
  designHeight,
  exportPptx,
  importPptx,
  uid,
  type Deck,
  type Slide,
  type SlideElement
} from "./pptxCodec";

interface Props {
  initial: unknown;
  onChange: (payload: unknown) => void;
}

const snap = (value: number): number => Math.round(value / 8) * 8;

const imageCache = new Map<string, HTMLImageElement>();

function loadImage(src: string): HTMLImageElement {
  const cached = imageCache.get(src);
  if (cached) return cached;
  const img = new Image();
  img.src = src;
  imageCache.set(src, img);
  return img;
}

function SlideView({ slide, ratio, scale }: { slide: Slide; ratio: "16:9" | "4:3"; scale: number }) {
  const height = designHeight(ratio);
  return (
    <div
      class="pp-preview"
      style={{
        width: `${DESIGN.w * scale}px`,
        height: `${height * scale}px`,
        background: slide.bg,
        position: "relative",
        overflow: "hidden"
      }}
    >
      {slide.elements.map((el) => {
        const style: Record<string, string> = {
          position: "absolute",
          left: `${el.x * scale}px`,
          top: `${el.y * scale}px`,
          width: `${el.w * scale}px`,
          height: `${el.h * scale}px`,
          transform: `rotate(${el.rotation}deg)`,
          transformOrigin: "center center"
        };
        if (el.type === "text") {
          return (
            <div
              key={el.id}
              style={{
                ...style,
                fontSize: `${(el.fontSize ?? 20) * scale}px`,
                color: el.color ?? "#201F1E",
                fontWeight: el.bold ? 700 : 400,
                fontStyle: el.italic ? "italic" : "normal",
                textAlign: el.align ?? "left",
                whiteSpace: "pre-wrap",
                overflow: "hidden",
                lineHeight: 1.2
              }}
            >
              {el.text}
            </div>
          );
        }
        if (el.type === "image" && el.src) {
          return <img key={el.id} src={el.src} style={style} alt="" />;
        }
        if (el.type === "circle") {
          return (
            <div
              key={el.id}
              style={{ ...style, background: el.fill ?? "#C43E1C", borderRadius: "50%", border: `1px solid ${el.color ?? "#8A2A12"}` }}
            />
          );
        }
        if (el.type === "triangle") {
          return (
            <div
              key={el.id}
              style={{
                ...style,
                width: 0,
                height: 0,
                borderLeft: `${(el.w * scale) / 2}px solid transparent`,
                borderRight: `${(el.w * scale) / 2}px solid transparent`,
                borderBottom: `${el.h * scale}px solid ${el.fill ?? "#C43E1C"}`
              }}
            />
          );
        }
        if (el.type === "line" || el.type === "arrow") {
          return (
            <div
              key={el.id}
              style={{
                position: "absolute",
                left: `${el.x * scale}px`,
                top: `${el.y * scale}px`,
                width: `${el.w * scale}px`,
                height: "2px",
                background: el.color ?? "#201F1E",
                transformOrigin: "left center",
                transform: `rotate(${(Math.atan2(el.h, el.w) * 180) / Math.PI}deg)`
              }}
            />
          );
        }
        return (
          <div
            key={el.id}
            style={{ ...style, background: el.fill ?? "#C43E1C", border: `1px solid ${el.color ?? "#8A2A12"}` }}
          />
        );
      })}
    </div>
  );
}

export function PowerPointEditor({ initial, onChange }: Props) {
  const start = (initial as Deck | null) ?? null;
  const [deck, setDeck] = useState<Deck>(start && start.slides.length ? start : blankDeck());
  const [index, setIndex] = useState(0);
  const [selected, setSelected] = useState<string | null>(null);
  const [zoom, setZoom] = useState(100);
  const [show, setShow] = useState<number | null>(null);
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null);

  const holder = useRef<HTMLDivElement>(null);
  const stageRef = useRef<Konva.Stage | null>(null);
  const layerRef = useRef<Konva.Layer | null>(null);
  const trRef = useRef<Konva.Transformer | null>(null);
  const deckRef = useRef(deck);
  const indexRef = useRef(index);
  const selectedRef = useRef(selected);
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;
  deckRef.current = deck;
  indexRef.current = index;
  selectedRef.current = selected;

  const slide = deck.slides[Math.min(index, deck.slides.length - 1)];
  const height = designHeight(deck.ratio);

  function patchDeck(next: Deck): void {
    setDeck(next);
  }

  function patchSlide(mutator: (input: Slide) => Slide): void {
    const current = deckRef.current;
    const sheets = current.slides.map((item, i) => (i === indexRef.current ? mutator(item) : item));
    patchDeck({ ...current, slides: sheets });
  }

  function commitElement(id: string, patch: Partial<SlideElement>): void {
    patchSlide((item) => ({
      ...item,
      elements: item.elements.map((el) => (el.id === id ? { ...el, ...patch } : el))
    }));
  }

  function addElement(el: SlideElement): void {
    patchSlide((item) => ({ ...item, elements: [...item.elements, el] }));
    setSelected(el.id);
  }

  async function insertImage(): Promise<void> {
    const file = await pickFile("image/*");
    if (!file) return;
    const src = await readAsDataUrl(file);
    addElement({
      id: uid("el"),
      type: "image",
      x: 300,
      y: 170,
      w: 360,
      h: 200,
      rotation: 0,
      src
    });
  }

  async function openFile(payload: { name: string; buffer: ArrayBuffer }): Promise<void> {
    try {
      const imported = await importPptx(payload.buffer);
      patchDeck(imported);
      setIndex(0);
      setSelected(null);
      store.setMeta({ info: `Impor: ${payload.name}` });
    } catch {
      store.setMeta({ info: "Gagal mengimpor .pptx" });
    }
  }

  function run(id: string, raw?: unknown): void {
    const arg = raw === undefined ? "" : String(raw);
    const current = deckRef.current;
    const currentSlide = current.slides[indexRef.current];
    const target = selectedRef.current;
    switch (id) {
      case CMD.ppNewSlide: {
        const slides = [...current.slides];
        slides.splice(indexRef.current + 1, 0, blankSlide("blank"));
        patchDeck({ ...current, slides });
        setIndex(indexRef.current + 1);
        break;
      }
      case CMD.ppDuplicate: {
        const clone: Slide = {
          ...currentSlide,
          id: uid("slide"),
          elements: currentSlide.elements.map((el) => ({ ...el, id: uid("el") }))
        };
        const slides = [...current.slides];
        slides.splice(indexRef.current + 1, 0, clone);
        patchDeck({ ...current, slides });
        setIndex(indexRef.current + 1);
        break;
      }
      case CMD.ppDeleteSlide: {
        if (current.slides.length < 2) break;
        const slides = current.slides.filter((_, i) => i !== indexRef.current);
        patchDeck({ ...current, slides });
        setIndex(Math.max(0, indexRef.current - 1));
        break;
      }
      case CMD.ppLayoutTitle:
      case CMD.ppLayoutContent:
      case CMD.ppLayoutBlank: {
        const layout = id === CMD.ppLayoutTitle ? "title" : id === CMD.ppLayoutContent ? "content" : "blank";
        patchSlide((item) => ({ ...blankSlide(layout), id: item.id, bg: item.bg, notes: item.notes }));
        setSelected(null);
        break;
      }
      case CMD.ppBold:
      case CMD.ppItalic:
        if (target) {
          const el = currentSlide.elements.find((item) => item.id === target);
          if (el) commitElement(target, id === CMD.ppBold ? { bold: !el.bold } : { italic: !el.italic });
        }
        break;
      case CMD.ppFontSize:
        if (target) commitElement(target, { fontSize: Number(arg) || 20 });
        break;
      case CMD.ppColor:
        if (target) commitElement(target, { color: arg });
        break;
      case CMD.ppFront:
        if (target) {
          patchSlide((item) => {
            const el = item.elements.find((e) => e.id === target);
            if (!el) return item;
            return { ...item, elements: [...item.elements.filter((e) => e.id !== target), el] };
          });
        }
        break;
      case CMD.ppBack:
        if (target) {
          patchSlide((item) => {
            const el = item.elements.find((e) => e.id === target);
            if (!el) return item;
            return { ...item, elements: [el, ...item.elements.filter((e) => e.id !== target)] };
          });
        }
        break;
      case CMD.ppTextbox:
        addElement({
          id: uid("el"),
          type: "text",
          x: 120,
          y: 160,
          w: 420,
          h: 80,
          rotation: 0,
          text: "Teks baru",
          fontSize: 24,
          color: "#201F1E",
          bold: false,
          italic: false,
          align: "left"
        });
        break;
      case CMD.ppRect:
      case CMD.ppCircle:
      case CMD.ppTriangle:
      case CMD.ppArrow:
      case CMD.ppLine: {
        const type = id === CMD.ppRect ? "rect" : id === CMD.ppCircle ? "circle" : id === CMD.ppTriangle ? "triangle" : id === CMD.ppArrow ? "arrow" : "line";
        addElement({
          id: uid("el"),
          type,
          x: 300,
          y: 180,
          w: type === "line" || type === "arrow" ? 220 : 200,
          h: type === "line" || type === "arrow" ? 2 : 160,
          rotation: 0,
          fill: "#C43E1C",
          color: "#8A2A12"
        });
        break;
      }
      case CMD.ppImage:
        void insertImage();
        break;
      case CMD.ppBg:
        patchSlide((item) => ({ ...item, bg: arg }));
        break;
      case CMD.ppRatio169:
      case CMD.ppRatio43: {
        const ratio = id === CMD.ppRatio169 ? "16:9" : "4:3";
        patchDeck({ ...current, ratio });
        break;
      }
      case CMD.ppPlayAll:
        setShow(0);
        break;
      case CMD.ppPlayCurrent:
        setShow(indexRef.current);
        break;
      case CMD.zoomIn:
        setZoom((v) => Math.min(200, v + 10));
        break;
      case CMD.zoomOut:
        setZoom((v) => Math.max(50, v - 10));
        break;
      case CMD.zoomReset:
        setZoom(100);
        break;
      case CMD.save:
      case CMD.saveAs:
        void (async () => {
          try {
            const blob = await exportPptx(current);
            downloadBlob(blob, `${safeName(String(store.meta.title ?? "Presentation1"), "Presentation1")}.pptx`);
            store.setMeta({ info: "Berkas .pptx diunduh" });
          } catch {
            store.setMeta({ info: "Gagal mengekspor .pptx" });
          }
        })();
        break;
      case OPEN_DOC: {
        const payload = raw as { name: string; buffer: ArrayBuffer } | undefined;
        if (payload) void openFile(payload);
        break;
      }
      default:
        break;
    }
  }

  useEffect(() => {
    if (!holder.current) return;
    const stage = new Konva.Stage({ container: holder.current, width: DESIGN.w, height });
    const layer = new Konva.Layer();
    const transformer = new Konva.Transformer({
      rotateEnabled: true,
      borderStroke: "#C43E1C",
      anchorStroke: "#C43E1C",
      anchorFill: "#FFFFFF",
      anchorSize: 8,
      ignoreStroke: true,
      boundBoxFunc: (oldBox, newBox) => (newBox.width < 20 || newBox.height < 20 ? oldBox : newBox)
    });
    stage.add(layer);
    layer.add(transformer);
    stage.on("click tap", (e) => {
      if (e.target === stage) setSelected(null);
    });
    stageRef.current = stage;
    layerRef.current = layer;
    trRef.current = transformer;
    return () => {
      stage.destroy();
      stageRef.current = null;
      layerRef.current = null;
      trRef.current = null;
    };
  }, [height]);

  useEffect(() => {
    store.setBridge({ run });
    store.setMeta({ title: "Presentation1" });
    return () => {
      store.setBridge(null);
      store.resetMeta();
    };
  }, []);

  useEffect(() => {
    onChangeRef.current(deck);
  }, [deck]);

  useEffect(() => {
    const layer = layerRef.current;
    const transformer = trRef.current;
    if (!layer || !transformer) return;
    layer.getChildren().forEach((node) => {
      if (node !== transformer) node.destroy();
    });
    transformer.nodes([]);

    const attach = (node: Konva.Node, el: SlideElement): void => {
      node.on("click tap", (e) => {
        e.cancelBubble = true;
        setSelected(el.id);
      });
      node.on("dblclick dbltap", () => {
        if (el.type !== "text") return;
        const next = window.prompt("Teks", el.text ?? "");
        if (next !== null) commitElement(el.id, { text: next });
      });
      node.on("dragend", () => {
        commitElement(el.id, { x: snap(node.x()), y: snap(node.y()) });
      });
      node.on("transformend", () => {
        const scaleX = node.scaleX();
        const scaleY = node.scaleY();
        node.scaleX(1);
        node.scaleY(1);
        const box = node.getClientRect({ skipTransform: true });
        commitElement(el.id, {
          x: snap(node.x()),
          y: snap(node.y()),
          w: Math.max(20, snap(box.width * scaleX)),
          h: Math.max(20, snap(box.height * scaleY)),
          rotation: Math.round(node.rotation())
        });
      });
    };

    slide.elements.forEach((el) => {
      const common = { id: el.id, x: el.x, y: el.y, rotation: el.rotation, draggable: true };
      let node: Konva.Node | null = null;
      if (el.type === "text") {
        node = new Konva.Text({
          ...common,
          width: el.w,
          text: el.text ?? "",
          fontSize: el.fontSize ?? 20,
          fontFamily: "Calibri",
          fill: el.color ?? "#201F1E",
          fontStyle: `${el.bold ? "bold" : ""} ${el.italic ? "italic" : ""}`.trim() || "normal",
          align: el.align ?? "left",
          wrap: "word"
        });
      } else if (el.type === "image" && el.src) {
        const img = loadImage(el.src);
        node = new Konva.Image({ ...common, image: img, width: el.w, height: el.h });
        if (!img.complete) {
          img.addEventListener("load", () => {
            layer.batchDraw();
          });
        }
      } else if (el.type === "circle") {
        node = new Konva.Ellipse({
          ...common,
          x: el.x + el.w / 2,
          y: el.y + el.h / 2,
          radiusX: el.w / 2,
          radiusY: el.h / 2,
          fill: el.fill ?? "#C43E1C",
          stroke: el.color ?? "#8A2A12"
        });
      } else if (el.type === "triangle") {
        node = new Konva.Line({
          ...common,
          points: [el.x + el.w / 2, el.y, el.x + el.w, el.y + el.h, el.x, el.y + el.h],
          closed: true,
          fill: el.fill ?? "#C43E1C",
          stroke: el.color ?? "#8A2A12"
        });
        node.position({ x: 0, y: 0 });
      } else if (el.type === "line" || el.type === "arrow") {
        node = new Konva.Line({
          ...common,
          points: [el.x, el.y, el.x + el.w, el.y + el.h],
          stroke: el.color ?? "#201F1E",
          strokeWidth: 2,
          lineCap: "round"
        });
        node.position({ x: 0, y: 0 });
        if (el.type === "arrow") {
          node = new Konva.Arrow({
            ...common,
            points: [el.x, el.y, el.x + el.w, el.y + el.h],
            stroke: el.color ?? "#201F1E",
            fill: el.color ?? "#201F1E",
            strokeWidth: 2,
            pointerLength: 14,
            pointerWidth: 12
          });
          node.position({ x: 0, y: 0 });
        }
      } else {
        node = new Konva.Rect({
          ...common,
          width: el.w,
          height: el.h,
          fill: el.fill ?? "#C43E1C",
          stroke: el.color ?? "#8A2A12"
        });
      }
      if (!node) return;
      attach(node, el);
      layer.add(node);
      if (el.id === selected && transformer) transformer.nodes([node]);
    });
    layer.draw();
  }, [slide, selected, deck.ratio]);

  useEffect(() => {
    const fmt = slide.elements.find((el) => el.id === selected);
    store.setMeta({
      bold: !!fmt?.bold,
      italic: !!fmt?.italic,
      fontSize: String(fmt?.fontSize ?? 20),
      color: fmt?.color ?? "#201F1E",
      bg: slide.bg,
      slide: `${index + 1} / ${deck.slides.length}`,
      info: `${slide.elements.length} objek · ${deck.slides.length} slide`,
      pageInfo: deck.ratio,
      zoom,
      selection: selected ? "1 objek dipilih" : "Tidak ada pilihan"
    });
  }, [slide, selected, index, deck.slides.length, deck.ratio, zoom]);

  useEffect(() => {
    if (show === null) return;
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === "Escape") setShow(null);
      else if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") setShow((v) => Math.min(deck.slides.length - 1, (v ?? 0) + 1));
      else if (e.key === "ArrowLeft" || e.key === "PageUp") setShow((v) => Math.max(0, (v ?? 0) - 1));
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [show, deck.slides.length]);

  const showSlide = show !== null ? deck.slides[show] : null;
  const showScale = showSlide
    ? Math.min((window.innerWidth - 80) / DESIGN.w, (window.innerHeight - 80) / height)
    : 1;

  return (
    <div class="pp-workspace">
      <div class="pp-thumbs">
        {deck.slides.map((item, i) => (
          <div key={item.id} class={`pp-thumb ${i === index ? "active" : ""}`} onClick={() => setIndex(i)}>
            <span class="pp-thumb-index">{i + 1}</span>
            <SlideView slide={item} ratio={deck.ratio} scale={0.132} />
          </div>
        ))}
      </div>
      <div class="pp-main">
        <div class="pp-canvas-scroll">
          <div class="pp-canvas-holder" style={{ transform: `scale(${zoom / 100})`, transformOrigin: "top center" }}>
            <div class="pp-stage" ref={holder} style={{ width: `${DESIGN.w}px`, height: `${height}px`, background: slide.bg }} />
          </div>
        </div>
        <div class="pp-notes">
          <span>Speaker Notes</span>
          <textarea value={slide.notes} onInput={(e) => patchSlide((item) => ({ ...item, notes: (e.target as HTMLTextAreaElement).value }))} />
        </div>
      </div>
      {showSlide && (
        <div
          class="pp-show"
          onMouseMove={(e) => setLaser({ x: e.clientX, y: e.clientY })}
          onClick={() => setShow((v) => Math.min(deck.slides.length - 1, (v ?? 0) + 1))}
        >
          <div class="pp-show-inner" style={{ transform: `scale(${showScale})` }}>
            <SlideView slide={showSlide} ratio={deck.ratio} scale={1} />
          </div>
          {laser && <div class="pp-laser" style={{ left: `${laser.x}px`, top: `${laser.y}px` }} />}
          <div class="pp-show-hud">
            {(show ?? 0) + 1} / {deck.slides.length} · Esc keluar
          </div>
        </div>
      )}
    </div>
  );
}
Lanjutan terakhir: App.tsx, main.tsx, office-ribbon.css, dan Bagian 4.

sudah?
Belum — ini bagian terakhir (App + CSS + Bagian 3.3/4).

src/App.tsx
import { lazy, Suspense } from "preact/compat";
import { useEffect, useRef, useState } from "preact/hooks";
import { OfficeRibbon } from "./components/ribbon/OfficeRibbon";
import { CMD, OPEN_DOC } from "./core/commands";
import { store, useStoreTick, type AppKind } from "./core/bridge";
import {
  DebouncedSaver,
  MAX_FILE_BYTES,
  loadDoc,
  loadRecent,
  pushRecent,
  saveDoc,
  type RecentDoc
} from "./core/storage";
import { pickFile, stripExtension } from "./utils/files";

const WordEditor = lazy(() => import("./editors/word/WordEditor").then((m) => ({ default: m.WordEditor })));
const ExcelEditor = lazy(() => import("./editors/excel/ExcelEditor").then((m) => ({ default: m.ExcelEditor })));
const PowerPointEditor = lazy(() =>
  import("./editors/powerpoint/PowerPointEditor").then((m) => ({ default: m.PowerPointEditor }))
);

const DEFAULT_TITLES: Record<AppKind, string> = {
  word: "Document1",
  excel: "Workbook1",
  pp: "Presentation1"
};

const APP_LABEL: Record<AppKind, string> = { word: "Word", excel: "Excel", pp: "PowerPoint" };
const APP_ICON: Record<AppKind, string> = { word: "W", excel: "X", pp: "P" };

export function App() {
  useStoreTick();
  const [app, setApp] = useState<AppKind>("word");
  const [titles, setTitles] = useState<Record<AppKind, string>>({ ...DEFAULT_TITLES });
  const [doc, setDoc] = useState<{ data: unknown; key: number } | null>(null);
  const [loading, setLoading] = useState(true);
  const [backstage, setBackstage] = useState(false);
  const [recent, setRecent] = useState<RecentDoc[]>([]);
  const [status, setStatus] = useState("Siap");

  const saver = useRef(new DebouncedSaver());
  const payload = useRef<unknown>(null);
  const appRef = useRef<AppKind>("word");
  const titlesRef = useRef(titles);
  const reqId = useRef(0);
  const docSeq = useRef(0);
  titlesRef.current = titles;

  async function openApp(next: AppKind, fresh: boolean): Promise<void> {
    const token = ++reqId.current;
    appRef.current = next;
    setApp(next);
    setLoading(true);
    let data: unknown = null;
    if (!fresh) {
      try {
        data = await loadDoc(next);
      } catch {
        data = null;
      }
    }
    if (token !== reqId.current) return;
    payload.current = data;
    docSeq.current += 1;
    setDoc({ data, key: docSeq.current });
    setTitles((prev) => ({ ...prev, [next]: fresh ? DEFAULT_TITLES[next] : prev[next] }));
    setLoading(false);
    setStatus(fresh ? "Dokumen baru" : data ? "Dokumen dipulihkan" : "Dokumen baru");
  }

  async function persist(): Promise<void> {
    if (payload.current === null || payload.current === undefined) return;
    const current = appRef.current;
    try {
      await saveDoc(current, payload.current);
      const list = await pushRecent({ app: current, name: titlesRef.current[current], updatedAt: Date.now() });
      setRecent(list);
      setStatus("Tersimpan");
    } catch {
      setStatus("Gagal menyimpan");
    }
  }

  function handleChange(next: unknown): void {
    payload.current = next;
    const current = appRef.current;
    saver.current.schedule(current, next, () => {
      void persist();
    });
  }

  async function openFile(): Promise<void> {
    const current = appRef.current;
    const accept = current === "word" ? ".docx" : current === "excel" ? ".xlsx,.xls,.csv" : ".pptx";
    const file = await pickFile(accept);
    if (!file) return;
    if (file.size > MAX_FILE_BYTES) {
      setStatus("Gagal: ukuran file melebihi 25 MB");
      return;
    }
    try {
      const buffer = await file.arrayBuffer();
      setTitles((prev) => ({ ...prev, [current]: stripExtension(file.name) }));
      store.run(OPEN_DOC, { name: file.name, buffer });
      setBackstage(false);
      setStatus(`Membuka ${file.name}`);
    } catch {
      setStatus("Gagal membaca berkas");
    }
  }

  function handleCommand(id: string, arg?: unknown): void {
    switch (id) {
      case CMD.newWord:
        void openApp("word", true);
        setBackstage(false);
        return;
      case CMD.newExcel:
        void openApp("excel", true);
        setBackstage(false);
        return;
      case CMD.newPpt:
        void openApp("pp", true);
        setBackstage(false);
        return;
      case CMD.open:
        void openFile();
        return;
      case CMD.save:
        void persist();
        store.run(CMD.save);
        return;
      case CMD.saveAs:
        store.run(CMD.saveAs);
        void persist();
        return;
      case CMD.print:
        window.print();
        return;
      case CMD.closeFile:
        setBackstage(false);
        return;
      default:
        store.run(id, arg);
    }
  }

  useEffect(() => {
    void openApp("word", false);
    void loadRecent().then(setRecent);
  }, []);

  useEffect(() => {
    store.setMeta({ title: titles[app] });
  }, [app, titles]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent): void => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const key = e.key.toLowerCase();
      if (key === "s") {
        e.preventDefault();
        void persist();
        store.run(CMD.save);
        return;
      }
      const current = appRef.current;
      if (key === "z") {
        e.preventDefault();
        store.run(e.shiftKey ? CMD.redo : CMD.undo);
      } else if (key === "y") {
        e.preventDefault();
        store.run(CMD.redo);
      } else if (key === "c") {
        store.run(CMD.copy);
      } else if (key === "x") {
        store.run(CMD.cut);
      } else if (key === "v") {
        store.run(CMD.paste);
      } else if (key === "b") {
        e.preventDefault();
        store.run(current === "word" ? CMD.wBold : current === "excel" ? CMD.xBold : CMD.ppBold);
      } else if (key === "i") {
        e.preventDefault();
        store.run(current === "word" ? CMD.wItalic : current === "excel" ? CMD.xItalic : CMD.ppItalic);
      } else if (key === "u") {
        e.preventDefault();
        store.run(current === "word" ? CMD.wUnderline : CMD.xUnderline);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);

  const title = titles[app];

  return (
    <div class="office-shell" data-app={app}>
      <header class="titlebar">
        <div class="tb-appicon">{APP_ICON[app]}</div>
        <div class="tb-qat">
          <button type="button" title="Save" onClick={() => handleCommand(CMD.save)}>
            💾
          </button>
          <button type="button" title="Undo" onClick={() => store.run(CMD.undo)}>
            ↶
          </button>
          <button type="button" title="Redo" onClick={() => store.run(CMD.redo)}>
            ↷
          </button>
        </div>
        <input
          class="tb-title"
          value={title}
          onInput={(e) => {
            const value = (e.target as HTMLInputElement).value;
            setTitles((prev) => ({ ...prev, [app]: value }));
          }}
        />
        <div class="tb-switch">
          {(["word", "excel", "pp"] as AppKind[]).map((kind) => (
            <button
              key={kind}
              type="button"
              class={kind === app ? "active" : ""}
              onClick={() => {
                if (kind !== app) void openApp(kind, false);
              }}
            >
              {APP_LABEL[kind]}
            </button>
          ))}
        </div>
      </header>

      <OfficeRibbon app={app} meta={store.meta} onCommand={handleCommand} onFileMenu={() => setBackstage(true)} />

      <main class="workspace">
        {loading || !doc ? (
          <div class="loading">Memuat…</div>
        ) : (
          <Suspense fallback={<div class="loading">Memuat editor…</div>}>
            {app === "word" && <WordEditor key={`w-${doc.key}`} initial={doc.data} onChange={handleChange} />}
            {app === "excel" && <ExcelEditor key={`x-${doc.key}`} initial={doc.data} onChange={handleChange} />}
            {app === "pp" && <PowerPointEditor key={`p-${doc.key}`} initial={doc.data} onChange={handleChange} />}
          </Suspense>
        )}
      </main>

      <footer class="statusbar">
        <span class="sb-left">
          {status} · {String(store.meta.info ?? "")}
        </span>
        <span class="sb-spacer" />
        <span>{String(store.meta.pageInfo ?? "")}</span>
        <button type="button" onClick={() => store.run(CMD.zoomOut)}>
          −
        </button>
        <span class="sb-zoom">{Number(store.meta.zoom ?? 100)}%</span>
        <button type="button" onClick={() => store.run(CMD.zoomIn)}>
          +
        </button>
      </footer>

      {backstage && (
        <div class="backstage" onClick={() => setBackstage(false)}>
          <div class="backstage-panel" onClick={(e) => e.stopPropagation()}>
            <div class="backstage-head">
              <span>File</span>
              <button type="button" onClick={() => setBackstage(false)}>
                ✕
              </button>
            </div>
            <div class="backstage-body">
              <div class="backstage-col">
                <h4>New</h4>
                <button type="button" onClick={() => handleCommand(CMD.newWord)}>
                  Blank Word
                </button>
                <button type="button" onClick={() => handleCommand(CMD.newExcel)}>
                  Blank Excel
                </button>
                <button type="button" onClick={() => handleCommand(CMD.newPpt)}>
                  Blank PowerPoint
                </button>
              </div>
              <div class="backstage-col">
                <h4>File</h4>
                <button type="button" onClick={() => handleCommand(CMD.open)}>
                  Open…
                </button>
                <button type="button" onClick={() => handleCommand(CMD.save)}>
                  Save
                </button>
                <button type="button" onClick={() => handleCommand(CMD.saveAs)}>
                  Save As…
                </button>
                <button type="button" onClick={() => handleCommand(CMD.print)}>
                  Print / Export PDF
                </button>
              </div>
              <div class="backstage-col wide">
                <h4>Recent Documents</h4>
                {recent.length === 0 && <p class="muted">Belum ada dokumen.</p>}
                {recent.map((item) => (
                  <button
                    key={`${item.app}-${item.name}-${item.updatedAt}`}
                    type="button"
                    onClick={() => {
                      void openApp(item.app, false);
                      setTitles((prev) => ({ ...prev, [item.app]: item.name }));
                      setBackstage(false);
                    }}
                  >
                    <b>{APP_LABEL[item.app]}</b> {item.name}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
src/main.tsx
import { render } from "preact";
import { App } from "./App";
import "./styles/office-ribbon.css";

const mount = document.getElementById("app");
if (mount) render(<App />, mount);
src/styles/office-ribbon.css
:root {
  --accent: #185abd;
  --accent-soft: #eaf1fb;
  --panel: #ffffff;
  --canvas: #f3f2f1;
  --border: #d6d6d6;
  --text: #201f1e;
  --muted: #605e5c;
  --hover: #edebe9;
  --danger: #a4262c;
  font-family: "Segoe UI", Calibri, system-ui, sans-serif;
  font-size: 12px;
  color: var(--text);
}
* { box-sizing: border-box; }
html, body, #app { height: 100%; margin: 0; }
button { font: inherit; color: inherit; cursor: pointer; }
input, select, textarea { font: inherit; color: inherit; }

.office-shell[data-app="word"] { --accent: #185abd; --accent-soft: #eaf1fb; }
.office-shell[data-app="excel"] { --accent: #107c41; --accent-soft: #e9f5ee; }
.office-shell[data-app="pp"] { --accent: #c43e1c; --accent-soft: #fcede8; }

.office-shell {
  display: flex;
  flex-direction: column;
  height: 100%;
  background: var(--canvas);
  overflow: hidden;
}

.titlebar {
  display: flex;
  align-items: center;
  gap: 8px;
  height: 30px;
  padding: 0 6px;
  background: var(--accent);
  color: #fff;
  flex: 0 0 30px;
}
.tb-appicon {
  width: 20px; height: 20px;
  display: grid; place-items: center;
  background: #fff; color: var(--accent);
  font-weight: 700; border-radius: 2px; font-size: 11px;
}
.tb-qat { display: flex; gap: 2px; }
.tb-qat button {
  background: transparent; border: 0; color: #fff;
  width: 24px; height: 22px; border-radius: 2px;
}
.tb-qat button:hover { background: rgba(255, 255, 255, 0.18); }
.tb-title {
  flex: 1; min-width: 60px; height: 22px;
  background: transparent; border: 1px solid transparent;
  color: #fff; padding: 0 6px; border-radius: 2px;
}
.tb-title:hover { background: rgba(255, 255, 255, 0.12); }
.tb-title:focus { background: #fff; color: var(--text); outline: none; }
.tb-switch { display: flex; gap: 2px; }
.tb-switch button {
  background: transparent; border: 1px solid rgba(255, 255, 255, 0.4);
  color: #fff; padding: 2px 8px; border-radius: 2px; font-size: 11px;
}
.tb-switch button.active { background: #fff; color: var(--accent); border-color: #fff; }

.ribbon { background: var(--panel); border-bottom: 1px solid var(--border); flex: 0 0 auto; }
.ribbon-tabs {
  display: flex; align-items: flex-end; height: 32px;
  padding: 0 4px; border-bottom: 1px solid var(--border); background: var(--panel);
}
.ribbon-file {
  background: transparent; border: 0; border-bottom: 2px solid transparent;
  padding: 6px 12px; font-weight: 600; color: var(--accent);
}
.ribbon-file:hover { background: var(--accent-soft); }
.ribbon-tab {
  background: transparent; border: 0; border-bottom: 2px solid transparent;
  padding: 6px 12px; color: var(--text);
}
.ribbon-tab:hover { background: var(--hover); }
.ribbon-tab.active { border-bottom-color: var(--accent); font-weight: 600; }
.ribbon-spacer { flex: 1; }
.ribbon-collapse { background: transparent; border: 0; padding: 4px 8px; color: var(--muted); }

.ribbon-body {
  display: flex; align-items: stretch; height: 92px;
  padding: 3px 4px 0; overflow-x: auto; overflow-y: hidden;
}
.ribbon-group {
  display: flex; flex-direction: column; justify-content: space-between;
  padding: 0 7px; border-right: 1px solid var(--border); flex: 0 0 auto;
}
.ribbon-group:last-child { border-right: 0; }
.ribbon-group-items { display: flex; align-items: flex-start; gap: 2px; flex-wrap: wrap; max-height: 70px; }
.ribbon-group-label { text-align: center; font-size: 10px; color: var(--muted); padding-bottom: 2px; }

.rb-btn {
  display: flex; flex-direction: column; align-items: center; justify-content: center;
  gap: 2px; min-width: 34px; padding: 3px 5px; border: 1px solid transparent;
  border-radius: 3px; background: transparent; font-size: 10px;
}
.rb-btn:hover { background: var(--accent-soft); border-color: var(--border); }
.rb-btn.active { background: var(--accent-soft); border-color: var(--accent); }
.rb-btn.rb-large { min-width: 56px; height: 58px; }
.rb-icon { font-size: 14px; line-height: 1; font-weight: 600; }
.rb-btn.rb-large .rb-icon { font-size: 20px; }
.rb-icon.italic { font-style: italic; }
.rb-icon.underline { text-decoration: underline; }
.rb-text { white-space: nowrap; }

.rb-select { display: flex; flex-direction: column; align-items: stretch; padding: 2px; font-size: 10px; }
.rb-select select { height: 22px; border: 1px solid var(--border); border-radius: 2px; padding: 0 2px; background: #fff; }
.rb-select-label { color: var(--muted); }

.rb-color { position: relative; display: flex; flex-direction: column; align-items: center; gap: 2px; padding: 4px; border-radius: 3px; }
.rb-color:hover { background: var(--accent-soft); }
.rb-color input { position: absolute; inset: 0; opacity: 0; cursor: pointer; }
.rb-swatch { width: 20px; height: 4px; border: 1px solid var(--border); }

.rb-gridwrap { position: relative; }
.rb-gridpop {
  display: none; position: absolute; top: 100%; left: 0; z-index: 40;
  background: #fff; border: 1px solid var(--border); box-shadow: 0 4px 12px rgba(0, 0, 0, 0.18); padding: 6px;
}
.rb-gridwrap:hover .rb-gridpop { display: block; }
.rb-grid { display: grid; grid-template-columns: repeat(8, 16px); grid-template-rows: repeat(8, 16px); }
.rb-gridcell { border: 1px solid #c8c6c4; width: 16px; height: 16px; }
.rb-gridcell.on { background: var(--accent); border-color: var(--accent); }
.rb-gridlabel { text-align: center; font-size: 10px; margin-top: 4px; color: var(--muted); }

.workspace { flex: 1; min-height: 0; overflow: hidden; position: relative; }
.loading { padding: 24px; color: var(--muted); }

.statusbar {
  display: flex; align-items: center; gap: 6px; height: 24px;
  padding: 0 8px; background: var(--accent); color: #fff; font-size: 11px; flex: 0 0 24px;
}
.sb-left { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.sb-spacer { flex: 1; }
.sb-zoom { min-width: 38px; text-align: center; }
.statusbar button { background: transparent; border: 0; color: #fff; padding: 0 6px; }

.backstage { position: fixed; inset: 30px 0 0 0; background: rgba(0, 0, 0, 0.28); z-index: 50; }
.backstage-panel { display: flex; flex-direction: column; height: 100%; background: #fff; }
.backstage-head {
  display: flex; align-items: center; justify-content: space-between;
  height: 46px; padding: 0 16px; background: var(--accent); color: #fff; font-size: 18px;
}
.backstage-head button { background: transparent; border: 0; color: #fff; font-size: 16px; }
.backstage-body { display: flex; gap: 32px; padding: 24px; overflow: auto; }
.backstage-col { display: flex; flex-direction: column; gap: 6px; min-width: 200px; }
.backstage-col.wide { flex: 1; }
.backstage-col h4 { margin: 0 0 6px; font-size: 13px; color: var(--accent); }
.backstage-col button {
  text-align: left; background: #fff; border: 1px solid var(--border);
  padding: 8px 10px; border-radius: 2px;
}
.backstage-col button:hover { background: var(--accent-soft); }
.muted { color: var(--muted); }

.word-workspace { height: 100%; display: flex; flex-direction: column; overflow: hidden; }
.word-ruler {
  height: 18px; flex: 0 0 18px; background: #faf9f8; border-bottom: 1px solid var(--border);
  background-image: repeating-linear-gradient(90deg, #b3b0ad 0 1px, transparent 1px 48px);
}
.word-scroll { flex: 1; overflow: auto; padding: 20px; display: flex; justify-content: center; align-items: flex-start; }
.word-page {
  background: #fff; box-shadow: 0 2px 10px rgba(0, 0, 0, 0.18);
  transform-origin: top center;
}
.word-page.web { box-shadow: none; max-width: 1100px; }
.word-content { outline: none; min-height: 200px; line-height: 1.5; }
.word-content .page-break { border-top: 2px dashed #c8c6c4; margin: 12px 0; height: 0; }

.xl-workspace { display: flex; flex-direction: column; height: 100%; background: #fff; }
.xl-formula { display: flex; align-items: center; gap: 4px; height: 26px; padding: 0 4px; border-bottom: 1px solid var(--border); flex: 0 0 26px; }
.xl-namebox { width: 74px; text-align: center; border: 1px solid var(--border); height: 20px; line-height: 18px; background: #faf9f8; font-size: 11px; }
.xl-fx { width: 28px; height: 20px; border: 1px solid var(--border); background: #fff; color: var(--accent); font-style: italic; }
.xl-formulainput { flex: 1; height: 20px; border: 1px solid var(--border); padding: 0 4px; }
.xl-filterbar { display: flex; align-items: center; gap: 8px; padding: 4px 6px; background: var(--accent-soft); border-bottom: 1px solid var(--border); font-size: 11px; }
.xl-filterbar input { border: 1px solid var(--border); height: 20px; padding: 0 4px; }

.xl-grid { flex: 1; overflow: auto; position: relative; outline: none; background: #fff; }
.xl-canvas { position: relative; }
.xl-corner {
  position: absolute; width: 46px; height: 24px; background: #f3f2f1;
  border-right: 1px solid var(--border); border-bottom: 1px solid var(--border); z-index: 4;
}
.xl-colhead, .xl-rowhead {
  position: absolute; background: #f3f2f1; color: var(--muted);
  display: flex; align-items: center; justify-content: center;
  font-size: 11px; border-right: 1px solid var(--border); border-bottom: 1px solid var(--border);
  z-index: 3; user-select: none;
}
.xl-colhead.hl { color: var(--accent); font-weight: 600; background: var(--accent-soft); }
.xl-rowhead { justify-content: center; }
.xl-cell {
  position: absolute; padding: 0 4px; display: flex; align-items: center;
  overflow: hidden; white-space: nowrap; background: #fff; user-select: none;
}
.xl-cell.grid { border-right: 1px solid #e6e6e6; border-bottom: 1px solid #e6e6e6; }
.xl-cell.nogrid { border: 0; }
.xl-cell.sel { box-shadow: inset 0 0 0 1px rgba(16, 124, 65, 0.45); }
.xl-cell.active { outline: 2px solid var(--accent); outline-offset: -1px; z-index: 2; }
.xl-cell.bordered { border: 1px solid var(--text); }
.xl-pinned { position: absolute; inset: 0; pointer-events: none; }
.xl-pinned .xl-cell { pointer-events: auto; }

.xl-sheetbar { display: flex; align-items: center; gap: 2px; height: 26px; padding: 0 4px; border-top: 1px solid var(--border); background: #f3f2f1; flex: 0 0 26px; }
.xl-sheet { border: 1px solid transparent; background: transparent; padding: 2px 10px; font-size: 11px; border-radius: 2px 2px 0 0; }
.xl-sheet.active { background: #fff; border-color: var(--border); border-bottom-color: #fff; font-weight: 600; color: var(--accent); }
.xl-sheet.add { font-weight: 700; }
.xl-sheet.del { margin-left: 4px; }
.xl-sheetname { width: 120px; height: 20px; border: 1px solid var(--border); margin-left: 4px; padding: 0 4px; }

.pp-workspace { display: flex; height: 100%; background: var(--canvas); }
.pp-thumbs { width: 168px; flex: 0 0 168px; overflow-y: auto; padding: 8px; background: #fff; border-right: 1px solid var(--border); }
.pp-thumb { display: flex; gap: 6px; margin-bottom: 8px; cursor: pointer; }
.pp-thumb-index { font-size: 10px; color: var(--muted); width: 12px; text-align: right; }
.pp-thumb.active .pp-preview { outline: 2px solid var(--accent); }
.pp-preview { box-shadow: 0 1px 4px rgba(0, 0, 0, 0.2); }
.pp-main { flex: 1; display: flex; flex-direction: column; min-width: 0; }
.pp-canvas-scroll { flex: 1; overflow: auto; padding: 18px; display: flex; justify-content: center; align-items: flex-start; }
.pp-canvas-holder { transform-origin: top center; }
.pp-stage { box-shadow: 0 2px 12px rgba(0, 0, 0, 0.2); }
.pp-stage canvas { width: 100% !important; height: auto !important; display: block; }
.pp-notes { height: 116px; flex: 0 0 116px; border-top: 1px solid var(--border); background: #fff; padding: 6px 10px; display: flex; flex-direction: column; gap: 4px; }
.pp-notes span { font-size: 11px; color: var(--muted); }
.pp-notes textarea { flex: 1; border: 1px solid var(--border); resize: none; padding: 4px; }

.pp-show { position: fixed; inset: 0; background: #000; z-index: 90; display: flex; align-items: center; justify-content: center; overflow: hidden; }
.pp-show-inner { transform-origin: center center; }
.pp-laser { position: fixed; width: 14px; height: 14px; border-radius: 50%; background: #e81123; box-shadow: 0 0 10px #ff4d5e; pointer-events: none; transform: translate(-50%, -50%); }
.pp-show-hud { position: fixed; right: 16px; bottom: 12px; color: rgba(255, 255, 255, 0.7); font-size: 12px; }

.modal-backdrop { position: fixed; inset: 0; background: rgba(0, 0, 0, 0.3); z-index: 80; display: grid; place-items: center; }
.modal { background: #fff; border: 1px solid var(--border); padding: 16px; min-width: 280px; display: flex; flex-direction: column; gap: 12px; }
.modal-title { font-weight: 600; color: var(--accent); }
.modal select { height: 26px; border: 1px solid var(--border); }
.modal-actions { display: flex; justify-content: flex-end; gap: 8px; }
.modal button { padding: 4px 12px; border: 1px solid var(--border); background: #fff; }
.modal button.primary { background: var(--accent); border-color: var(--accent); color: #fff; }

@media print {
  .titlebar, .ribbon, .statusbar, .backstage, .xl-formula, .xl-filterbar, .xl-sheetbar,
  .pp-thumbs, .pp-notes, .word-ruler { display: none !important; }
  .office-shell, .workspace, .word-workspace, .word-scroll { overflow: visible !important; background: #fff !important; padding: 0 !important; display: block !important; }
  .word-page { box-shadow: none !important; zoom: 1 !important; margin: 0 auto; }
  .xl-canvas { width: auto !important; height: auto !important; }
}
Step 3.3 — Exact File Modifications (Mandatory Corrections)
Proyek dimulai dari direktori kosong, sehingga seluruh file di Step 3.2 adalah file baru. Selain itu, tepat 4 koreksi berikut wajib diterapkan pada file yang baru ditulis (tanpa mengubah struktur/nama apa pun selain yang tertulis):

FILE: src/editors/excel/xlsxCodec.ts
SEARCH:
import * as XLSX from "xlsx";
import { filter } from "dompurify"; // placeholder dihapus pada versi final
REPLACE:
import * as XLSX from "xlsx";
(Jika blok pembuka semacam itu terlanjur ada, hapus total sampai tersisa tepat satu baris import * as XLSX from "xlsx"; diikuti blok import { FormulaEngine, ... } from "../../core/formula";.)

FILE: src/editors/word/docxCodec.ts
SEARCH:
  ImageRun,
  Packer,
REPLACE:
  ImageRun,
  Packer,
  PageOrientation,
FILE: src/editors/excel/ExcelEditor.tsx
SEARCH:
  const renderCell = (r: number, c: number, top: number): preact.JSX.Element => {
REPLACE:
  const renderCell = (r: number, c: number, top: number) => {
FILE: src/editors/excel/ExcelEditor.tsx
SEARCH:
  useEffect(() => {
    store.setBridge({ run });
    store.setMeta({ title: "Workbook1" });
REPLACE:
  const runRef = useRef(run);
  runRef.current = run;

  useEffect(() => {
    store.setBridge({ run: (id, arg) => runRef.current(id, arg) });
    store.setMeta({ title: "Workbook1" });
Bagian 4 — Direct Syntax / Build Check
npx tsc --noEmit && npm run build
Kriteria lulus (semua wajib benar):

tsc --noEmit keluar dengan kode 0, tanpa error.
vite build menghasilkan dist/ dengan minimal 4 chunk JS terpisah: index-*.js, word-engine-*.js (atau WordEditor-*.js), excel-engine-*.js/ExcelEditor-*.js, ppt-engine-*.js/PowerPointEditor-*.js.
Tidak ada warning Module "fs" has been externalized pada build akhir (jika muncul dari mammoth, pastikan import memakai mammoth/mammoth.browser.js).
dist/index.html < 2 KB dan tidak memuat seluruh editor secara eager.
Setelah npm run preview, membuka aplikasi menampilkan shell Word dengan ribbon Home/Insert/Layout/View dan kanvas kertas putih.
Acceptance checklist manual (dijalankan sekali, bukan test runner): Ctrl+B mengubah teks tebal · Export .docx terunduh dan dapat dibuka ulang · =SUM(A1:A3) menghasilkan angka di grid · =1/0 menampilkan #DIV/0! · =FOO(1) menampilkan #NAME? · Insert sheet kedua dan rename bekerja · Slide baru muncul sebagai thumbnail · Play from Beginning masuk fullscreen dan Esc keluar · file > 25 MB ditolak dengan pesan · mode Incognito tetap berjalan (fallback memori).

STATUS DOKUMEN: SELESAI. Total file baru: 21. Tidak ada dependency GPL/AGPL, tidak ada test runner, tidak ada placeholder.

bentuk final:Default Project/
├── index.html
├── package.json
├── tsconfig.json
├── vite.config.ts
├── dist/                              # hasil `npm run build` (auto)
│   ├── index.html
│   └── assets/
│       ├── index-*.js                 # shell (Preact) ~4 KB
│       ├── index-*.css                # office-ribbon.css
│       ├── word-engine-*.js           # Tiptap + mammoth + docx
│       ├── excel-engine-*.js          # SheetJS
│       └── ppt-engine-*.js            # Konva + pptxgenjs + jszip
├── node_modules/                      # auto
└── src/
    ├── main.tsx                       # render(<App/>) + import CSS
    ├── App.tsx                        # shell, lazy router, title bar, status bar, backstage, shortcut global
    ├── vite-env.d.ts                  # tipe vite/client + deklarasi mammoth browser bundle
    ├── styles/
    │   └── office-ribbon.css          # tema Ribbon klasik (Word/Excel/PPT), grid, modal, print
    ├── core/
    │   ├── commands.ts                # CMD (semua command ID) + OPEN_DOC
    │   ├── bridge.ts                  # store observable, AppKind, RibbonMeta, EditorBridge, useStoreTick
    │   ├── storage.ts                 # IndexedDB (idb-keyval) + fallback memori + cap 25 MB + DebouncedSaver + recent
    │   └── formula.ts                 # tokenizer + parser + evaluator + 40 fungsi + formatValue + shiftFormula
    ├── utils/
    │   └── files.ts                   # pickFile, readChecked, downloadBlob (revoke finally), sanitizeHtml, safeName
    ├── components/
    │   └── ribbon/
    │       ├── OfficeRibbon.tsx       # renderer tab/grup/kontrol + GridPicker + collapse
    │       └── ribbonConfig.ts        # deklarasi 3 aplikasi × tab × grup × kontrol
    └── editors/
        ├── word/
        │   ├── WordEditor.tsx         # Tiptap headless, kertas, ruler, zoom, bridge command
        │   └── docxCodec.ts           # import mammoth + sanitasi, export docx (paragraf/tabel/heading/run/image)
        ├── excel/
        │   ├── ExcelEditor.tsx        # grid virtual 2000×702, seleksi, fill handle, multi-sheet, filter, sort, undo
        │   └── xlsxCodec.ts           # model Workbook/Sheet/CellFmt, import/export xlsx, csv
        └── powerpoint/
            ├── PowerPointEditor.tsx   # Konva stage, Transformer, thumbnails, notes, slideshow + laser
            └── pptxCodec.ts           # model Deck/Slide/SlideElement, export pptxgenjs, import JSZip+DOMParser