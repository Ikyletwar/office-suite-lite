# Office Suite Lite

A tiny, 100% client-side Office suite for the browser: **Word, Excel and PowerPoint** in one app, with a classic Office ribbon UI. No server, no uploads, no accounts — documents are edited in your browser and auto-saved locally.

![Office Suite Lite demo](assets/demo.gif)

![Word](assets/word.png)

![Excel](assets/excel.png)

![PowerPoint](assets/powerpoint.png)

## Features

### Word
- Rich text editing (Tiptap, headless) inside an A4/Letter page with margins, ruler, zoom, page and web layout.
- Bold / italic / underline / strike, font family, font size, colors, highlight, alignment, headings, bullet and numbered lists.
- Insert images with a drag handle to resize them; target size is kept in the exported `.docx`.
- Import `.docx` with `mammoth`, export `.docx` with `docx`.
- Click anywhere on the page to start typing.

### Excel
- Virtualized grid: 2000 rows × 702 columns, multi-sheet, frozen panes, gridlines, zoom.
- In-house formula engine (clean-room, no GPL code): parser, ~40 functions, Excel-style errors (`#DIV/0!`, `#NAME?`, `#VALUE!`, …).
- Editing works like a spreadsheet: type to replace, `F2`/double-click to edit and see the formula, arrow keys move the caret.
- Styling (bold, italic, underline, color, fill, alignment, number format), borders, filter, sort, fill handle, undo/redo.
- Import/export `.xlsx` (SheetJS CE) and export `.csv`.

### PowerPoint
- Konva canvas with draggable/resizable/rotatable shapes, text and images; slide thumbnails and speaker notes.
- Slide layouts, duplicate/delete/reorder-safe editing, slide size 16:9 or 4:3, background color.
- Inline text editing, alignment, underline, z-order, undo/redo, arrow-key nudge, `Delete`.
- Full-screen slideshow with laser pointer (`Esc` to exit).
- Import `.pptx` (JSZip + DOMParser) and export `.pptx` (PptxGenJS).

### App shell
- Classic ribbon: File backstage, tabs and groups per app, Quick Access Toolbar, live status bar.
- Lazy-loaded editors (< 1 s per app) so the initial page stays tiny.
- Debounced auto-save (1500 ms) to IndexedDB via `idb-keyval`, with an in-memory fallback (private mode works).
- 25 MB file cap, DOMPurify on every imported HTML, object URLs always revoked.
- Print / “Save as PDF” via the browser dialog.

## Tech stack

| Area | Choice |
| --- | --- |
| UI | Preact 10 + TypeScript 5.9 |
| Build | Vite 8 + `@preact/preset-vite` |
| Styling | Plain CSS with CSS variables (no Tailwind) |
| Word | Tiptap 3, `mammoth`, `docx` |
| Excel | SheetJS CE, in-house formula engine |
| PowerPoint | Konva 10, `pptxgenjs`, `jszip` |
| Storage | `idb-keyval` |
| Sanitizing | `dompurify` |

All libraries are MIT, Apache-2.0 or BSD licensed. No GPL/AGPL dependencies.

## Getting started

```bash
npm install
npm run dev      # http://localhost:5173
npm run build    # production build in dist/
npm run preview  # preview the build on http://localhost:4173
```

No environment variables, no backend.

## Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| `Ctrl/Cmd + S` | Save (download / auto-save) |
| `Ctrl/Cmd + Z` / `Ctrl + Y` | Undo / redo |
| `Ctrl/Cmd + B` / `I` / `U` | Bold / italic / underline |
| `Ctrl/Cmd + Shift + >` or `Ctrl + ]` | Grow font size |
| `Ctrl/Cmd + Shift + <` or `Ctrl + [` | Shrink font size |
| `Ctrl/Cmd + E` / `L` / `R` / `J` | Align center / left / right / justify (Word) |
| `Ctrl/Cmd + Shift + 7` / `8` | Numbered / bullet list |
| `Ctrl + Alt + 1` / `2` / `3` | Heading 1 / 2 / 3 |
| `F2` / double-click | Edit cell / text box in place |

## Project structure

```
src/
├── App.tsx                    # shell, lazy router, backstage, shortcuts
├── core/                      # commands, store bridge, storage, formula engine
├── components/ribbon/         # ribbon config + renderer
├── editors/
│   ├── word/                  # WordEditor.tsx, docxCodec.ts
│   ├── excel/                 # ExcelEditor.tsx, xlsxCodec.ts
│   └── powerpoint/            # PowerPointEditor.tsx, pptxCodec.ts
├── styles/office-ribbon.css
└── utils/files.ts
```

## Limitations

- Import is best-effort: charts, SmartArt, grouped shapes, animations and transitions in `.pptx` are not preserved, and complex `.docx` layouts are simplified.
- Everything runs in memory in the browser tab; very large files may be slow.

## License

MIT — see [LICENSE](LICENSE).
