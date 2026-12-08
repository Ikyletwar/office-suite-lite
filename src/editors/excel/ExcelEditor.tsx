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
  const formulaRef = useRef<HTMLInputElement>(null);
  const editRef = useRef<HTMLInputElement>(null);
  const closing = useRef(false);
  const wantCellFocus = useRef(false);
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
  const activeKey = `${colName(sel.c1)}${sel.r1 + 1}`;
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
          if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
          if (v instanceof Date) return v.toISOString();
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
    closing.current = true;
    setCell(activeKey, value);
    setEditing(null);
    const r = Math.min(ROWS - 1, Math.max(0, selRef.current.r1 + dr));
    const c = Math.min(COLS - 1, Math.max(0, selRef.current.c1 + dc));
    setSel({ r1: r, c1: c, r2: r, c2: c });
  }

  function startEdit(value: string): void {
    closing.current = false;
    wantCellFocus.current = true;
    setEditing(value);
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
        startEdit(sheet.cells[`${colName(box.c1)}${box.r1 + 1}`] ?? "");
        break;
      case "F2":
        e.preventDefault();
        startEdit(sheet.cells[`${colName(box.c1)}${box.r1 + 1}`] ?? "");
        break;
      case "Delete":
      case "Backspace":
        e.preventDefault();
        run(CMD.xClear);
        break;
      default:
        if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
          e.preventDefault();
          startEdit(e.key);
        }
        break;
    }
  }

  const runRef = useRef(run);
  runRef.current = run;

  useEffect(() => {
    if (editing === null || !wantCellFocus.current) return;
    wantCellFocus.current = false;
    const input = editRef.current;
    if (!input) return;
    input.focus();
    const end = input.value.length;
    input.setSelectionRange(end, end);
  }, [editing]);

  useEffect(() => {
    store.setBridge({ run: (id, arg) => runRef.current(id, arg) });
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

  const renderCell = (r: number, c: number, top: number) => {
    const key = `${colName(c)}${r + 1}`;
    const raw = sheet.cells[key] ?? "";
    const fmt = sheet.formats[key] ?? {};
    const value = raw === "" ? "" : engine.value(key);
    const isEditing = editing !== null && r === sel.r1 && c === sel.c1;
    const draft = editing ?? "";
    const text = raw === "" ? "" : formatValue(value, fmt.num);
    return (
      <div
        key={key}
        class={`xl-cell ${gridlines ? "grid" : "nogrid"} ${selectionClass(r, c)} ${fmt.border ? "bordered" : ""} ${isEditing ? "editing" : ""}`}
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
          if (editing !== null) commitEdit(editing, 0, 0);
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
        onDblClick={(e) => {
          e.stopPropagation();
          drag.current = null;
          setSel({ r1: r, c1: c, r2: r, c2: c });
          startEdit(raw);
        }}
      >
        {isEditing ? (
          <input
            ref={editRef}
            class="xl-cell-input"
            value={draft}
            onMouseDown={(e) => e.stopPropagation()}
            onInput={(e) => setEditing((e.target as HTMLInputElement).value)}
            onKeyDown={(e) => {
              e.stopPropagation();
              if (e.key === "Enter") {
                e.preventDefault();
                commitEdit(draft, e.shiftKey ? -1 : 1, 0);
              } else if (e.key === "Tab") {
                e.preventDefault();
                commitEdit(draft, 0, e.shiftKey ? -1 : 1);
              } else if (e.key === "Escape") {
                e.preventDefault();
                closing.current = true;
                setEditing(null);
                gridRef.current?.focus();
              }
            }}
            onBlur={() => {
              if (editing !== null && !closing.current) commitEdit(editing, 0, 0);
            }}
          />
        ) : (
          text
        )}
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
          ref={formulaRef}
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
          onMouseDown={(e) => {
            if (e.target === e.currentTarget) gridRef.current?.focus();
          }}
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
