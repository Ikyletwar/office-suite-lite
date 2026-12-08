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
