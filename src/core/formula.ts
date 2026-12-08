export type CellError = { __err: string };
export type Scalar = number | string | boolean | Date;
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
  if (v instanceof Date) return v.getTime();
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
    const n = toNum(scalar(args[0]()));
    return isErr(n) ? n : Math.abs(n);
  },
  SQRT: (args) => {
    const n = toNum(scalar(args[0]()));
    if (isErr(n)) return n;
    return n < 0 ? err(ERR.num) : Math.sqrt(n);
  },
  POWER: (args) => {
    const a = toNum(scalar(args[0]()));
    const b = toNum(scalar(args[1]()));
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    const r = Math.pow(a, b);
    return Number.isFinite(r) ? r : err(ERR.num);
  },
  ROUND: (args) => {
    const a = toNum(scalar(args[0]()));
    const d = args.length > 1 ? toNum(scalar(args[1]())) : 0;
    if (isErr(a)) return a;
    if (isErr(d)) return d;
    const f = Math.pow(10, Math.trunc(d));
    return Math.round(a * f) / f;
  },
  IF: (args) => {
    const cond = scalar(args[0]());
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
