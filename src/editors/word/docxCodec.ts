import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  PageOrientation,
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
  underline?: { type: "single" };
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
  if (deco.includes("underline")) s.underline = { type: "single" };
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
  if (tag === "i" || tag === "em") return { ...base, italics: true };
  if (tag === "u" || tag === "ins") return { ...base, underline: { type: "single" } };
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
            transformation: (() => {
              const parsed = Number(el.getAttribute("width") ?? 0);
              const width = parsed > 0 ? parsed : 360;
              return { width, height: Math.round(width * 0.667) };
            })()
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
