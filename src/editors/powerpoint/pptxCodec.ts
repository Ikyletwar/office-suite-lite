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
  underline?: boolean;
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
          underline: !!el.underline,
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

function xfrmOf(el: Element): { x: number; y: number; w: number; h: number; rot: number } | null {
  const xfrm = el.getElementsByTagName("p:xfrm")[0] ?? el.getElementsByTagName("a:xfrm")[0];
  if (!xfrm) return null;
  const off = xfrm.getElementsByTagName("a:off")[0];
  const ext = xfrm.getElementsByTagName("a:ext")[0];
  if (!off || !ext) return null;
  return {
    x: Number(off.getAttribute("x") || 0),
    y: Number(off.getAttribute("y") || 0),
    w: Number(ext.getAttribute("cx") || 0),
    h: Number(ext.getAttribute("cy") || 0),
    rot: Number(xfrm.getAttribute("rot") || 0) / 60000
  };
}

function textAlignOf(sp: Element): "left" | "center" | "right" {
  const algn = sp.getElementsByTagName("a:pPr")[0]?.getAttribute("algn") ?? "";
  if (algn === "ctr") return "center";
  if (algn === "r") return "right";
  return "left";
}

function lineColorOf(sp: Element): string | null {
  const ln = sp.getElementsByTagName("a:ln")[0];
  const clr = ln?.getElementsByTagName("a:srgbClr")[0];
  const val = clr?.getAttribute("val");
  return val ? `#${val.toUpperCase()}` : null;
}

function hasArrowEnd(sp: Element): boolean {
  const tail = sp.getElementsByTagName("a:tailEnd")[0]?.getAttribute("type") ?? "none";
  const head = sp.getElementsByTagName("a:headEnd")[0]?.getAttribute("type") ?? "none";
  return tail !== "none" || head !== "none";
}

function paragraphsOf(sp: Element): string[] {
  return Array.from(sp.getElementsByTagName("a:p")).map((p) =>
    Array.from(p.getElementsByTagName("a:t"))
      .map((node) => node.textContent ?? "")
      .join("")
  );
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
    const relsPath = name.replace("/slides/", "/slides/_rels/") + ".rels";
    const rels = await readRels(zip, relsPath);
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
      const underline = runProps ? (runProps.getAttribute("u") ?? "none") !== "none" : false;
      const isLineShape = geometry === "line" || geometry === "straightConnector1" || (!text && hasArrowEnd(sp));
      const type: ElementType = text
        ? "text"
        : geometry === "ellipse"
          ? "circle"
          : geometry === "triangle"
            ? "triangle"
            : isLineShape
              ? hasArrowEnd(sp)
                ? "arrow"
                : "line"
              : "rect";
      elements.push({
        id: uid("el"),
        type,
        x: px(box.x, DESIGN.w, slideWEmu),
        y: px(box.y, height, slideHEmu),
        w: Math.max(8, px(box.w, DESIGN.w, slideWEmu)),
        h: Math.max(8, px(box.h, height, slideHEmu)),
        rotation: Math.round(box.rot),
        text: text || undefined,
        fontSize: sizeAttr > 0 ? (sizeAttr / 100) / 0.75 : 20,
        color: isLineShape ? lineColorOf(sp) ?? color : color,
        fill: fill ?? "#C43E1C",
        bold,
        italic,
        underline,
        align: textAlignOf(sp)
      });
    });

    Array.from(doc.getElementsByTagName("p:cxnSp")).forEach((cxn) => {
      const box = xfrmOf(cxn);
      if (!box) return;
      const tail = cxn.getElementsByTagName("a:tailEnd")[0]?.getAttribute("type") ?? "none";
      const head = cxn.getElementsByTagName("a:headEnd")[0]?.getAttribute("type") ?? "none";
      const lineNode = cxn.getElementsByTagName("a:ln")[0];
      const lineColor = lineNode?.getElementsByTagName("a:srgbClr")[0]?.getAttribute("val");
      elements.push({
        id: uid("el"),
        type: tail !== "none" || head !== "none" ? "arrow" : "line",
        x: px(box.x, DESIGN.w, slideWEmu),
        y: px(box.y, height, slideHEmu),
        w: Math.max(8, px(box.w, DESIGN.w, slideWEmu)),
        h: Math.max(8, px(box.h, height, slideHEmu)),
        rotation: Math.round(box.rot),
        color: lineColor ? `#${lineColor.toUpperCase()}` : "#201F1E"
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
        rotation: Math.round(box.rot),
        src: `data:${mimeOf(mediaPath)};base64,${base64}`
      });
    }

    let notes = "";
    const notesRel = Object.values(rels).find((target) => target.includes("notesSlide"));
    const notesPath = notesRel ? resolvePath("ppt/slides", notesRel) : `ppt/notesSlides/notesSlide${index + 1}.xml`;
    const notesFile = zip.file(notesPath);
    if (notesFile) {
      const notesDoc = new DOMParser().parseFromString(await notesFile.async("string"), "application/xml");
      const body = Array.from(notesDoc.getElementsByTagName("p:sp")).filter((sp) => {
        const kind = sp.getElementsByTagName("p:ph")[0]?.getAttribute("type") ?? "body";
        return kind === "body" || kind === "obj";
      });
      notes = body
        .flatMap((sp) => paragraphsOf(sp))
        .map((line) => line.trim())
        .filter((line) => line.length > 0)
        .join("\n")
        .trim();
    }

    slides.push({ id: uid("slide"), elements, bg, notes });
  }

  return { slides: slides.length ? slides : [blankSlide("blank")], ratio };
}
