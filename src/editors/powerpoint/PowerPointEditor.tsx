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
                fontFamily: "Calibri, Segoe UI, sans-serif",
                fontSize: `${(el.fontSize ?? 20) * scale}px`,
                color: el.color ?? "#201F1E",
                fontWeight: el.bold ? 700 : 400,
                fontStyle: el.italic ? "italic" : "normal",
                textDecoration: el.underline ? "underline" : "none",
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
          const len = Math.hypot(el.w, el.h) * scale;
          const angle = (Math.atan2(el.h, el.w) * 180) / Math.PI;
          const stroke = el.color ?? "#201F1E";
          const head = el.type === "arrow" ? Math.min(18, len / 3) : 0;
          return (
            <svg
              key={el.id}
              width={Math.max(1, len)}
              height={Math.max(2, head + 4)}
              style={{
                position: "absolute",
                left: `${el.x * scale}px`,
                top: `${el.y * scale}px`,
                overflow: "visible",
                transformOrigin: "0 0",
                transform: `rotate(${angle}deg)`
              }}
            >
              <line x1={0} y1={0} x2={len} y2={0} stroke={stroke} strokeWidth={2} strokeLinecap="round" />
              {head > 0 && (
                <polygon points={`${len - head},${-head / 2} ${len},0 ${len - head},${head / 2}`} fill={stroke} />
              )}
            </svg>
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
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingText, setEditingText] = useState("");

  const holder = useRef<HTMLDivElement>(null);
  const stageRef = useRef<Konva.Stage | null>(null);
  const layerRef = useRef<Konva.Layer | null>(null);
  const trRef = useRef<Konva.Transformer | null>(null);
  const deckRef = useRef(deck);
  const indexRef = useRef(index);
  const selectedRef = useRef(selected);
  const onChangeRef = useRef(onChange);
  const history = useRef<{ past: Deck[]; future: Deck[] }>({ past: [], future: [] });
  const textRef = useRef<HTMLTextAreaElement>(null);
  onChangeRef.current = onChange;
  deckRef.current = deck;
  indexRef.current = index;
  selectedRef.current = selected;

  const slide = deck.slides[Math.min(index, deck.slides.length - 1)];
  const height = designHeight(deck.ratio);

  function patchDeck(next: Deck, record = true): void {
    if (record) {
      const past = history.current.past;
      past.push(deckRef.current);
      if (past.length > 50) past.shift();
      history.current.future = [];
    }
    setDeck(next);
  }

  function patchSlide(mutator: (input: Slide) => Slide, record = true): void {
    const current = deckRef.current;
    const sheets = current.slides.map((item, i) => (i === indexRef.current ? mutator(item) : item));
    patchDeck({ ...current, slides: sheets }, record);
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

  function commitTextEdit(): void {
    if (editingId === null) return;
    const id = editingId;
    const value = editingText;
    setEditingId(null);
    commitElement(id, { text: value });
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
        setSelected(null);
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
        setSelected(null);
        break;
      }
      case CMD.ppDeleteSlide: {
        if (current.slides.length < 2) break;
        const slides = current.slides.filter((_, i) => i !== indexRef.current);
        patchDeck({ ...current, slides });
        setIndex(Math.max(0, indexRef.current - 1));
        setSelected(null);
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
      case CMD.ppUnderline:
        if (target) {
          const el = currentSlide.elements.find((item) => item.id === target);
          if (el) {
            commitElement(
              target,
              id === CMD.ppBold
                ? { bold: !el.bold }
                : id === CMD.ppItalic
                  ? { italic: !el.italic }
                  : { underline: !el.underline }
            );
          }
        }
        break;
      case CMD.ppAlignLeft:
      case CMD.ppAlignCenter:
      case CMD.ppAlignRight:
        if (target) {
          commitElement(target, { align: id === CMD.ppAlignLeft ? "left" : id === CMD.ppAlignCenter ? "center" : "right" });
        }
        break;
      case CMD.ppDeleteObject:
        if (target) {
          patchSlide((item) => ({ ...item, elements: item.elements.filter((e) => e.id !== target) }));
          setSelected(null);
        }
        break;
      case CMD.undo: {
        const prev = history.current.past.pop();
        if (!prev) break;
        history.current.future.push(deckRef.current);
        setDeck(prev);
        break;
      }
      case CMD.redo: {
        const next = history.current.future.pop();
        if (!next) break;
        history.current.past.push(deckRef.current);
        setDeck(next);
        break;
      }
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
        setSelected(el.id);
        setEditingId(el.id);
        setEditingText(el.text ?? "");
      });
      node.on("dragend", () => {
        commitElement(el.id, { x: snap(node.x() - el.w / 2), y: snap(node.y() - el.h / 2) });
      });
      node.on("transformend", () => {
        const w = Math.max(20, snap(el.w * node.scaleX()));
        const h = Math.max(20, snap(el.h * node.scaleY()));
        const rotation = Math.round(node.rotation());
        const centreX = node.x();
        const centreY = node.y();
        node.scaleX(1);
        node.scaleY(1);
        commitElement(el.id, {
          x: snap(centreX - w / 2),
          y: snap(centreY - h / 2),
          w,
          h,
          rotation
        });
      });
    };

    slide.elements.forEach((el) => {
      const centreX = el.x + el.w / 2;
      const centreY = el.y + el.h / 2;
      const common = {
        x: centreX,
        y: centreY,
        rotation: el.rotation,
        draggable: true,
        offset: el.type === "circle" ? { x: 0, y: 0 } : { x: el.w / 2, y: el.h / 2 }
      };
      let node: Konva.Node | null = null;
      if (el.type === "text") {
        node = new Konva.Text({
          ...common,
          width: el.w,
          height: el.h,
          text: el.text ?? "",
          fontSize: el.fontSize ?? 20,
          fontFamily: "Calibri",
          fill: el.color ?? "#201F1E",
          fontStyle: `${el.bold ? "bold" : ""} ${el.italic ? "italic" : ""}`.trim() || "normal",
          textDecoration: el.underline ? "underline" : "",
          align: el.align ?? "left",
          verticalAlign: "top",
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
          radiusX: el.w / 2,
          radiusY: el.h / 2,
          fill: el.fill ?? "#C43E1C",
          stroke: el.color ?? "#8A2A12"
        });
      } else if (el.type === "triangle") {
        node = new Konva.Line({
          ...common,
          points: [el.w / 2, 0, el.w, el.h, 0, el.h],
          closed: true,
          fill: el.fill ?? "#C43E1C",
          stroke: el.color ?? "#8A2A12"
        });
      } else if (el.type === "line" || el.type === "arrow") {
        const points = [0, 0, el.w, el.h];
        const stroke = el.color ?? "#201F1E";
        node =
          el.type === "arrow"
            ? new Konva.Arrow({
                ...common,
                points,
                stroke,
                fill: stroke,
                strokeWidth: 2,
                lineCap: "round",
                pointerLength: 14,
                pointerWidth: 12,
                hitStrokeWidth: 24
              })
            : new Konva.Line({
                ...common,
                points,
                stroke,
                strokeWidth: 2,
                lineCap: "round",
                hitStrokeWidth: 24
              });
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
      layer.add(node as Konva.Shape);
      if (el.id === selected && transformer) transformer.nodes([node as Konva.Shape]);
    });
    layer.draw();
    transformer.moveToTop();
  }, [slide, selected, deck.ratio]);

  useEffect(() => {
    const fmt = slide.elements.find((el) => el.id === selected);
    store.setMeta({
      bold: !!fmt?.bold,
      italic: !!fmt?.italic,
      underline: !!fmt?.underline,
      fontSize: String(fmt?.fontSize ?? 20),
      color: fmt?.color ?? "#201F1E",
      alignLeft: (fmt?.align ?? "left") === "left",
      alignCenter: fmt?.align === "center",
      alignRight: fmt?.align === "right",
      bg: slide.bg,
      slide: `${index + 1} / ${deck.slides.length}`,
      info: `${slide.elements.length} objek · ${deck.slides.length} slide`,
      pageInfo: deck.ratio,
      zoom,
      selection: selected ? "1 objek dipilih" : "Tidak ada pilihan"
    });
  }, [slide, selected, index, deck.slides.length, deck.ratio, zoom]);

  useEffect(() => {
    if (!editingId) return;
    const area = textRef.current;
    if (!area) return;
    area.focus();
    area.select();
  }, [editingId]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent): void => {
      if (show !== null || editingId !== null) return;
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
      const target = selectedRef.current;
      if (!target) return;
      const current = deckRef.current.slides[indexRef.current];
      const el = current.elements.find((item) => item.id === target);
      if (!el) return;
      if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        patchSlide((item) => ({ ...item, elements: item.elements.filter((child) => child.id !== target) }));
        setSelected(null);
        return;
      }
      const step = e.shiftKey ? 10 : 1;
      const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
      const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
      if (dx !== 0 || dy !== 0) {
        e.preventDefault();
        commitElement(target, { x: Math.max(0, el.x + dx), y: Math.max(0, el.y + dy) });
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [show, editingId]);

  useEffect(() => {
    if (show === null) return;
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === "Escape") setShow(null);
      else if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") {
        e.preventDefault();
        setShow((v) => Math.min(deck.slides.length - 1, (v ?? 0) + 1));
      } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
        e.preventDefault();
        setShow((v) => Math.max(0, (v ?? 0) - 1));
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [show, deck.slides.length]);

  const showSlide = show !== null ? deck.slides[show] : null;
  const editingEl = editingId ? slide.elements.find((el) => el.id === editingId) ?? null : null;
  const showScale = showSlide
    ? Math.min((window.innerWidth - 80) / DESIGN.w, (window.innerHeight - 80) / height)
    : 1;

  return (
    <div class="pp-workspace">
      <div class="pp-thumbs">
        {deck.slides.map((item, i) => (
          <div key={item.id} class={`pp-thumb ${i === index ? "active" : ""}`} onClick={() => { commitTextEdit(); setIndex(i); setSelected(null); }}>
            <span class="pp-thumb-index">{i + 1}</span>
            <SlideView slide={item} ratio={deck.ratio} scale={0.132} />
          </div>
        ))}
      </div>
      <div class="pp-main">
        <div class="pp-canvas-scroll">
          <div class="pp-canvas-holder" style={{ transform: `scale(${zoom / 100})`, transformOrigin: "top center" }}>
            <div class="pp-stage" ref={holder} style={{ width: `${DESIGN.w}px`, height: `${height}px`, background: slide.bg }} />
            {editingEl && (
              <textarea
                ref={textRef}
                class="pp-textedit"
                value={editingText}
                style={{
                  left: `${editingEl.x}px`,
                  top: `${editingEl.y}px`,
                  width: `${editingEl.w}px`,
                  height: `${editingEl.h}px`,
                  fontSize: `${editingEl.fontSize ?? 20}px`,
                  color: editingEl.color ?? "#201F1E",
                  fontWeight: editingEl.bold ? 700 : 400,
                  fontStyle: editingEl.italic ? "italic" : "normal",
                  textDecoration: editingEl.underline ? "underline" : "none",
                  textAlign: editingEl.align ?? "left"
                }}
                onInput={(e) => setEditingText((e.target as HTMLTextAreaElement).value)}
                onBlur={commitTextEdit}
                onKeyDown={(e) => {
                  if (e.key === "Escape") {
                    e.preventDefault();
                    setEditingId(null);
                    setSelected(editingEl.id);
                  }
                }}
              />
            )}
          </div>
        </div>
        <div class="pp-notes">
          <span>Speaker Notes</span>
          <textarea value={slide.notes} onInput={(e) => patchSlide((item) => ({ ...item, notes: (e.target as HTMLTextAreaElement).value }), false)} />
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
