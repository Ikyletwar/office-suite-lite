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

const ResizableImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      width: {
        default: null,
        parseHTML: (element: HTMLElement) => element.getAttribute("width") ?? null,
        renderHTML: (attributes: Record<string, unknown>) =>
          attributes.width ? { width: attributes.width, style: `width:${attributes.width}px` } : {}
      }
    };
  },
  addNodeView() {
    return ({ node, editor, getPos }: any) => {
      const wrapper = document.createElement("span");
      wrapper.className = "img-wrap";
      const img = document.createElement("img");
      img.src = node.attrs.src;
      img.alt = node.attrs.alt ?? "";
      if (node.attrs.width) img.style.width = `${node.attrs.width}px`;
      const handle = document.createElement("span");
      handle.className = "img-handle";
      wrapper.append(img, handle);

      let startX = 0;
      let startW = 0;
      const onMove = (event: MouseEvent): void => {
        const next = Math.max(40, Math.round(startW + event.clientX - startX));
        img.style.width = `${next}px`;
      };
      const onUp = (): void => {
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
        const width = Math.round(img.getBoundingClientRect().width);
        const pos = getPos();
        if (typeof pos !== "number") return;
        editor.view.dispatch(editor.view.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, width }));
      };
      handle.addEventListener("mousedown", (event) => {
        event.preventDefault();
        event.stopPropagation();
        startX = event.clientX;
        startW = img.getBoundingClientRect().width;
        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      });

      return {
        dom: wrapper,
        update(updated: any) {
          if (updated.type.name !== node.type.name) return false;
          img.src = updated.attrs.src;
          img.style.width = updated.attrs.width ? `${updated.attrs.width}px` : "auto";
          return true;
        }
      };
    };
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
      case CMD.wGrow:
      case CMD.wShrink: {
        const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48];
        const raw = (editorRef.current?.getAttributes("textStyle") as { fontSize?: string } | undefined)?.fontSize ?? "11";
        const current = Number(String(raw).replace("px", "")) || 11;
        const next =
          id === CMD.wGrow
            ? sizes.find((size) => size > current) ?? 48
            : [...sizes].reverse().find((size) => size < current) ?? 8;
        chain().setFontSize(`${next}px`).run();
        break;
      }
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
        ResizableImage.configure({ inline: false, allowBase64: true }),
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
          onMouseDown={(e) => {
            const ed = editorRef.current;
            if (!ed) return;
            const target = e.target as HTMLElement;
            if (target.closest(".ProseMirror")) return;
            e.preventDefault();
            ed.chain().focus("end").run();
          }}
        >
          <div class="word-content" ref={host} />
        </div>
      </div>
    </div>
  );
}
