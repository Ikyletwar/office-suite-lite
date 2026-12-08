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
      const ownsFormat =
        key === "b" ||
        key === "i" ||
        key === "u" ||
        key === "e" ||
        key === "l" ||
        key === "r" ||
        key === "j" ||
        (key === "x" && e.shiftKey) ||
        (e.shiftKey && (e.code === "Digit7" || e.code === "Digit8")) ||
        (e.altKey && (e.code === "Digit1" || e.code === "Digit2" || e.code === "Digit3"));
      if (ownsFormat) e.stopPropagation();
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
        if (current === "word" && e.shiftKey) {
          e.preventDefault();
          store.run(CMD.wStrike);
        } else {
          store.run(CMD.cut);
        }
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
        store.run(current === "word" ? CMD.wUnderline : current === "pp" ? CMD.ppUnderline : CMD.xUnderline);
      } else if (current === "pp" && (key === "e" || key === "l" || key === "r")) {
        e.preventDefault();
        store.run(key === "e" ? CMD.ppAlignCenter : key === "l" ? CMD.ppAlignLeft : CMD.ppAlignRight);
      } else if (current === "word" && (key === "e" || key === "l" || key === "r" || key === "j")) {
        e.preventDefault();
        store.run(key === "e" ? CMD.wCenter : key === "l" ? CMD.wLeft : key === "r" ? CMD.wRight : CMD.wJustify);
      } else if (current === "word" && e.shiftKey && (e.code === "Digit7" || e.code === "Digit8")) {
        e.preventDefault();
        store.run(e.code === "Digit7" ? CMD.wOrdered : CMD.wBullet);
      } else if (current === "word" && e.altKey && (e.code === "Digit1" || e.code === "Digit2" || e.code === "Digit3")) {
        e.preventDefault();
        store.run(e.code === "Digit1" ? CMD.wH1 : e.code === "Digit2" ? CMD.wH2 : CMD.wH3);
      } else if (current === "word" && e.shiftKey && (e.key === ">" || e.key === ".")) {
        e.preventDefault();
        store.run(CMD.wGrow);
      } else if (current === "word" && e.shiftKey && e.key === "<") {
        e.preventDefault();
        store.run(CMD.wShrink);
      } else if (current === "word" && e.key === "]") {
        e.preventDefault();
        store.run(CMD.wGrow);
      } else if (current === "word" && e.key === "[") {
        e.preventDefault();
        store.run(CMD.wShrink);
      }
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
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
