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
