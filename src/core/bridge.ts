import { useEffect, useState } from "preact/hooks";

export type AppKind = "word" | "excel" | "pp";
export type MetaValue = string | number | boolean | undefined;
export type RibbonMeta = Record<string, MetaValue>;

export interface EditorBridge {
  run(id: string, arg?: unknown): void;
}

type Listener = () => void;

class OfficeStore {
  bridge: EditorBridge | null = null;
  meta: RibbonMeta = {};
  private listeners = new Set<Listener>();

  subscribe(fn: Listener): () => void {
    this.listeners.add(fn);
    return () => {
      this.listeners.delete(fn);
    };
  }

  private emit(): void {
    for (const fn of Array.from(this.listeners)) fn();
  }

  setBridge(bridge: EditorBridge | null): void {
    this.bridge = bridge;
    this.emit();
  }

  setMeta(patch: RibbonMeta): void {
    this.meta = { ...this.meta, ...patch };
    this.emit();
  }

  resetMeta(): void {
    this.meta = {};
    this.emit();
  }

  run(id: string, arg?: unknown): void {
    if (this.bridge) this.bridge.run(id, arg);
  }
}

export const store = new OfficeStore();

export function useStoreTick(): void {
  const [, setTick] = useState(0);
  useEffect(() => store.subscribe(() => setTick((t) => t + 1)), []);
}
