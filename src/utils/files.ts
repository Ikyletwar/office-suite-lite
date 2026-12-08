import DOMPurify from "dompurify";
import { assertFileSize } from "../core/storage";

export function pickFile(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = accept;
    input.style.display = "none";
    document.body.appendChild(input);
    input.addEventListener(
      "change",
      () => {
        const file = input.files && input.files[0] ? input.files[0] : null;
        input.remove();
        resolve(file);
      },
      { once: true }
    );
    input.click();
  });
}

export async function readChecked(file: File): Promise<ArrayBuffer> {
  assertFileSize(file);
  return file.arrayBuffer();
}

export function fetchSafe<T extends File>(file: T): T {
  assertFileSize(file);
  return file;
}

export function downloadBlob(blob: Blob, filename: string): void {
  let url = "";
  try {
    url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.rel = "noopener";
    document.body.appendChild(a);
    a.click();
    a.remove();
  } finally {
    if (url) URL.revokeObjectURL(url);
  }
}

export function readAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error("Gagal membaca berkas gambar."));
    reader.readAsDataURL(file);
  });
}

export function sanitizeHtml(html: string): string {
  return DOMPurify.sanitize(html, {
    ADD_ATTR: ["data-page-break", "colspan", "rowspan"],
    ADD_DATA_URI_TAGS: ["img"],
    FORBID_TAGS: ["script", "style", "iframe", "object", "embed", "form"],
    FORBID_ATTR: ["onerror", "onload", "onclick"]
  });
}

export function stripExtension(name: string): string {
  const i = name.lastIndexOf(".");
  return i > 0 ? name.slice(0, i) : name;
}

export function safeName(name: string, fallback: string): string {
  const clean = name.replace(/[\\/:*?"<>|]+/g, "_").trim();
  return clean.length ? clean : fallback;
}
