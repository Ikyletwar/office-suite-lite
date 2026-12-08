import { defineConfig } from "vite";
import preact from "@preact/preset-vite";

export default defineConfig({
  base: "./",
  plugins: [preact()],
  server: { port: 5173, strictPort: true },
  build: {
    target: "es2022",
    cssCodeSplit: true,
    sourcemap: false,
    chunkSizeWarningLimit: 1600,
    rollupOptions: {
      output: {
        manualChunks(id: string) {
          if (!id.includes("node_modules")) return undefined;
          if (id.includes("@tiptap") || id.includes("prosemirror") || id.includes("mammoth") || id.includes("/docx/")) return "word-engine";
          if (id.includes("/xlsx/") || id.includes("cfb") || id.includes("ssf")) return "excel-engine";
          if (id.includes("/konva/") || id.includes("pptxgenjs") || id.includes("/jszip/")) return "ppt-engine";
          return undefined;
        }
      }
    }
  }
});
