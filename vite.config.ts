import { resolve } from "node:path";
import { defineConfig } from "vitest/config";

export default defineConfig({
  build: {
    rollupOptions: {
      input: {
        editor: resolve(import.meta.dirname, "index.html"),
        editorEn: resolve(import.meta.dirname, "en/index.html"),
        product: resolve(import.meta.dirname, "about/index.html"),
        productEn: resolve(import.meta.dirname, "en/about/index.html"),
      },
      output: {
        assetFileNames: ({ names }) => {
          if (names.includes("workbook.png")) return "social-preview.png";
          if (names.includes("workbook-en.png")) return "social-preview-en.png";
          return "assets/[name]-[hash][extname]";
        },
      },
    },
  },
  test: {
    environment: "happy-dom",
    include: ["tests/**/*.test.ts"],
  },
});
