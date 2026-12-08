import { resolve } from "node:path";
import { defineConfig } from "vite";

export default defineConfig({
  base: "./",
  publicDir: false,
  build: {
    outDir: "dist-lib",
    lib: {
      entry: resolve(import.meta.dirname, "src/library.ts"),
      formats: ["es"],
      fileName: "index",
      cssFileName: "style",
    },
  },
});
