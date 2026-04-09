import { defineConfig } from "vite";
import dts from "vite-plugin-dts";
import { resolve } from "path";

export default defineConfig({
  plugins: [
    dts({
      insertTypesEntry: true,
    }),
  ],
  build: {
    lib: {
      entry: resolve(__dirname, "src/index.ts"),
      name: "HanXlsxBrowser",
      formats: ["es", "cjs"],
      fileName: (format) =>
        format === "es" ? "han-xlsx-browser.js" : "han-xlsx-browser.cjs",
    },
    rollupOptions: {
      external: ["@hannndler/xlsx-core", "fflate", "file-saver"],
      output: {
        globals: {
          "@hannndler/xlsx-core": "HanXlsxCore",
          fflate: "fflate",
          "file-saver": "saveAs",
        },
      },
    },
  },
});
