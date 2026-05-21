/// <reference types="vitest" />
import { defineConfig } from "vite";
import dts from "vite-plugin-dts";
import { resolve } from "path";

export default defineConfig({
  test: {
    include: ["src/**/*.{test,spec}.ts"],
    environment: "node",
  },
  plugins: [
    dts({
      insertTypesEntry: true,
    }),
  ],
  build: {
    lib: {
      entry: resolve(__dirname, "src/index.ts"),
      name: "HanXlsxNode",
      formats: ["es", "cjs"],
      fileName: (format) =>
        format === "es" ? "han-xlsx-node.js" : "han-xlsx-node.cjs",
    },
    rollupOptions: {
      external: ["@hannndler/xlsx-core", "fflate"],
      output: {
        globals: {
          "@hannndler/xlsx-core": "HanXlsxCore",
          fflate: "fflate",
        },
      },
    },
  },
});
