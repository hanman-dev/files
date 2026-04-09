/// <reference types="vitest" />
import { defineConfig } from "vite";
import dts from "vite-plugin-dts";
import { resolve } from "path";

export default defineConfig({
  test: {
    include: ["src/**/*.{test,spec}.ts"],
  },
  plugins: [
    dts({
      insertTypesEntry: true,
    }),
  ],
  build: {
    lib: {
      entry: resolve(__dirname, "src/index.ts"),
      name: "HanXlsxCore",
      formats: ["es", "cjs"],
      fileName: (format) =>
        format === "es" ? "han-xlsx-core.js" : "han-xlsx-core.cjs",
    },
    rollupOptions: {
      external: ["fflate"],
      output: {
        globals: {
          fflate: "fflate",
        },
      },
    },
  },
  resolve: {
    alias: {
      "@": resolve(__dirname, "src"),
    },
  },
});
