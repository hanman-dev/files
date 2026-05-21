// vite.config.ts
import { defineConfig } from "file:///C:/workspace/own/han-xlsx/node_modules/.pnpm/vite@4.5.14_@types+node@20.19.39/node_modules/vite/dist/node/index.js";
import dts from "file:///C:/workspace/own/han-xlsx/node_modules/.pnpm/vite-plugin-dts@3.9.1_@types+node@20.19.39_typescript@5.9.3_vite@4.5.14/node_modules/vite-plugin-dts/dist/index.mjs";
import { resolve } from "path";
var __vite_injected_original_dirname = "C:\\workspace\\own\\han-xlsx\\packages\\han-xlsx-node";
var vite_config_default = defineConfig({
  test: {
    include: ["src/**/*.{test,spec}.ts"],
    environment: "node"
  },
  plugins: [
    dts({
      insertTypesEntry: true
    })
  ],
  build: {
    lib: {
      entry: resolve(__vite_injected_original_dirname, "src/index.ts"),
      name: "HanXlsxNode",
      formats: ["es", "cjs"],
      fileName: (format) => format === "es" ? "han-xlsx-node.js" : "han-xlsx-node.cjs"
    },
    rollupOptions: {
      external: ["@hannndler/xlsx-core", "fflate"],
      output: {
        globals: {
          "@hannndler/xlsx-core": "HanXlsxCore",
          fflate: "fflate"
        }
      }
    }
  }
});
export {
  vite_config_default as default
};
//# sourceMappingURL=data:application/json;base64,ewogICJ2ZXJzaW9uIjogMywKICAic291cmNlcyI6IFsidml0ZS5jb25maWcudHMiXSwKICAic291cmNlc0NvbnRlbnQiOiBbImNvbnN0IF9fdml0ZV9pbmplY3RlZF9vcmlnaW5hbF9kaXJuYW1lID0gXCJDOlxcXFx3b3Jrc3BhY2VcXFxcb3duXFxcXGhhbi14bHN4XFxcXHBhY2thZ2VzXFxcXGhhbi14bHN4LW5vZGVcIjtjb25zdCBfX3ZpdGVfaW5qZWN0ZWRfb3JpZ2luYWxfZmlsZW5hbWUgPSBcIkM6XFxcXHdvcmtzcGFjZVxcXFxvd25cXFxcaGFuLXhsc3hcXFxccGFja2FnZXNcXFxcaGFuLXhsc3gtbm9kZVxcXFx2aXRlLmNvbmZpZy50c1wiO2NvbnN0IF9fdml0ZV9pbmplY3RlZF9vcmlnaW5hbF9pbXBvcnRfbWV0YV91cmwgPSBcImZpbGU6Ly8vQzovd29ya3NwYWNlL293bi9oYW4teGxzeC9wYWNrYWdlcy9oYW4teGxzeC1ub2RlL3ZpdGUuY29uZmlnLnRzXCI7Ly8vIDxyZWZlcmVuY2UgdHlwZXM9XCJ2aXRlc3RcIiAvPlxuaW1wb3J0IHsgZGVmaW5lQ29uZmlnIH0gZnJvbSBcInZpdGVcIjtcbmltcG9ydCBkdHMgZnJvbSBcInZpdGUtcGx1Z2luLWR0c1wiO1xuaW1wb3J0IHsgcmVzb2x2ZSB9IGZyb20gXCJwYXRoXCI7XG5cbmV4cG9ydCBkZWZhdWx0IGRlZmluZUNvbmZpZyh7XG4gIHRlc3Q6IHtcbiAgICBpbmNsdWRlOiBbXCJzcmMvKiovKi57dGVzdCxzcGVjfS50c1wiXSxcbiAgICBlbnZpcm9ubWVudDogXCJub2RlXCIsXG4gIH0sXG4gIHBsdWdpbnM6IFtcbiAgICBkdHMoe1xuICAgICAgaW5zZXJ0VHlwZXNFbnRyeTogdHJ1ZSxcbiAgICB9KSxcbiAgXSxcbiAgYnVpbGQ6IHtcbiAgICBsaWI6IHtcbiAgICAgIGVudHJ5OiByZXNvbHZlKF9fZGlybmFtZSwgXCJzcmMvaW5kZXgudHNcIiksXG4gICAgICBuYW1lOiBcIkhhblhsc3hOb2RlXCIsXG4gICAgICBmb3JtYXRzOiBbXCJlc1wiLCBcImNqc1wiXSxcbiAgICAgIGZpbGVOYW1lOiAoZm9ybWF0KSA9PlxuICAgICAgICBmb3JtYXQgPT09IFwiZXNcIiA/IFwiaGFuLXhsc3gtbm9kZS5qc1wiIDogXCJoYW4teGxzeC1ub2RlLmNqc1wiLFxuICAgIH0sXG4gICAgcm9sbHVwT3B0aW9uczoge1xuICAgICAgZXh0ZXJuYWw6IFtcIkBoYW5ubmRsZXIveGxzeC1jb3JlXCIsIFwiZmZsYXRlXCJdLFxuICAgICAgb3V0cHV0OiB7XG4gICAgICAgIGdsb2JhbHM6IHtcbiAgICAgICAgICBcIkBoYW5ubmRsZXIveGxzeC1jb3JlXCI6IFwiSGFuWGxzeENvcmVcIixcbiAgICAgICAgICBmZmxhdGU6IFwiZmZsYXRlXCIsXG4gICAgICAgIH0sXG4gICAgICB9LFxuICAgIH0sXG4gIH0sXG59KTtcbiJdLAogICJtYXBwaW5ncyI6ICI7QUFDQSxTQUFTLG9CQUFvQjtBQUM3QixPQUFPLFNBQVM7QUFDaEIsU0FBUyxlQUFlO0FBSHhCLElBQU0sbUNBQW1DO0FBS3pDLElBQU8sc0JBQVEsYUFBYTtBQUFBLEVBQzFCLE1BQU07QUFBQSxJQUNKLFNBQVMsQ0FBQyx5QkFBeUI7QUFBQSxJQUNuQyxhQUFhO0FBQUEsRUFDZjtBQUFBLEVBQ0EsU0FBUztBQUFBLElBQ1AsSUFBSTtBQUFBLE1BQ0Ysa0JBQWtCO0FBQUEsSUFDcEIsQ0FBQztBQUFBLEVBQ0g7QUFBQSxFQUNBLE9BQU87QUFBQSxJQUNMLEtBQUs7QUFBQSxNQUNILE9BQU8sUUFBUSxrQ0FBVyxjQUFjO0FBQUEsTUFDeEMsTUFBTTtBQUFBLE1BQ04sU0FBUyxDQUFDLE1BQU0sS0FBSztBQUFBLE1BQ3JCLFVBQVUsQ0FBQyxXQUNULFdBQVcsT0FBTyxxQkFBcUI7QUFBQSxJQUMzQztBQUFBLElBQ0EsZUFBZTtBQUFBLE1BQ2IsVUFBVSxDQUFDLHdCQUF3QixRQUFRO0FBQUEsTUFDM0MsUUFBUTtBQUFBLFFBQ04sU0FBUztBQUFBLFVBQ1Asd0JBQXdCO0FBQUEsVUFDeEIsUUFBUTtBQUFBLFFBQ1Y7QUFBQSxNQUNGO0FBQUEsSUFDRjtBQUFBLEVBQ0Y7QUFDRixDQUFDOyIsCiAgIm5hbWVzIjogW10KfQo=
