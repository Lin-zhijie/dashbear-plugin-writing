import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import path from "node:path";

export default defineConfig({
  plugins: [react()],
  base: "./",
  root: path.resolve("src/ui"),
  build: {
    target: "es2022",
    outDir: path.resolve("dist-ui"),
    emptyOutDir: true,
    sourcemap: false,
  },
});
