/**
 * Vite configuration of the studio (the GitHub Pages site).
 */
import { defineConfig } from "vite";

export default defineConfig({
  base: "./",
  build: { outDir: "dist", emptyOutDir: true, target: "es2020" },
});
