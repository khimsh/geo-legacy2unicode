import { defineConfig } from "vite";

export default defineConfig({
  // Relative paths, so the page works under GitHub Pages' /geo-legacy2unicode/ or any other folder.
  base: "./",
  worker: { format: "es" },
  build: { target: "es2022" },
});
