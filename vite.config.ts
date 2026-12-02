import { defineConfig, type Plugin } from "vite";

const FIRST_YEAR = 2026;

// Stamps the footer's copyright years and "updated" date into index.html at build time, so they need no script.
function buildDate(): Plugin {
  const now = new Date();
  const year = now.getFullYear();
  const values: Record<string, string> = {
    COPYRIGHT_YEARS: year > FIRST_YEAR ? `${FIRST_YEAR}–${year}` : String(year),
    BUILD_DATE_ISO: now.toISOString().slice(0, 10),
    BUILD_DATE: new Intl.DateTimeFormat("ka-GE", { dateStyle: "long" }).format(now),
  };
  return {
    name: "build-date",
    transformIndexHtml: (html) => html.replace(/%(COPYRIGHT_YEARS|BUILD_DATE_ISO|BUILD_DATE)%/g, (match, key: string) => values[key] ?? match),
  };
}

export default defineConfig({
  // Relative paths, so the page works under GitHub Pages' /geo-legacy2unicode/ or any other folder.
  base: "./",
  plugins: [buildDate()],
  worker: { format: "es" },
  build: { target: "es2022" },
});
