import type { Story } from "./model.ts";

/** Georgian names of the parts of a document, for the preview and the .doc output. */
export const STORY_NAMES: Record<Story, string> = {
  main: "ძირითადი ტექსტი",
  header: "ზედა კოლონტიტული",
  footer: "ქვედა კოლონტიტული",
  "headers and footers": "კოლონტიტულები",
  footnotes: "სქოლიოები",
  endnotes: "ბოლო სქოლიოები",
  comments: "კომენტარები",
  textboxes: "ტექსტური ველები",
};

