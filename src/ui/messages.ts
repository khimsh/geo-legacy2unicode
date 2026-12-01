/** Messages between the page and its worker. */

import type { Piece } from "../core/detect.ts";
import type { FontCount, PreviewParagraph } from "../convert.ts";

export type Request = { type: "file"; id: number; bytes: ArrayBuffer } | { type: "text"; id: number; text: string };

export type Response =
  | {
      type: "file";
      id: number;
      format: "docx" | "doc";
      output: ArrayBuffer;
      preview: PreviewParagraph[];
      /** Paragraphs in the whole document; the preview may hold fewer. */
      paragraphs: number;
      fonts: FontCount[];
      legacyChars: number;
    }
  | { type: "text"; id: number; pieces: Piece[] }
  | { type: "error"; id: number; code: "not-word" | "encrypted" | "failed"; detail: string };
