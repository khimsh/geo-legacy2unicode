import { readDoc } from "./doc/read.ts";
import { readDocx } from "./docx/read.ts";
import type { ReadDocument } from "./model.ts";

/** Reads a .docx or .doc, telling them apart by content rather than name. */
export function readDocument(bytes: Uint8Array): ReadDocument {
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) return readDocx(bytes); // "PK": a zip
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) return readDoc(bytes); // OLE compound file
  throw new Error("not a .docx or .doc file");
}
