/// <reference lib="webworker" />
/** Does the conversion off the page's thread, so large files don't freeze it. */

import { detect, loadModels, type Models } from "../core/detect.ts";
import { ConvertError, convertFile } from "../convert.ts";
import type { Request, Response } from "./messages.ts";

/** Paragraphs sent for the preview; the download always has everything. */
const PREVIEW_PARAGRAPHS = 400;

let models: Promise<Models> | undefined;

self.onmessage = async (e: MessageEvent<Request>) => {
  const msg = e.data;
  const reply = (r: Response, transfer: Transferable[] = []) => self.postMessage(r, { transfer });
  try {
    if (msg.type === "file") {
      const r = convertFile(new Uint8Array(msg.bytes));
      reply(
        {
          type: "file",
          id: msg.id,
          format: r.format,
          output: r.output.buffer as ArrayBuffer,
          preview: r.preview.slice(0, PREVIEW_PARAGRAPHS),
          paragraphs: r.preview.length,
          fonts: r.fonts,
          legacyChars: r.legacyChars,
        },
        [r.output.buffer as ArrayBuffer],
      );
    } else {
      models ??= loadModels();
      reply({ type: "text", id: msg.id, pieces: detect(msg.text, await models) });
    }
  } catch (err) {
    const code = err instanceof ConvertError ? err.code : "failed";
    reply({ type: "error", id: msg.id, code, detail: err instanceof Error ? err.message : String(err) });
  }
};
