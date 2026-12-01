import "@fontsource/noto-sans-georgian/400.css";
import "@fontsource/noto-sans-georgian/600.css";
import "@fontsource/noto-serif-georgian/400.css";
import "@fontsource/noto-serif-georgian/600.css";
import "./style.css";

import type { Piece } from "../core/detect.ts";
import { TABLES, convert } from "../core/tables.ts";
import type { PreviewParagraph } from "../convert.ts";
import { STORY_NAMES } from "../labels.ts";
import type { Request, Response } from "./messages.ts";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const number = (n: number) => n.toLocaleString("ka-GE");

// ---------------------------------------------------------------- worker

const worker = new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });
let nextId = 0;
const waiting = new Map<number, (r: Response) => void>();
worker.onmessage = (e: MessageEvent<Response>) => {
  waiting.get(e.data.id)?.(e.data);
  waiting.delete(e.data.id);
};
type Unsent = Request extends infer R ? (R extends Request ? Omit<R, "id"> : never) : never;
function ask(req: Unsent, transfer: Transferable[] = []): Promise<Response> {
  const id = nextId++;
  return new Promise((resolve) => {
    waiting.set(id, resolve);
    worker.postMessage({ ...req, id } as Request, transfer);
  });
}

// ---------------------------------------------------------------- files

const drop = $("drop");
const input = $<HTMLInputElement>("file-input");
const status = $("file-status");
const docChoice = $("doc-choice");
const result = $("file-result");
const download = $<HTMLAnchorElement>("download");

const ERRORS: Record<string, string> = {
  "not-word": "ეს Word-ის ფაილი არ ჩანს. ატვირთეთ .docx ან .doc ფაილი.",
  encrypted: "ფაილი პაროლითაა დაცული. გახსენით Word-ში, მოხსენით პაროლი, შეინახეთ და ხელახლა ატვირთეთ.",
  failed: "ფაილის წაკითხვა ვერ მოხერხდა. შეიძლება დაზიანებულია: სცადეთ Word-ში გახსნა და .docx-ად ხელახლა შენახვა.",
};

const ISSUES = "https://github.com/khimsh/geo-legacy2unicode/issues/new";

/** Shows a status line; errors also offer to report the problem. */
function setStatus(text: string, error = false): void {
  status.textContent = text;
  status.classList.toggle("error", error);
  if (error) {
    const a = document.createElement("a");
    a.href = ISSUES;
    a.textContent = "შეგვატყობინეთ GitHub-ზე";
    status.append(" თუ ფიქრობთ, რომ ეს შეცდომაა, ", a, ".");
  }
}

function renderPreview(paragraphs: PreviewParagraph[], into: HTMLElement): void {
  into.replaceChildren();
  let story: string | undefined;
  for (const p of paragraphs) {
    if (p.story !== story && p.story !== "main") {
      const h = document.createElement("p");
      h.className = "story";
      h.textContent = STORY_NAMES[p.story];
      into.append(h);
    }
    story = p.story;
    const el = document.createElement("p");
    for (const r of p.runs) {
      if (r.changed) {
        const span = document.createElement("span");
        span.className = "changed";
        span.textContent = r.text;
        el.append(span);
      } else {
        el.append(r.text);
      }
    }
    into.append(el);
  }
}

let downloadUrl: string | undefined;

async function handleFile(file: File): Promise<void> {
  docChoice.hidden = true;
  result.hidden = true;
  setStatus(`იკითხება: ${file.name}…`);
  const bytes = await file.arrayBuffer();
  const r = await ask({ type: "file", bytes }, [bytes]);
  if (r.type === "error") {
    setStatus(ERRORS[r.code] ?? ERRORS["failed"]!, true);
    return;
  }
  if (r.type !== "file") return;

  if (!r.legacyChars) {
    setStatus(
      "ამ ფაილში ძველი შრიფტით აკრეფილი ტექსტი ვერ ვიპოვეთ. თუ ტექსტი მაინც გაურკვევლად ჩანს, დააკოპირეთ და ჩასვით „ტექსტის ჩასმის“ ველში.",
      true,
    );
    return;
  }

  const legacy = r.fonts.filter((f) => f.legacy).map((f) => `${f.font} (${number(f.chars)} სიმბოლო)`);
  $("file-summary").textContent =
    r.format === "docx"
      ? `გადაყვანილია ტექსტი შრიფტებში: ${legacy.join(", ")}. ფორმატირება, ცხრილები და სურათები უცვლელია.`
      : `გადაყვანილია ტექსტი შრიფტებში: ${legacy.join(", ")}. ფაილში მხოლოდ ტექსტია, ფორმატირების გარეშე.`;

  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = URL.createObjectURL(
    new Blob([r.output], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }),
  );
  download.href = downloadUrl;
  download.download = `${file.name.replace(/\.docx?$/i, "")}-უნიკოდი.docx`;
  $("result-name").textContent = download.download;

  renderPreview(r.preview, $("file-preview"));
  const more = $("preview-more");
  more.hidden = r.preview.length >= r.paragraphs;
  more.textContent = `ნაჩვენებია პირველი ${number(r.preview.length)} აბზაცი ${number(r.paragraphs)}-დან. გადმოწერილ ფაილში ყველაფერია.`;

  const show = () => {
    setStatus("");
    docChoice.hidden = true;
    result.hidden = false;
  };
  if (r.format === "doc") {
    setStatus("");
    $("doc-name").textContent = file.name;
    docChoice.hidden = false;
    $("doc-text-only").onclick = show;
  } else {
    show();
  }
}

$("pick-docx").addEventListener("click", () => input.click());

input.addEventListener("change", () => {
  const f = input.files?.[0];
  if (f) void handleFile(f);
  input.value = "";
});
drop.addEventListener("dragover", (e) => {
  e.preventDefault();
  drop.classList.add("over");
});
drop.addEventListener("dragleave", () => drop.classList.remove("over"));
drop.addEventListener("drop", (e) => {
  e.preventDefault();
  drop.classList.remove("over");
  const f = e.dataTransfer?.files[0];
  if (f) void handleFile(f);
});

// ---------------------------------------------------------------- pasted text

const textInput = $<HTMLTextAreaElement>("text-input");
const textOutput = $("text-output");
const copy = $<HTMLButtonElement>("copy");
let pieces: Piece[] = [];
let latest = 0;

function renderPieces(): void {
  textOutput.replaceChildren();
  pieces.forEach((p, i) => {
    if (!p.table && !p.candidate) {
      textOutput.append(p.text);
      return;
    }
    const b = document.createElement("button");
    b.type = "button";
    b.className = p.table ? "word changed" : "word";
    b.dataset.index = String(i);
    b.textContent = p.text;
    b.title = p.table ? `დაბრუნება: ${p.original}` : "გადაყვანა";
    textOutput.append(b);
  });
  copy.disabled = !pieces.some((p) => p.text.trim());
}

textOutput.addEventListener("click", (e) => {
  const b = (e.target as HTMLElement).closest<HTMLButtonElement>("button.word");
  if (!b) return;
  const p = pieces[Number(b.dataset.index)]!;
  if (p.table) {
    pieces[Number(b.dataset.index)] = { original: p.original, text: p.original, candidate: p.table };
  } else if (p.candidate) {
    pieces[Number(b.dataset.index)] = { original: p.original, text: convert(p.original, TABLES[p.candidate]!), table: p.candidate };
  }
  renderPieces();
  textOutput.querySelector<HTMLButtonElement>(`button[data-index="${b.dataset.index}"]`)?.focus();
});

async function convertText(): Promise<void> {
  const id = ++latest;
  const r = await ask({ type: "text", text: textInput.value });
  if (id !== latest || r.type !== "text") return; // a newer edit is on its way
  pieces = r.pieces;
  renderPieces();
}

let timer: number | undefined;
textInput.addEventListener("input", () => {
  clearTimeout(timer);
  timer = window.setTimeout(convertText, 150);
});

// The box starts with an example; the first click selects it, so pasting replaces it.
let example = true;
textInput.addEventListener("focus", () => {
  if (example) textInput.select();
  example = false;
});

void convertText(); // the example, so its words can be clicked like any others

copy.addEventListener("click", async () => {
  await navigator.clipboard.writeText(pieces.map((p) => p.text).join(""));
  copy.textContent = "დაკოპირდა";
  setTimeout(() => (copy.textContent = "კოპირება"), 2000);
});
