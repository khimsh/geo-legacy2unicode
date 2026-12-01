/**
 * Finds legacy-font text in plain text, where the font is no longer known.
 *
 * Each word is tried with every table. The best conversion's Georgian score
 * is compared with the original's English score, and short words lean on
 * their neighbours, so "da" between Georgian words is Georgian and between
 * English ones is not. Words without letters (digits, "#3", "_") follow
 * their neighbours too.
 */

import { CharModel, type Counts } from "./lm.ts";
import { TABLES, convert, isGeorgian, type Table } from "./tables.ts";

export interface Models {
  ka: CharModel;
  en: CharModel;
}

export interface Piece {
  /** Text as pasted. */
  original: string;
  /** Text after conversion; equal to original when nothing changed. */
  text: string;
  /** The table used, when the piece was converted. */
  table?: string;
  /** For a word left as it is: the table that would convert it, if the reader disagrees. */
  candidate?: string;
}

export interface Params {
  /** Cost of each letter a table deletes, unless Word's AutoCorrect left it ("Mmuxli"). */
  dropped: number;
  /** Cost of each letter a conversion leaves non-Georgian, like the C in "რCება". */
  notGeorgian: number;
  /** Cost of switching between converting and leaving words as they are. */
  switch: number;
  /** The same cost where a sentence or line ends between the two words. */
  switchAtBreak: number;
  /** Georgian must beat English by this much. */
  bias: number;
}

/** Tuned on samples/ by scripts/build-language-model.ts --tune. */
export const DEFAULT_PARAMS: Params = { dropped: 1, notGeorgian: 1, switch: 1, switchAtBreak: 0.5, bias: -0.2 };

const LETTER = /\p{L}/u;
const UPPER = /\p{Lu}/u;
/** Web and mail addresses stay as they are. */
const ADDRESS = /:\/\/|^\W*www\.|@\w|\.(com|org|net|edu|gov|int|info|ge|uk|ru|eu|de|fr|us)\b/i;

interface Word {
  index: number; // into tokens
  letters: number;
  delta: number; // Georgian score of the best conversion minus English score of the original
  table: string;
}

function letters(s: string): string[] {
  return [...s].filter((c) => LETTER.test(c));
}

/** Letters a table deletes that aren't AutoCorrect leftovers like the M in "Mmuxli". */
function realDrops(word: string, table: Table): number {
  const cs = [...word];
  let n = 0;
  cs.forEach((c, i) => {
    if (table.get(c) === "" && LETTER.test(c) && cs[i + 1] !== c.toLowerCase()) n++;
  });
  return n;
}

function georgianScore(original: string, converted: string, table: Table, models: Models, p: Params): number {
  const geo = letters(converted).filter(isGeorgian);
  if (!geo.length) return -Infinity;
  const notGeo = letters(converted).length - geo.length;
  return models.ka.score(geo.join("")) - p.notGeorgian * notGeo - p.dropped * realDrops(original, table);
}

export function detect(
  text: string,
  models: Models,
  params: Params = DEFAULT_PARAMS,
  tables: Record<string, Table> = TABLES,
): Piece[] {
  const tokens = text.match(/\s+|\S+/gu) ?? [];
  const words: Word[] = [];
  const pending: number[] = []; // tokens decided by their neighbours

  const nextWord = (index: number) => tokens.slice(index + 1).find((t) => !/^\s/u.test(t)) ?? "";

  tokens.forEach((tok, index) => {
    if (/^\s/u.test(tok) || ADDRESS.test(tok)) return;
    const ls = letters(tok);
    const upper = ls.filter((c) => UPPER.test(c));
    if (ls.length === 1 && upper.length === 1 && !/^\p{L}\)$/u.test(tok)) {
      // A lone capital: "B" in "hepatitis B", or AutoCorrect's stray "M" before "muxli".
      // List markers such as "T)" (თ) are left to their context like any short word.
      if (letters(nextWord(index))[0] === ls[0]!.toLowerCase()) pending.push(index);
      return;
    }
    let best: { table: string; score: number } | undefined;
    let onlyDrops = false;
    for (const [name, table] of Object.entries(tables)) {
      const c = convert(tok, table);
      if (c === tok) continue;
      // An acronym such as "HSV" or "BK", not a word with a stray capital like "daNdaniSvnis".
      if (upper.length >= 2 && upper.length * 2 >= ls.length && upper.some((c) => !isGeorgian(table.get(c) || c))) continue;
      if (ls.length && !letters(c).length) onlyDrops = true; // e.g. a lone stray capital
      const s = georgianScore(tok, c, table, models, params);
      if (!best || s > best.score) best = { table: name, score: s };
    }
    if (!ls.length || (onlyDrops && (!best || best.score === -Infinity))) {
      pending.push(index);
      return;
    }
    if (!best || best.score === -Infinity) return; // nothing makes it Georgian
    const latin = ls.filter((c) => !isGeorgian(c));
    // Words already partly in Unicode Georgian have no English reading.
    const english = latin.length === ls.length ? models.en.score(latin.join("").toLowerCase()) : -Infinity;
    words.push({ index, letters: ls.length, delta: best.score - english, table: best.table });
  });

  // Best path over the words, each either converted or left, paying for every switch.
  const decided = new Map<number, string | undefined>();
  const clamp = (d: number) => Math.max(-3, Math.min(3, d)); // one odd word can't swing a sentence
  const isBreak = (from: number, to: number) => {
    const between = tokens.slice(from, to).join("");
    return /\n/.test(between) || /[.:;!?]$/u.test(tokens[from]!) || /^[(„"«]/u.test(tokens[to]!);
  };
  if (words.length) {
    // best[i][s]: best total up to word i ending in state s (0 = leave, 1 = convert); from[i][s]: previous state.
    const best: [number, number][] = [];
    const from: [number, number][] = [];
    words.forEach((w, i) => {
      const gain: [number, number] = [0, clamp(w.delta) - params.bias];
      if (i === 0) {
        best.push(gain);
        from.push([0, 0]);
        return;
      }
      const cost = isBreak(words[i - 1]!.index, w.index) ? params.switchAtBreak : params.switch;
      const [l, c] = best[i - 1]!;
      const toLeave: [number, number] = [l, c - cost];
      const toConvert: [number, number] = [l - cost, c];
      const pick = (o: [number, number]): [number, number] => (o[0] >= o[1] ? [o[0], 0] : [o[1], 1]);
      const [bl, fl] = pick(toLeave);
      const [bc, fc] = pick(toConvert);
      best.push([bl + gain[0], bc + gain[1]]);
      from.push([fl, fc]);
    });
    let state = best.at(-1)![0] >= best.at(-1)![1] ? 0 : 1;
    for (let i = words.length - 1; i >= 0; i--) {
      decided.set(words[i]!.index, state ? words[i]!.table : undefined);
      state = from[i]![state]!;
    }
  }

  // Tokens without letters, or only stray capitals, follow the nearest word.
  for (const index of pending) {
    let nearest: Word | undefined;
    for (const w of words) {
      if (!nearest || Math.abs(w.index - index) < Math.abs(nearest.index - index)) nearest = w;
    }
    if (nearest) decided.set(index, decided.get(nearest.index));
  }

  const candidates = new Map(words.map((w) => [w.index, w.table]));
  return tokens.map((tok, index) => {
    const table = decided.get(index);
    if (!table) {
      const candidate = candidates.get(index);
      return candidate ? { original: tok, text: tok, candidate } : { original: tok, text: tok };
    }
    const out = convert(tok, tables[table]!);
    return out === tok ? { original: tok, text: tok } : { original: tok, text: out, table };
  });
}

/** The models shipped with the page, trained by scripts/build-language-model.ts. */
export async function loadModels(): Promise<Models> {
  const data = (await import("./language-model.json")).default as unknown as { ka: Counts; en: Counts };
  return { ka: new CharModel(data.ka), en: new CharModel(data.en) };
}
