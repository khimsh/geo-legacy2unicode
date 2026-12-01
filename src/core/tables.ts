/**
 * Tables that turn text typed in pre-Unicode Georgian fonts into Unicode.
 *
 * Those fonts draw Georgian letters in place of Latin (or Cyrillic) ones, so
 * the file holds "saqarTvelo" where the reader sees "საქართველო". The font's
 * name tells which table applies. Characters the font draws nothing for are
 * dropped, since readers of the original never saw them; characters a table
 * doesn't list are left as they are.
 */

import data from "../../tables/legacy-fonts.json" with { type: "json" };

export type Table = ReadonlyMap<string, string>;

interface TableData {
  from: string;
  to: string;
  drop?: string;
}

function build({ from, to, drop = "" }: TableData): Table {
  const a = [...from];
  const b = [...to];
  if (a.length !== b.length) throw new Error(`table lengths differ: ${a.length} vs ${b.length}`);
  const table = new Map(a.map((c, i) => [c, b[i]!]));
  for (const c of drop) {
    if (table.has(c)) throw new Error(`${c} is both mapped and dropped`);
    table.set(c, "");
  }
  return table;
}

export const TABLES: Readonly<Record<string, Table>> = Object.fromEntries(
  Object.entries(data.tables as Record<string, TableData>).map(([name, t]) => [name, build(t)]),
);

const FONTS = data.fonts.map((f) => ({ pattern: new RegExp(f.pattern, "i"), table: TABLES[f.table]! }));

/** The table for a font name, or undefined for a Unicode font. */
export function tableFor(font: string): Table | undefined {
  return FONTS.find((f) => f.pattern.test(font))?.table;
}

export function convert(text: string, table: Table): string {
  let out = "";
  for (const c of text) out += table.get(c) ?? c;
  return out;
}

export function isGeorgian(c: string): boolean {
  const o = c.codePointAt(0)!;
  return (o >= 0x10a0 && o <= 0x10ff) || (o >= 0x1c90 && o <= 0x1cbf) || (o >= 0x2d00 && o <= 0x2d2f);
}
