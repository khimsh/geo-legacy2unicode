/**
 * Reads the text of a Word 97-2003 .doc ([MS-DOC]) with the font of each
 * character.
 *
 * The font is resolved like Word does for Latin characters: the run's own
 * properties (sprmCRgFtc0), its character style, the paragraph's style and
 * the styles it is based on, then the stylesheet's default.
 */

import { SegmentBuilder, type ReadDocument, type Story } from "../model.ts";
import { readCfb } from "./cfb.ts";

const SPRM_FTC0 = 0x4a4f; // sprmCRgFtc0: font for ASCII characters
const SPRM_ISTD = 0x4a30; // sprmCIstd: character style
const SPRM_TDEFTABLE = 0xd608;
const SPRM_PCHGTABS = 0xc615;
const NO_STYLE = 0xfff;

// Indexes into FibRgFcLcb97 (pairs of offset and length in the table stream).
const FC_STSHF = 1;
const FC_PLCFBTECHPX = 12;
const FC_PLCFBTEPAPX = 13;
const FC_STTBFFFN = 15;
const FC_CLX = 33;

class Bytes {
  readonly dv: DataView;
  constructor(readonly b: Uint8Array) {
    this.dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  }
  u8 = (o: number) => this.b[o]!;
  u16 = (o: number) => this.dv.getUint16(o, true);
  u32 = (o: number) => this.dv.getUint32(o, true);
  i32 = (o: number) => this.dv.getInt32(o, true);
  sub = (from: number, to: number) => new Bytes(this.b.subarray(from, to));
  get length() {
    return this.b.length;
  }
}

/** The (sprm, operand) pairs of a property list. */
function* sprms(g: Bytes): Generator<[number, Bytes]> {
  let i = 0;
  while (i + 2 <= g.length) {
    const sprm = g.u16(i);
    i += 2;
    const spra = sprm >> 13;
    let n: number;
    if (spra === 0 || spra === 1) n = 1;
    else if (spra === 2 || spra === 4 || spra === 5) n = 2;
    else if (spra === 3) n = 4;
    else if (spra === 7) n = 3;
    else if (sprm === SPRM_TDEFTABLE) n = g.u16(i) + 1;
    else {
      if (i >= g.length) return;
      if (sprm === SPRM_PCHGTABS && g.u8(i) === 255) return; // long form; rare, and not needed here
      n = g.u8(i) + 1;
    }
    yield [sprm, g.sub(i, i + n)];
    i += n;
  }
}

interface Chp {
  ftc?: number;
  istd?: number;
}

function chpxProps(g: Bytes): Chp {
  const p: Chp = {};
  for (const [sprm, op] of sprms(g)) {
    if (sprm === SPRM_FTC0) p.ftc = op.u16(0);
    else if (sprm === SPRM_ISTD) p.istd = op.u16(0);
  }
  return p;
}

interface Run<T> {
  start: number;
  end: number;
  props: T;
}

/** The run covering fc, by binary search over runs sorted by start. */
function lookup<T>(runs: Run<T>[], fc: number): T | undefined {
  let lo = 0;
  let hi = runs.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (runs[mid]!.start <= fc) lo = mid + 1;
    else hi = mid - 1;
  }
  const r = runs[hi];
  return r && r.start <= fc && fc < r.end ? r.props : undefined;
}

export function readDoc(data: Uint8Array): ReadDocument {
  const notes: string[] = [];
  const streams = readCfb(data);
  const wdBytes = streams.get("WordDocument");
  if (!wdBytes) throw new Error("no WordDocument stream");
  const wd = new Bytes(wdBytes);
  if (wd.u16(0) !== 0xa5ec) throw new Error("WordDocument stream has no Word 97+ header");
  const flags = wd.u16(0x0a);
  if (flags & 0x0100) {
    notes.push("encrypted: skipped");
    return { format: "doc", segments: [], notes };
  }
  const tableBytes = streams.get(flags & 0x0200 ? "1Table" : "0Table");
  if (!tableBytes) throw new Error("no table stream");
  const table = new Bytes(tableBytes);

  // File information block: skip FibRgW, read FibRgLw (story lengths) and FibRgFcLcb.
  const rglwPos = 32 + 2 + wd.u16(32) * 2;
  const cslw = wd.u16(rglwPos);
  const rglw = (i: number) => wd.i32(rglwPos + 2 + 4 * i);
  const fcLcbPos = rglwPos + 2 + cslw * 4 + 2;
  const fcLcb = (i: number): [number, number] => [wd.u32(fcLcbPos + 8 * i), wd.u32(fcLcbPos + 8 * i + 4)];

  // Font names (SttbfFfn): each FFN is a length byte, 39 bytes of metrics, then the name.
  const fonts: string[] = [];
  {
    let [p] = fcLcb(FC_STTBFFFN);
    const n = table.u16(p);
    p += 4;
    for (let k = 0; k < n; k++) {
      const cb = table.u8(p);
      const raw = new TextDecoder("utf-16le").decode(table.b.subarray(p + 40, p + 1 + cb));
      fonts.push(raw.split("\0")[0]!);
      p += 1 + cb;
    }
  }
  const fontName = (ftc: number) => fonts[ftc] ?? `font#${ftc}`;

  // Stylesheet: each style's font, base style, and the default font.
  const styleFont = new Map<number, number | undefined>();
  const styleBase = new Map<number, number>();
  let defaultFtc: number;
  {
    const [fc, lcb] = fcLcb(FC_STSHF);
    const st = table.sub(fc, fc + lcb);
    const cbStshi = st.u16(0);
    const cstd = st.u16(2);
    const cbBase = st.u16(4);
    defaultFtc = st.u16(2 + 12); // Stshi.rgftcStandardChpStsh[0]
    let p = 2 + cbStshi;
    for (let istd = 0; istd < cstd; istd++) {
      const cbStd = st.u16(p);
      const std = st.sub(p + 2, p + 2 + cbStd);
      p += 2 + cbStd;
      if (!cbStd) continue;
      const stk = std.u16(2) & 0xf;
      const base = std.u16(2) >> 4;
      const cupx = std.u16(4) & 0xf;
      let q = cbBase;
      q += 2 + std.u16(q) * 2 + 2; // style name: length, UTF-16 characters, terminator
      let ftc: number | undefined;
      for (let u = 0; u < cupx; u++) {
        q += q & 1;
        if (q + 2 > std.length) break;
        const cbUpx = std.u16(q);
        const upx = std.sub(q + 2, q + 2 + cbUpx);
        q += 2 + cbUpx;
        const isChpx = (stk === 1 && u === 1) || (stk === 2 && u === 0); // paragraph or character style
        if (isChpx) ftc = chpxProps(upx).ftc;
      }
      styleFont.set(istd, ftc);
      styleBase.set(istd, base);
    }
  }
  const ftcOfStyle = (istd: number | undefined): number | undefined => {
    const seen = new Set<number>();
    while (istd !== undefined && istd !== NO_STYLE && !seen.has(istd)) {
      seen.add(istd);
      const f = styleFont.get(istd);
      if (f !== undefined) return f;
      istd = styleBase.get(istd);
    }
    return undefined;
  };

  // Character and paragraph properties live in 512-byte FKP pages of the WordDocument stream.
  const fkpRuns = <T>(plcIndex: number, read: (page: Bytes, crun: number, k: number) => T): Run<T>[] => {
    const [fc, lcb] = fcLcb(plcIndex);
    const n = (lcb - 4) / 8;
    const runs: Run<T>[] = [];
    for (let k = 0; k < n; k++) {
      const pn = table.u32(fc + 4 * (n + 1) + 4 * k) & 0x3fffff;
      const page = wd.sub(pn * 512, pn * 512 + 512);
      const crun = page.u8(511);
      for (let r = 0; r < crun; r++) {
        runs.push({ start: page.u32(4 * r), end: page.u32(4 * (r + 1)), props: read(page, crun, r) });
      }
    }
    return runs.sort((a, b) => a.start - b.start);
  };
  const chp = fkpRuns<Chp>(FC_PLCFBTECHPX, (page, crun, r) => {
    const off = page.u8(4 * (crun + 1) + r) * 2;
    return off ? chpxProps(page.sub(off + 1, off + 1 + page.u8(off))) : {};
  });
  const pap = fkpRuns<number>(FC_PLCFBTEPAPX, (page, crun, r) => {
    const off = page.u8(4 * (crun + 1) + 13 * r) * 2;
    return page.u16(page.u8(off) ? off + 1 : off + 2); // istd opens the PAPX
  });

  // Piece table: where each range of character positions is stored, and how.
  const pieces: { cp0: number; cp1: number; fc: number; compressed: boolean }[] = [];
  {
    const [fc, lcb] = fcLcb(FC_CLX);
    const clx = table.sub(fc, fc + lcb);
    let p = 0;
    while (clx.u8(p) === 1) p += 3 + clx.u16(p + 1); // skip Prc entries
    const lcbPcd = clx.u32(p + 1);
    const plc = clx.sub(p + 5, p + 5 + lcbPcd);
    const n = (lcbPcd - 4) / 12;
    for (let k = 0; k < n; k++) {
      let fcv = plc.u32(4 * (n + 1) + 8 * k + 2);
      const compressed = Boolean(fcv & 0x40000000);
      fcv &= 0x3fffffff;
      pieces.push({ cp0: plc.u32(4 * k), cp1: plc.u32(4 * (k + 1)), fc: compressed ? fcv / 2 : fcv, compressed });
    }
  }

  // Stories follow each other in character-position order.
  const stories: [Story, number][] = [
    ["main", rglw(3)],
    ["footnotes", rglw(4)],
    ["headers and footers", rglw(5)],
    ["comments", rglw(7)],
    ["endnotes", rglw(8)],
    ["textboxes", rglw(9)],
    ["textboxes", rglw(10)], // text boxes in headers
  ];
  const bounds: [number, number, Story][] = [];
  {
    let cp = 0;
    for (const [name, len] of stories) {
      bounds.push([cp, cp + len, name]);
      cp += len;
    }
  }
  const storyAt = (cp: number) => bounds.find(([a, b]) => a <= cp && cp < b)?.[2];

  const cp1252 = new TextDecoder("windows-1252");
  const out = new SegmentBuilder();
  const fieldCode: boolean[] = []; // per open field: still in its code, before the separator
  for (const piece of pieces) {
    for (let i = 0; i < piece.cp1 - piece.cp0; i++) {
      const story = storyAt(piece.cp0 + i);
      if (!story) continue;
      const fcPos = piece.compressed ? piece.fc + i : piece.fc + 2 * i;
      const ch = piece.compressed
        ? cp1252.decode(wd.b.subarray(fcPos, fcPos + 1))
        : String.fromCharCode(wd.u16(fcPos));
      const o = ch.charCodeAt(0);
      if (o === 0x13) {
        fieldCode.push(true);
        continue;
      }
      if (o === 0x14) {
        if (fieldCode.length) fieldCode[fieldCode.length - 1] = false;
        continue;
      }
      if (o === 0x15) {
        fieldCode.pop();
        continue;
      }
      if (fieldCode.includes(true)) continue;
      if (o === 0x0d || o === 0x07) {
        out.paragraph(); // paragraph or table cell end
        continue;
      }
      let c = ch;
      if (o < 0x20 && o !== 0x09 && o !== 0x0b) {
        if (o !== 0x1e) continue; // object anchors, page breaks, note marks
        c = "-"; // non-breaking hyphen
      }
      const props = lookup(chp, fcPos) ?? {};
      const ftc = props.ftc ?? ftcOfStyle(props.istd) ?? ftcOfStyle(lookup(pap, fcPos) ?? 0) ?? defaultFtc;
      out.add(story, fontName(ftc), c);
    }
  }
  return { format: "doc", segments: out.segments, notes };
}
