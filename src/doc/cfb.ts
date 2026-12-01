/**
 * Streams of an OLE compound file ([MS-CFB]), the container .doc files use.
 * Only streams in the root storage are returned, which is where Word keeps
 * the ones we need.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const END_OF_CHAIN_MIN = 0xfffffffa; // values from here up mark free or end sectors

export function readCfb(data: Uint8Array): Map<string, Uint8Array> {
  if (data.length < 512 || SIGNATURE.some((b, i) => data[i] !== b)) {
    throw new Error("not an OLE compound file");
  }
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const u16 = (o: number) => dv.getUint16(o, true);
  const u32 = (o: number) => dv.getUint32(o, true);

  const ss = 1 << u16(30);
  const mss = 1 << u16(32);
  const nFat = u32(44);
  const dirStart = u32(48);
  const miniCutoff = u32(56);
  const miniFatStart = u32(60);
  const nMini = u32(64);
  let difatStart = u32(68);
  const nDifat = u32(72);

  const sectorOffset = (i: number) => (i + 1) * ss;
  const sectorWords = (i: number): number[] => {
    const out: number[] = [];
    for (let k = 0; k < ss / 4; k++) out.push(u32(sectorOffset(i) + 4 * k));
    return out;
  };

  const difat: number[] = [];
  for (let k = 0; k < 109; k++) difat.push(u32(76 + 4 * k));
  for (let n = 0; n < nDifat; n++) {
    const words = sectorWords(difatStart);
    difat.push(...words.slice(0, -1));
    difatStart = words.at(-1)!;
  }
  const fat: number[] = [];
  for (const s of difat.slice(0, nFat)) fat.push(...sectorWords(s));

  const chain = (start: number, table: number[]): number[] => {
    const out: number[] = [];
    while (start < END_OF_CHAIN_MIN && out.length <= table.length) {
      out.push(start);
      start = table[start] ?? END_OF_CHAIN_MIN;
    }
    return out;
  };
  const concat = (pieces: Uint8Array[]): Uint8Array => {
    const out = new Uint8Array(pieces.reduce((n, p) => n + p.length, 0));
    let o = 0;
    for (const p of pieces) {
      out.set(p, o);
      o += p.length;
    }
    return out;
  };
  const read = (start: number) =>
    concat(chain(start, fat).map((i) => data.subarray(sectorOffset(i), sectorOffset(i) + ss)));

  const dirs = read(dirStart);
  const ddv = new DataView(dirs.buffer, dirs.byteOffset, dirs.byteLength);
  const entries: { name: string; type: number; start: number; size: number }[] = [];
  for (let off = 0; off + 128 <= dirs.length; off += 128) {
    const nameLen = ddv.getUint16(off + 64, true);
    const name = new TextDecoder("utf-16le").decode(dirs.subarray(off, off + Math.max(nameLen - 2, 0)));
    entries.push({
      name,
      type: dirs[off + 66]!,
      start: ddv.getUint32(off + 116, true),
      size: ddv.getUint32(off + 120, true), // low 32 bits; .doc streams are far smaller
    });
  }
  const root = entries.find((e) => e.type === 5);
  if (!root) throw new Error("compound file has no root entry");
  const miniStream = read(root.start);
  const miniFat: number[] = [];
  if (nMini) {
    const mf = read(miniFatStart);
    const mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
    for (let k = 0; k < (nMini * ss) / 4; k++) miniFat.push(mdv.getUint32(4 * k, true));
  }

  const streams = new Map<string, Uint8Array>();
  for (const e of entries) {
    if (e.type !== 2) continue;
    const buf =
      e.size < miniCutoff
        ? concat(chain(e.start, miniFat).map((i) => miniStream.subarray(i * mss, (i + 1) * mss)))
        : read(e.start);
    streams.set(e.name, buf.subarray(0, e.size));
  }
  return streams;
}
