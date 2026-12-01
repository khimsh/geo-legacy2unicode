/**
 * Character trigram models: how much a word looks like Georgian or English.
 *
 * Words are scored letter by letter, padded as "^^word$", with interpolated
 * trigram, bigram and unigram estimates. The score is the mean log
 * probability per letter, so long and short words compare on one scale.
 */

export interface Counts {
  tri: Record<string, number>;
  bi: Record<string, number>;
  uni: Record<string, number>;
}

const L3 = 0.6;
const L2 = 0.25;
const L1 = 0.13;
const L0 = 0.02;
const ALPHABET = 60; // floor for unseen letters

export class CharModel {
  private readonly triContext = new Map<string, number>();
  private readonly biContext = new Map<string, number>();
  private readonly total: number;

  constructor(private readonly c: Counts) {
    for (const [k, n] of Object.entries(c.tri)) {
      const ctx = [...k].slice(0, 2).join("");
      this.triContext.set(ctx, (this.triContext.get(ctx) ?? 0) + n);
    }
    for (const [k, n] of Object.entries(c.bi)) {
      const ctx = [...k][0]!;
      this.biContext.set(ctx, (this.biContext.get(ctx) ?? 0) + n);
    }
    this.total = Object.values(c.uni).reduce((a, b) => a + b, 0);
  }

  /** Mean log probability per letter; higher is more typical. */
  score(word: string): number {
    const chars = ["^", "^", ...word, "$"];
    let sum = 0;
    for (let i = 2; i < chars.length; i++) {
      const [a, b, x] = [chars[i - 2]!, chars[i - 1]!, chars[i]!];
      const t = (this.c.tri[a + b + x] ?? 0) / (this.triContext.get(a + b) || 1);
      const bg = (this.c.bi[b + x] ?? 0) / (this.biContext.get(b) || 1);
      const u = (this.c.uni[x] ?? 0) / (this.total || 1);
      sum += Math.log(L3 * t + L2 * bg + L1 * u + L0 / ALPHABET);
    }
    return sum / (chars.length - 2);
  }
}

export function countWords(words: Iterable<string>, prune = 1): Counts {
  const tri: Record<string, number> = {};
  const bi: Record<string, number> = {};
  const uni: Record<string, number> = {};
  for (const w of words) {
    const chars = ["^", "^", ...w, "$"];
    for (let i = 2; i < chars.length; i++) {
      const [a, b, x] = [chars[i - 2]!, chars[i - 1]!, chars[i]!];
      tri[a + b + x] = (tri[a + b + x] ?? 0) + 1;
      bi[b + x] = (bi[b + x] ?? 0) + 1;
      uni[x] = (uni[x] ?? 0) + 1;
    }
  }
  const keep = (r: Record<string, number>) => Object.fromEntries(Object.entries(r).filter(([, n]) => n > prune));
  return { tri: keep(tri), bi: keep(bi), uni };
}
