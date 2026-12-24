import { UserError } from "./fsguard.js";

/**
 * Row matching between two lists (e.g. a fixed-asset register and a physical-verification list).
 * Pure functions, no file access, so they are easy to test.
 */

export type MatchMode = "exact" | "normalized" | "fuzzy";

export interface MatchRecord {
  row: number;
  group: string; // normalized group value ("" when not grouping)
  keys: string[][]; // per key: the values of that key's columns (raw)
}
export interface KeySpec {
  weight: number;
}
export interface MatchedPair {
  left: number;
  right: number;
  score: number;
}
export interface MatchOutcome {
  pairs: MatchedPair[]; // one-to-one, best first
  unmatchedLeft: number[];
  unmatchedRight: number[];
  comparisons: number;
}

export const MAX_COMPARISONS = 40_000_000;
const MAX_CANDIDATES = 3_000_000;
const EMPTY = new Set(["", "na", "n a", "nil", "none", "null", "not available"]);

/** Lowercase, '&' -> 'and', punctuation to spaces, single spaces. */
export function normalize(s: string): string {
  return s
    .toLowerCase()
    .replace(/&/g, " and ")
    .replace(/[^\p{L}\p{N}]+/gu, " ")
    .trim();
}

function stem(t: string): string {
  if (t.length > 4 && t.endsWith("ies")) return t.slice(0, -3) + "y";
  if (t.length > 3 && t.endsWith("es") && /(ch|sh|x|ss)es$/.test(t)) return t.slice(0, -2);
  if (t.length > 3 && t.endsWith("s") && !t.endsWith("ss")) return t.slice(0, -1);
  return t;
}

interface Prepared {
  norm: string;
  tokens: Set<string>;
  bigrams: Map<string, number>;
  bigramCount: number;
}

const cache = new Map<string, Prepared | null>();
function prep(raw: string): Prepared | null {
  let p = cache.get(raw);
  if (p !== undefined) return p;
  const norm = normalize(raw);
  if (EMPTY.has(norm)) p = null;
  else {
    const tokens = new Set(norm.split(" ").map(stem));
    const joined = [...tokens].join(" ");
    const bigrams = new Map<string, number>();
    for (let i = 0; i < joined.length - 1; i++) {
      const g = joined.slice(i, i + 2);
      bigrams.set(g, (bigrams.get(g) ?? 0) + 1);
    }
    p = { norm: joined, tokens, bigrams, bigramCount: Math.max(0, joined.length - 1) };
  }
  if (cache.size > 500_000) cache.clear();
  cache.set(raw, p);
  return p;
}

/**
 * 0..1 similarity of two texts. Takes the better of a character score (catches typos like
 * 'Regsiter') and a word score (catches 'Oil Stainer' inside 'SS Oil Stainer Wire Handle').
 */
export function similarity(a: string, b: string): number {
  const p = prep(a),
    q = prep(b);
  if (!p || !q) return 0;
  if (p.norm === q.norm) return 1;
  let inter = 0;
  for (const [g, n] of p.bigrams) inter += Math.min(n, q.bigrams.get(g) ?? 0);
  const dice = p.bigramCount + q.bigramCount ? (2 * inter) / (p.bigramCount + q.bigramCount) : 0;
  let common = 0;
  for (const t of p.tokens) if (q.tokens.has(t)) common++;
  const containment = common / Math.min(p.tokens.size, q.tokens.size);
  const jaccard = common / (p.tokens.size + q.tokens.size - common);
  return Math.max(dice, 0.5 * containment + 0.5 * jaccard);
}

function keyScore(mode: MatchMode, a: string[], b: string[]): number | null {
  let best: number | null = null;
  for (const x of a) {
    for (const y of b) {
      let s: number;
      if (mode === "exact") {
        const xt = x.trim(),
          yt = y.trim();
        if (!xt || !yt) continue;
        s = xt === yt ? 1 : 0;
      } else {
        const p = prep(x),
          q = prep(y);
        if (!p || !q) continue;
        s = mode === "normalized" ? (p.norm === q.norm ? 1 : 0) : similarity(x, y);
      }
      if (best === null || s > best) best = s;
    }
  }
  return best;
}

/** Weighted average over the keys both rows have a value for; null when they share none. */
export function rowScore(mode: MatchMode, keys: KeySpec[], l: MatchRecord, r: MatchRecord): number | null {
  let sum = 0,
    w = 0;
  for (let k = 0; k < keys.length; k++) {
    const s = keyScore(mode, l.keys[k], r.keys[k]);
    if (s === null) continue;
    sum += s * keys[k].weight;
    w += keys[k].weight;
  }
  return w ? sum / w : null;
}

/**
 * One-to-one matching: every candidate pair in the same group scoring at least `minScore`,
 * taken best-first; ties go to the earliest rows, so identical items pair up in sheet order.
 */
export function matchRecords(left: MatchRecord[], right: MatchRecord[], keys: KeySpec[], mode: MatchMode, minScore: number): MatchOutcome {
  const groups = new Map<string, { l: MatchRecord[]; r: MatchRecord[] }>();
  for (const x of left) {
    let g = groups.get(x.group);
    if (!g) groups.set(x.group, (g = { l: [], r: [] }));
    g.l.push(x);
  }
  for (const x of right) groups.get(x.group)?.r.push(x);
  let comparisons = 0;
  for (const g of groups.values()) comparisons += g.l.length * g.r.length;
  if (comparisons > MAX_COMPARISONS) {
    throw new UserError(
      `That would compare ${comparisons.toLocaleString()} pairs of rows, more than the ${MAX_COMPARISONS.toLocaleString()} limit. ` +
        "Add a group column (for example location on both sides) or skip rows that already have an ID.",
    );
  }
  const cand: MatchedPair[] = [];
  for (const g of groups.values()) {
    for (const l of g.l) {
      for (const r of g.r) {
        const s = rowScore(mode, keys, l, r);
        if (s !== null && s >= minScore) cand.push({ left: l.row, right: r.row, score: Math.round(s * 1000) / 1000 });
        if (cand.length > MAX_CANDIDATES) {
          throw new UserError(`More than ${MAX_CANDIDATES.toLocaleString()} candidate pairs: raise minScore, or add a group column.`);
        }
      }
    }
  }
  cand.sort((a, b) => b.score - a.score || a.left - b.left || a.right - b.right);
  const usedL = new Set<number>(),
    usedR = new Set<number>();
  const pairs: MatchedPair[] = [];
  for (const c of cand) {
    if (usedL.has(c.left) || usedR.has(c.right)) continue;
    usedL.add(c.left);
    usedR.add(c.right);
    pairs.push(c);
  }
  return {
    pairs,
    unmatchedLeft: left.filter((x) => !usedL.has(x.row)).map((x) => x.row),
    unmatchedRight: right.filter((x) => !usedR.has(x.row)).map((x) => x.row),
    comparisons,
  };
}
