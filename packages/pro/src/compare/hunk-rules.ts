/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/pro/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Passes over a hunk's token diff that decide how changes read: where a deletion sits, which
 * changes join, when shared words are dropped, and when a paragraph is replaced as a whole.
 */
import { orderHunks, type DiffOp } from './sequence-diff.ts';
import { END_KEY, type Token } from './tokens.ts';
import { pushAll } from './arrays.ts';
import { holdsAnchors, wordlessParagraph } from './units.ts';

/**
 * A deletion that could sit one token earlier with the same result moves there, as far as it
 * can: `a{- b} c` rather than `a {-b }c`. Insertions stay where the diff put them. Only text
 * tokens of characters slide.
 */
export function slideLeft(ops: readonly DiffOp[], a: readonly Token[]): DiffOp[] {
  const out: DiffOp[] = [];
  let i = 0;
  while (i < ops.length) {
    if (ops[i]!.op !== 'del') {
      out.push(ops[i]!);
      i++;
      continue;
    }
    let j = i;
    while (j < ops.length && ops[j]!.op === 'del') j++;
    const dels = ops.slice(i, j) as Extract<DiffOp, { op: 'del' }>[];
    i = j;
    // A run next to an insertion is a replacement and stays.
    if ((j < ops.length && ops[j]!.op !== 'eq') || dels.some((op) => !plainText(a[op.a]!))) {
      pushAll(out, dels);
      continue;
    }
    // The run covers consecutive tokens, and so do the equal tokens before it: shifting by k
    // needs each of the k tokens before the run to equal the token k places from its end.
    const first = dels[0]!.a;
    const last = dels[dels.length - 1]!.a;
    let k = 0;
    while (k < out.length) {
      const before = out[out.length - 1 - k]!;
      if (before.op !== 'eq' || before.a !== first - 1 - k) break;
      const token = a[before.a]!;
      if (!plainText(token) || token.key !== a[last - k]!.key) break;
      k++;
    }
    if (k === 0) {
      pushAll(out, dels);
      continue;
    }
    const moved = out.splice(out.length - k, k) as Extract<DiffOp, { op: 'eq' }>[];
    for (let n = first - k; n <= last - k; n++) out.push({ op: 'del', a: n });
    moved.forEach((op, t) => out.push({ op: 'eq', a: last - k + 1 + t, b: op.b }));
  }
  return out;
}

/**
 * Below this share of anchored equal words, a hunk of several paragraphs is unrelated text. The
 * share counts the words of both sides.
 */
export const MIN_SHARED_WORDS = 0.08;
/** In unrelated text, equal runs of at least this many words still match. */
export const MIN_KEPT_RUN = 3;

const HAS_WORD = /[\p{L}\p{N}]/u;

type EqOp = Extract<DiffOp, { op: 'eq' }>;

const isWord = (token: Token) => token.kind === 'text' && HAS_WORD.test(token.key);

/** The token before `index` ends a paragraph or a block, or nothing comes before it. */
const opensParagraph = (tokens: readonly Token[], index: number) =>
  index === 0 || tokens[index - 1]!.kind !== 'text';

/** The token after `index` is a paragraph mark or a block, or nothing comes after it. */
const closesParagraph = (tokens: readonly Token[], index: number) =>
  index === tokens.length - 1 || tokens[index + 1]!.kind !== 'text';

/**
 * A shorter run of equal words still shows related text when it holds at least this share of
 * the words of the shorter of its two paragraphs.
 */
const MIN_RUN_SHARE = 0.4;

/** For each token, the number of words in its paragraph: the text tokens around it. */
function paragraphWordCounts(tokens: readonly Token[]): number[] {
  const counts = new Array<number>(tokens.length).fill(0);
  let start = 0;
  for (let i = 0; i <= tokens.length; i++) {
    if (i < tokens.length && tokens[i]!.kind === 'text') continue;
    let words = 0;
    for (let k = start; k < i; k++) if (isWord(tokens[k]!)) words++;
    for (let k = start; k < i; k++) counts[k] = words;
    start = i + 1;
  }
  return counts;
}

/**
 * Equal words that show related text: those in a run of at least `MIN_KEPT_RUN` equal words,
 * those in a shorter run that holds `MIN_RUN_SHARE` of the shorter paragraph's words, and those
 * at the start or the end of a paragraph on both sides. Common short words that match alone or
 * in pairs in the middle of two long paragraphs ("the", "in the") are noise and do not count.
 */
function anchoredSharedWords(
  ops: readonly DiffOp[],
  a: readonly Token[],
  b: readonly Token[]
): number {
  const wordsA = paragraphWordCounts(a);
  const wordsB = paragraphWordCounts(b);
  let shared = 0;
  let i = 0;
  while (i < ops.length) {
    if (ops[i]!.op !== 'eq' || a[(ops[i] as EqOp).a]!.kind !== 'text') {
      i++;
      continue;
    }
    // One stretch of equal text tokens inside one paragraph.
    let j = i;
    let words = 0;
    while (j < ops.length && ops[j]!.op === 'eq' && a[(ops[j] as EqOp).a]!.kind === 'text') {
      if (isWord(a[(ops[j] as EqOp).a]!)) words++;
      j++;
    }
    const first = ops[i] as EqOp;
    const last = ops[j - 1] as EqOp;
    const anchored =
      (opensParagraph(a, first.a) && opensParagraph(b, first.b)) ||
      (closesParagraph(a, last.a) && closesParagraph(b, last.b));
    const share = words / Math.max(1, Math.min(wordsA[first.a]!, wordsB[first.b]!));
    if (words >= MIN_KEPT_RUN || (words >= 2 && share >= MIN_RUN_SHARE) || anchored)
      shared += words;
    i = j;
  }
  return shared;
}

/**
 * The matched marks of an empty line that holds a bookmark, a comment range, or a section
 * break. The line stays where it is, with its markers, instead of being deleted and inserted
 * again.
 */
const anchoredEmptyLine = (base: Token, revised: Token) =>
  base.kind === 'mark' &&
  revised.kind === 'mark' &&
  wordlessParagraph(base.unit) &&
  wordlessParagraph(revised.unit) &&
  (holdsAnchors(base.unit) || holdsAnchors(revised.unit));

/**
 * Several paragraphs that share only scattered words are different text: the words they share
 * are not kept, and the hunk is replaced paragraph by paragraph. Tables and the final mark of
 * the container still pair.
 */
export function dropSparseMatches(
  ops: readonly DiffOp[],
  a: readonly Token[],
  b: readonly Token[],
  several: boolean
): DiffOp[] {
  if (!several) return [...ops];
  let words = 0;
  for (const op of ops) {
    if (op.op !== 'ins' && isWord(a[op.a]!)) words++;
    if (op.op !== 'del' && isWord(b[op.b]!)) words++;
  }
  if (words === 0 || (2 * anchoredSharedWords(ops, a, b)) / words >= MIN_SHARED_WORDS)
    return [...ops];
  // Scattered matches go; a run of several equal words in a row stays.
  const out: DiffOp[] = [];
  let i = 0;
  while (i < ops.length) {
    if (ops[i]!.op !== 'eq') {
      out.push(ops[i]!);
      i++;
      continue;
    }
    let j = i;
    let runWords = 0;
    while (j < ops.length && ops[j]!.op === 'eq') {
      if (isWord(a[(ops[j] as EqOp).a]!)) runWords++;
      j++;
    }
    for (const op of ops.slice(i, j) as EqOp[]) {
      const token = a[op.a]!;
      const scattered = runWords < MIN_KEPT_RUN;
      if (
        scattered &&
        (token.kind === 'text' ||
          (token.kind === 'mark' && token.key !== END_KEY && !anchoredEmptyLine(token, b[op.b]!)))
      )
        out.push({ op: 'del', a: op.a }, { op: 'ins', b: op.b });
      else out.push(op);
    }
    i = j;
  }
  return orderHunks(out);
}

/**
 * A paragraph that keeps none of its text is replaced as a whole: the new paragraph is
 * inserted and the old one deleted, each with its own mark. The final mark of a container
 * stays, so its paragraph changes word by word.
 */
export function replaceWholeParagraphs(
  ops: readonly DiffOp[],
  a: readonly Token[],
  b: readonly Token[]
): DiffOp[] {
  const out: DiffOp[] = [];
  let start = 0;
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i]!;
    if (op.op !== 'eq' || a[op.a]!.kind !== 'mark') continue;
    const segment = ops.slice(start, i);
    const textOnly = segment.every(
      (item) => item.op !== 'eq' && (item.op === 'ins' ? b[item.b] : a[item.a])!.kind === 'text'
    );
    const both =
      segment.some((item) => item.op === 'ins') && segment.some((item) => item.op === 'del');
    if (textOnly && both && a[op.a]!.key !== END_KEY) {
      pushAll(
        out,
        segment.filter((item) => item.op === 'ins'),
        [{ op: 'ins', b: op.b }],
        segment.filter((item) => item.op === 'del'),
        [{ op: 'del', a: op.a }]
      );
    } else pushAll(out, segment, [op]);
    start = i + 1;
  }
  pushAll(out, ops.slice(start));
  return out;
}

/** A text token of characters only: objects and note references never slide. */
const plainText = (token: Token) => token.kind === 'text' && !token.key.includes('\u0001');

/** Text with no letters or digits: white space and punctuation. */
const NO_WORD = /^[^\p{L}\p{N}]+$/u;

/**
 * Changes separated only by white space and punctuation read as one change: the text between
 * them is deleted and inserted with them, so a run of replaced words shows as one insertion and one deletion.
 * The joined run must hold both an insertion and a deletion, or absorbing the space would
 * change the text of one side.
 */
export function coalesceGaps(ops: readonly DiffOp[], a: readonly Token[]): DiffOp[] {
  const out: DiffOp[] = [];
  let i = 0;
  while (i < ops.length) {
    const op = ops[i]!;
    if (op.op !== 'eq') {
      out.push(op);
      i++;
      continue;
    }
    let j = i;
    while (j < ops.length && ops[j]!.op === 'eq') j++;
    const spaces = ops.slice(i, j).every((eq) => {
      const token = a[(eq as Extract<DiffOp, { op: 'eq' }>).a]!;
      return token.kind === 'text' && NO_WORD.test(token.key);
    });
    if (spaces && i > 0 && j < ops.length && mixedAround(ops, i, j)) {
      for (const eq of ops.slice(i, j) as Extract<DiffOp, { op: 'eq' }>[]) {
        out.push({ op: 'del', a: eq.a }, { op: 'ins', b: eq.b });
      }
    } else pushAll(out, ops.slice(i, j));
    i = j;
  }
  return orderHunks(out);
}

/** Whether the change runs on either side of `ops[from, to)` hold an insertion and a deletion. */
function mixedAround(ops: readonly DiffOp[], from: number, to: number): boolean {
  let ins = false;
  let del = false;
  for (let k = from - 1; k >= 0 && ops[k]!.op !== 'eq'; k--) {
    if (ops[k]!.op === 'ins') ins = true;
    else del = true;
  }
  for (let k = to; k < ops.length && ops[k]!.op !== 'eq'; k++) {
    if (ops[k]!.op === 'ins') ins = true;
    else del = true;
  }
  return ins && del;
}
