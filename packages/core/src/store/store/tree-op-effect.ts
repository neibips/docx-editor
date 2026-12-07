// The effect contract of a tree op: how far it reaches, what it dirtied, and whether it applied.
// tree-op-types.ts re-exports these names, so callers keep one import site.

import type { OoxmlPart } from '../package/ooxml-tree.ts';
import type { TreeOpRejection } from './tree-op-rejection.ts';

/**
 * How far an op's effects reach — what layout must re-do after it.
 *
 * The knob incremental layout turns: a `text-local` edit re-breaks one paragraph, while a
 * `global` one invalidates the document.
 */
export type ImpactClass = 'text-local' | 'paragraph-local' | 'flow-structural' | 'global';

/**
 * What one applied op changed: the ids dirtied, created and deleted.
 *
 * These ids are what let layout and paint re-do only what moved instead of the whole document.
 */
export interface TreeOpEffect {
  readonly dirty: readonly string[];
  readonly created: readonly string[];
  readonly deleted: readonly string[];
  readonly split?: { readonly from: string; readonly tail: string };
  /** One entry per boundary of a many-way split, in document order. */
  readonly splits?: readonly { readonly from: string; readonly tail: string }[];
  readonly join?: { readonly kept: string; readonly removed: string };
  readonly dependencyKeys: readonly string[];
  readonly impact: ImpactClass;
  /**
   * Post-edit caret paragraph, at `offset` (default 0). Structural ops set it, and
   * `insertFragment` sets it to the end of the inserted content.
   */
  readonly caret?: { readonly paragraphId: string; readonly offset?: number };
}

/** Post-edit caret target published by a committed store transaction. */
export interface TreeOpCaret {
  readonly paragraphId: string;
}

/** Whether an op applied, with the effect it produced or the reason it was refused. */
export type TreeOpResult =
  | { readonly ok: true; readonly part: OoxmlPart; readonly effect: TreeOpEffect }
  | { readonly ok: false; readonly reason: TreeOpRejection; readonly detail?: string };
