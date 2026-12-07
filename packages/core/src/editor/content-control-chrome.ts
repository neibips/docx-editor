// The content control chrome the paint draws: active, hovered, checked, and table of contents
// boundaries. A pure read of the part and the layout, so the surface only gathers its inputs.

import { detectBodyTocs, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  contentControlsInLayout,
  emptyTocPlaceholderParagraphIds,
  type ContentControlBoundaryRecord,
  type SemanticLayout,
} from '@docx-editor.dev/core/layout';
import type { PaintOptions } from '@docx-editor.dev/core/output';
import type { TextMeasurer } from '../layout/semantic-records.ts';
import { tocBoundaryForLayout } from './surface-toc-boundary.ts';
import { tocControlId } from './surface-toc-ranges.ts';

export interface ContentControlChromeInput {
  readonly part: OoxmlPart;
  readonly layout: SemanticLayout;
  readonly measurer: TextMeasurer;
  /** The content control the caret is inside, or null. */
  readonly active: ContentControlBoundaryRecord | null;
  /** The table of contents control the pointer is over, or null. */
  readonly hoveredTocControlId: string | null;
  readonly showAll: boolean;
  /** Whether the editor refuses content control edits now. */
  readonly readOnly: boolean;
  checkboxChecked(controlId: string): boolean;
}

/** The chrome for the paint, or undefined when no control needs any. */
export function contentControlChrome(
  input: ContentControlChromeInput
): PaintOptions['contentControlChrome'] {
  const { part, layout, active, readOnly } = input;
  const emptyTocBeginIds = emptyTocPlaceholderParagraphIds(part);
  const tocs = detectBodyTocs(part);
  const tocBoundaries = tocs
    .map((toc) => {
      const entry = tocBoundaryForLayout(toc, layout, part, input.measurer);
      return entry ? { ...entry, empty: emptyTocBeginIds.has(toc.beginParagraphId) } : null;
    })
    .filter((entry) => entry !== null);
  const tocControlIds = new Set(tocBoundaries.map((entry) => entry.boundary.id));
  // An empty TOC is identified by its own placeholder box, which is the ONE box the
  // region gets: a second boundary rectangle and a label chip over an empty region read
  // as a rendering fault rather than as chrome.
  const suppressedIds = new Set(
    tocBoundaries.filter((entry) => entry.empty).map((entry) => entry.boundary.id)
  );
  for (const toc of tocs) {
    if (toc.contentControlId && tocControlId(toc, part) !== toc.contentControlId)
      suppressedIds.add(toc.contentControlId);
  }
  // TOC regions never project caret-active chrome through the paint: a caret move into a
  // TOC would repaint its rows mid-gesture. `applyTocHoverChrome` sets that state instead.
  const activeIds = active && !tocControlIds.has(active.id) ? new Set([active.id]) : undefined;
  const hoverIds = input.hoveredTocControlId ? new Set([input.hoveredTocControlId]) : undefined;
  const checkedIds = new Set(
    contentControlsInLayout(layout)
      .filter((control) => control.controlType === 'checkbox' && input.checkboxChecked(control.id))
      .map((control) => control.id)
  );
  const additionalBoundaries = tocBoundaries
    .filter((entry) => entry.additional && !entry.empty)
    .map((entry) => entry.boundary);
  // Read-only is a REASON to emit chrome, not a detail of it: with no chrome object the
  // painter still paints every widget, and an unchecked checkbox on a viewing-mode
  // document produced no other chrome to carry the flag.
  if (
    !input.showAll &&
    !activeIds &&
    !hoverIds &&
    !readOnly &&
    checkedIds.size === 0 &&
    additionalBoundaries.length === 0 &&
    tocControlIds.size === 0
  ) {
    return undefined;
  }
  return {
    ...(readOnly ? { readOnly: true } : {}),
    ...(input.showAll ? { showAll: true } : {}),
    ...(activeIds ? { activeIds } : {}),
    ...(hoverIds ? { hoverIds } : {}),
    ...(checkedIds.size > 0 ? { checkedIds } : {}),
    ...(additionalBoundaries.length > 0 ? { additionalBoundaries } : {}),
    ...(tocControlIds.size > 0 ? { tocControlIds } : {}),
    ...(suppressedIds.size > 0 ? { suppressedIds } : {}),
  };
}
