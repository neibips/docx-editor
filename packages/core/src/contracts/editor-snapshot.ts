// The editor's read model: the snapshot chrome renders from.
//
// Declared here so `editor.ts` stays under its line cap. `editor.ts` re-exports it, so the
// public name and its import site do not change.

import type { CollaborationStatus } from '../collaboration/index.ts';
import type { ReviewDisplayMode } from '../layout/revision-projection.ts';
import type { DocumentProtectionState } from '../store/package/document-protection.ts';
import type * as Chart from './chart.ts';
import type { FormatPainterSurfaceState } from './editor-format-painter.ts';
import type { ImageContext } from './editor-image-state.ts';
import type { ActiveNoteScope } from './editor-note-reads.ts';
import type { DocumentOpenFailure } from './editor-open-failure.ts';
import type { PageSetup, SectionBreakKind } from './editor-read-models.ts';
import type { DocumentEditingMode } from './editor-review.ts';
import type { EditorScope } from './editor-scope.ts';
import type { EditorSelectionRange } from './editor-selection-range.ts';
import type { EditorWriteLock } from './editor-write-lock.ts';
import type { ZoomMode } from './editor-zoom.ts';
import type * as Embedded from './embedded-object.ts';
import type { ResolvedReviewPane } from './review-pane.ts';
import type { ResolvedRevisionMarkup } from './revision-markup.ts';
import type { TableContext } from './table-targets.ts';
import type { DocRange, RunFormatting } from './types';

/**
 * A read model of the current editor state, safe to hand to framework
 * rendering. Named `EditorSnapshot` rather than `EditorState` so it never
 * collides with an editing engine's own state type.
 */
export interface EditorSnapshot {
  readonly scope: EditorScope;
  /** Whether the editor is still waiting for a document: no bytes handed over yet, and no
   *  parse failure. Bytes count from the moment they are supplied, not from the moment
   *  pages paint, so this stays false across a detach and remount. Safe to gate a mount
   *  point on — it never depends on one existing. */
  readonly isLoading: boolean;
  /**
   * Whether a supplied document is still on its way to painted pages. A large document
   * mounts behind one painted frame so a loading screen can show instead of a frozen page,
   * with the previous document (if any) still on screen. Show an overlay while it holds,
   * but gate only chrome on it, never the mount point, which must stay mounted for the open
   * to complete ({@link EditorSnapshot.isLoading} is the gate-safe flag). It turns false
   * when the first pages paint; they take input while the rest lay out. Optional and
   * additive: absent means the implementation has not derived it, read as `false`.
   */
  readonly isOpening?: boolean;
  readonly parseError: string | null;
  /**
   * Why the last supplied document did not open, or `null` while it opens or after it opened.
   * Unlike {@link EditorSnapshot.parseError}, it holds a stable code and never quotes the
   * file, so a host can show it to a person. `DocxEditor.OpenFailure` renders it. Optional
   * and additive: absent means the implementation has not derived it, read as `null`.
   */
  readonly openFailure?: DocumentOpenFailure | null;
  /** Whether the loaded document is being edited: a patchable document opened in edit mode. A
   *  read-only document (tables/SDTs/unpreservable) or `mode: 'view'` reports false. */
  readonly editable: boolean;
  readonly zoom: number;
  /**
   * Where {@link EditorSnapshot.zoom} came from.
   *
   * Both are needed, and neither implies the other: `zoom` is the resolved scale a ruler
   * multiplies by, `zoomMode` is what a zoom control has to show as selected. A menu that
   * ticked the entry matching the percentage would tick "75%" while the editor was tracking
   * the viewport and about to move off it.
   *
   * Optional and additive like `pageSetup`; absent means the implementation has not derived
   * it, and a consumer reads absent as a plain fixed scale.
   */
  readonly zoomMode?: ZoomMode;
  readonly selection: DocRange | null;
  /**
   * Whether the selection is a CARET rather than a range. `true` when nothing is loaded.
   *
   * Separate from `selection` because `DocRange` addresses paragraphs by paraId and carries
   * no offsets, so a caret and a range inside one paragraph are the same value there.
   * Answering this from `query({ type: 'selectedText' })` builds the whole selected string
   * to produce one bit, on every tick a host's selector runs.
   */
  readonly selectionCollapsed: boolean;
  /**
   * The selection with offsets, as {@link EditorSelectionReads.getSelectionRange} returns it.
   * Reference-stable while the selection does not move.
   */
  readonly selectionRange: EditorSelectionRange | null;
  readonly formatting: RunFormatting | null;
  readonly table: TableContext | null;
  /**
   * The table of contents the last right-click landed on, or null.
   *
   * NOT caret context, unlike `table`: a right-click on a TOC row moves the caret into the row,
   * but a right-click inside a range keeps the range, so the caret alone cannot tell a host's
   * context menu which table of contents it was opened over. Cleared by a right-click
   * anywhere else.
   */
  readonly tocContext: { readonly id: string } | null;
  readonly image: ImageContext | null;
  /** The selected chart, while exactly one chart drawing is selected; else null. */
  readonly chart: Chart.SelectedChartState | null;
  /** The selected embedded object, while one is selected; else null. Optional and additive. */
  readonly embeddedObject?: Embedded.EmbeddedObjectInfo | null;
  readonly page: { readonly current: number; readonly total: number };
  /**
   * Whether undo/redo have anything to apply, derived from the session's history.
   * Optional and additive: an implementation that has not derived them omits them,
   * and a consumer treats absent as `false` — the honest empty answer.
   */
  readonly canUndo?: boolean;
  readonly canRedo?: boolean;
  /**
   * The section's page setup, reference-stable across ticks that did not change it.
   * Optional and additive like `canUndo`: absent means the implementation has not
   * derived it, `null` means no document is loaded.
   */
  readonly pageSetup?: PageSetup | null;
  /**
   * The kind of the section break at the end of the paragraph that holds the selection, which is
   * how the next section starts. `null` when that paragraph ends no section, and outside the
   * document body. Optional and additive like `pageSetup`.
   */
  readonly sectionBreak?: SectionBreakKind | null;
  /**
   * Field update state. `atSelection` is true when the selection touches a REF, NOTEREF, or
   * PAGEREF field. `requested` is true when the document asks for a field update on open
   * (`w:updateFields` in the settings, or `w:dirty` on such a field) and no
   * `updateFields` command with `scope: 'document'` has run. The editor never updates fields on
   * its own. Optional and additive like `sectionBreak`.
   */
  readonly fieldUpdate?: { readonly atSelection: boolean; readonly requested: boolean };
  /**
   * Whether the review pane is showing its cards.
   *
   * In the SNAPSHOT because chrome reflects it: the toolbar's comments button is pressed
   * while it is open, and a button reads its pressed state from the snapshot like every
   * other button. Kept off the snapshot it stayed pressed after the pane closed, because a
   * value-equal snapshot correctly refuses to re-render.
   */
  readonly reviewPaneOpen?: boolean;
  /**
   * The review pane settings in force: every field of `ReviewPaneOptions`, such as when the
   * pane opens by itself and what it does when its card column does not fit. Change them with
   * `setReviewPaneOptions`. Never saved. Always
   * set: an editor without a review module reports `DEFAULT_REVIEW_PANE`.
   */
  readonly reviewPane: ResolvedReviewPane;
  /** Whether Show/Hide paragraph marks is enabled. */
  readonly showParagraphMarks?: boolean;
  /** Whether bracket marks are shown at bookmarks. */
  readonly showBookmarks?: boolean;
  /** The document's `w:documentProtection`, as the file states it; null with no document. */
  readonly documentProtection?: DocumentProtectionState | null;
  /** The displayed revision projection. The document and its revision history stay unchanged. */
  readonly reviewDisplayMode?: ReviewDisplayMode;
  /** Resolved local viewer preferences. Never saved into the document. */
  readonly revisionMarkup: ResolvedRevisionMarkup;
  /**
   * Whether the document carries review content — tracked changes or comment
   * anchors — independent of any registered review module.
   *
   * The free tier's honest signal: revisions render in their final-state
   * projection there, so without this a host cannot tell its user "this
   * document has tracked changes" — the one fact the upsell hint needs.
   * Optional and additive like `canUndo`; derived cheaply from store
   * vocabulary and memoized per revision.
   */
  readonly hasReviewContent?: boolean;
  /** Authors whose revisions currently render as accepted and whose comments stay hidden. */
  readonly hiddenReviewAuthors?: readonly string[];
  /**
   * Lifecycle of the attached collaboration replica, or `'inactive'` when no
   * collaboration module is registered.
   *
   * The free tier's honest upsell signal: a host can render from this value
   * without importing `@docx-editor.dev/pro`. When a module is registered the
   * field follows the session's `status()`.
   */
  readonly collaborationStatus: CollaborationStatus | 'inactive';
  /**
   * How edits are written right now.
   *
   * In the snapshot for the same reason `reviewPaneOpen` is: the editing-mode control shows
   * it, and a control reads what it shows from the snapshot like every other control.
   */
  readonly editingMode?: DocumentEditingMode;
  /**
   * Why the last edit was refused, or null.
   *
   * The engine knew — `lastRejection` has been on the surface all along — and nothing
   * published it, so a keystroke refused because the document is open for viewing, or
   * because suggesting has no author to attribute a proposal to, looked to the user like
   * the editor had simply stopped responding.
   */
  readonly lastRejection?: string | null;
  /**
   * Why the editor refuses edits at the selection, or null when an ordinary edit there is
   * allowed. One value for the whole state, so chrome that disables every control can still
   * say why: the viewing mode, a read-only host, a refresh or preview in progress, document
   * protection, a generated table of contents, or a locked or data-bound content control.
   *
   * `lastRejection` reports one refused edit after the fact; this reports the standing
   * state before the user tries. Reference-stable while the code and the reason hold.
   * Optional and additive: absent means the implementation has not derived it.
   */
  readonly writeLock?: EditorWriteLock | null;
  /**
   * Document font families that are NOT AVAILABLE: declared by the document, but with no byte
   * source admitted, no redirect to an admitted face, nothing embedded, and nothing the platform
   * could resolve. Chrome shows a compatibility notice from this.
   *
   * A family the app answers with a metric-compatible stand-in — Times New Roman
   * with Liberation Serif — is AVAILABLE and stays out: the outlines differ, the advance
   * widths do not, so wrap and pagination land where the named font puts them. The face a `w:sym`
   * names (MS Gothic for a checkbox, Wingdings for a bullet) stays out while each glyph it
   * draws has a Unicode equivalent, because any face can paint that. A `w:sym` face joins
   * when one of its glyphs is a private-use code point with no equivalent, because that
   * glyph shows as a missing-glyph box in every other face.
   *
   * Optional and additive like `canUndo`: absent means the implementation has not derived
   * it; empty means every family resolved (or no document is loaded).
   */
  readonly fontSubstitutions?: readonly string[];
  /**
   * Format painter arming, and the level of what it holds. Here for the same reason
   * `lastRejection` is: it moves no revision and no caret, so a mode the snapshot does not
   * carry is a mode no toolbar can reflect. Optional and additive.
   */
  readonly formatPainter?: FormatPainterSurfaceState;
  /**
   * The open footnote or endnote, with the mark the pages show for it, or `null` while no note
   * is open. Reference-stable while both stay the same. Optional and additive.
   */
  readonly activeNote?: ActiveNoteScope | null;
}
