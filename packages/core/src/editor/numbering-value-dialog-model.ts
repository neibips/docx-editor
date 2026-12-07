// The "Set numbering value" dialog model that the React and Vue dialogs share.
//
// The dialog sets the number of the numbered list item at the caret in one of two ways.
// "Start new list" runs `restartListNumbering`: the item and the later items of its list move
// to a new `w:num` with a `w:startOverride` (ECMA-376 §17.9.15, §17.9.8, §17.9.26). "Continue
// from previous list" runs `continueListNumbering`: the items join the earlier list
// (`w:numId`, §17.9.18), and a value above the next number of that list advances the count.

import type { EditorCommand, ListNumberingValue } from '../contracts/editor.ts';
import { formatNumFmt } from '@docx-editor.dev/core/layout';
import { LIST_RESTART_REFUSAL, MAX_RESTART_AT } from './surface-list-restart.ts';

/** How a "Set numbering value" dialog sets the value. @public */
export type NumberingValueMode = 'restart' | 'continue';

/** The draft of a "Set numbering value" dialog, as typed. @public */
export interface NumberingValueDraft {
  readonly mode: NumberingValueMode;
  /** The number, as typed. */
  readonly value: string;
}

/** The largest value the dialog takes: the bound of `w:start` (§17.9.25). @public */
export const NUMBERING_VALUE_MAX = MAX_RESTART_AT;

/**
 * The draft a dialog opens with: a new list at the item's own number. The OK of a first
 * item that already starts at that number stays disabled with the engine's reason.
 * @public
 */
export function initialNumberingValueDraft(read: ListNumberingValue): NumberingValueDraft {
  return { mode: 'restart', value: String(read.value) };
}

/**
 * The draft after the user picks `mode`. Each mode starts at its natural number: the item's
 * own number for a new list, and the next number of the earlier list for a continue.
 * @public
 */
export function numberingValueDraftForMode(
  read: ListNumberingValue,
  mode: NumberingValueMode
): NumberingValueDraft {
  const value = mode === 'continue' ? (read.continueValue ?? read.value) : read.value;
  return { mode, value: String(value) };
}

/** The typed draft read as a command, or the lowest value it takes while the value is bad. */
export interface NumberingValueCommand {
  /** The command to ask the engine about, or null while the typed value is not a number. */
  readonly command: Extract<
    EditorCommand,
    { type: 'restartListNumbering' | 'continueListNumbering' }
  > | null;
  /** The range the value must be in, set while {@link command} is null. */
  readonly range: { readonly min: number; readonly max: number } | null;
}

/** Read the typed draft of a "Set numbering value" dialog as its command. @public */
export function readNumberingValueCommand(
  read: ListNumberingValue,
  draft: NumberingValueDraft
): NumberingValueCommand {
  const min = draft.mode === 'continue' ? (read.continueValue ?? 0) : 0;
  const typed = draft.value.trim();
  const value = /^\d{1,4}$/.test(typed) ? Number(typed) : null;
  if (value === null || value < min || value > NUMBERING_VALUE_MAX) {
    return { command: null, range: { min, max: NUMBERING_VALUE_MAX } };
  }
  return {
    command:
      draft.mode === 'continue'
        ? { type: 'continueListNumbering', startAt: value }
        : { type: 'restartListNumbering', startAt: value },
    range: null,
  };
}

/**
 * The typed value in the format of the item's level, such as `V` for 5 in upper Roman
 * numerals (ST_NumberFormat, §17.18.59), or null while the value is not a number.
 * @public
 */
export function numberingValuePreview(read: ListNumberingValue, value: string): string | null {
  const typed = value.trim();
  if (!/^\d{1,4}$/.test(typed)) return null;
  return formatNumFmt(read.numFmt, Number(typed));
}

/**
 * Why a "Set numbering value" menu row or dialog cannot set a value, or null when it can: the
 * engine's sentence, which `localizeDisabledReason` translates.
 * @public
 */
export function numberingValueRefusal(read: ListNumberingValue | null): string | null {
  return read ? read.refusal : LIST_RESTART_REFUSAL;
}
