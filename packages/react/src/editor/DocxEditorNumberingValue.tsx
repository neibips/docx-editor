import {
  createDialogParts,
  useDialogDocument,
  DialogFrame,
  type DialogCustomizationProps,
  type UseDialogReturn,
} from './dialog-parts';
// The Set numbering value dialog as a context-fed part (`DocxEditor.NumberingValueDialog`).
//
// The dialog sets the number of the numbered list item at the caret. "Start new list" runs
// `restartListNumbering`: a new `w:num` with a `w:startOverride` (ECMA-376 §17.9.8, §17.9.26).
// "Continue from previous list" runs `continueListNumbering`: the item joins the earlier list
// (`w:numId`, §17.9.18), and a value above its next number skips the numbers between. Every
// change asks the engine whether the command would run, so the dialog shows its reason.

import { useCallback, useId, useMemo, useState } from 'react';
import type { ReactElement } from 'react';
import {
  isComposingKeyEvent,
  initialNumberingValueDraft,
  isHTMLElementNode,
  numberingValueDraftForMode,
  numberingValuePreview,
  numberingValueRefusal,
  readNumberingValueCommand,
  NUMBERING_VALUE_MAX,
  type NumberingValueMode,
} from '@docx-editor.dev/core/editor';
import type { EditorSnapshot, ListNumberingValue } from '@docx-editor.dev/core/contracts/editor';
import { localizeDisabledReason } from '@docx-editor.dev/i18n';
import { useTranslation, type TranslationKey } from '../i18n';
import { useDocxEditor } from './context';
import { useEditorState } from './useEditorState';

/** Props for `DocxEditor.NumberingValueDialog`. @public */
export interface DocxEditorNumberingValueDialogProps extends DialogCustomizationProps {
  /** Whether the dialog is shown. The host owns this state. */
  open: boolean;
  /** Called on Cancel, Escape, overlay click, and after a successful OK. */
  onClose: () => void;
}

/** The Set numbering value dialog's draft, as typed. @public */
export interface NumberingValueDialogFields {
  /** `restart` starts a new list; `continue` continues the list before the item's list. */
  mode: NumberingValueMode;
  /** The number of the item, as typed. */
  value: string;
}

/** Set numbering value dialog draft and actions. `apply` is OK. @public */
export interface UseNumberingValueDialogReturn extends UseDialogReturn<NumberingValueDialogFields> {
  /** The numbering of the item at the caret, or null when the caret is not in one. */
  readonly numbering: ListNumberingValue | null;
  /** The typed value in the format of the item's level, or null while it is not a number. */
  readonly preview: string | null;
}

function NumberingValueDialogRoot(props: DocxEditorNumberingValueDialogProps): ReactElement | null {
  return props.open ? <OpenNumberingValueDialog {...props} /> : null;
}

const selectRevision = (snapshot: EditorSnapshot): unknown => snapshot;

function OpenNumberingValueDialog({
  open,
  onClose,
  className,
  style,
  children,
  preset = true,
}: DocxEditorNumberingValueDialogProps): ReactElement | null {
  const { t } = useTranslation();
  const editor = useDocxEditor();
  const validDocument = useDialogDocument(open, onClose);
  // Read once per opening: the dialog is modal, so the item under the caret stays put.
  const numbering = useMemo(() => editor?.query({ type: 'listNumberingValue' }) ?? null, [editor]);
  const [initial] = useState(() =>
    numbering ? initialNumberingValueDraft(numbering) : { mode: 'restart' as const, value: '' }
  );
  const [mode, setMode] = useState<NumberingValueMode>(initial.mode);
  const [value, setValueText] = useState(initial.value);
  const [refusal, setRefusal] = useState<string | null>(null);
  const titleId = useId();
  const valueId = useId();
  const messageId = useId();
  const continueHintId = useId();

  const read = numbering ? readNumberingValueCommand(numbering, { mode, value }) : null;
  // Asked again on every editor change, so a peer's edit that makes the value impossible
  // greys OK out instead of leaving a press that is refused.
  useEditorState(selectRevision);
  const verdict = editor && read?.command ? editor.can(read.command) : null;
  const reason = !numbering
    ? localizeDisabledReason(numberingValueRefusal(null), t)
    : read?.range
      ? t('dialogs.numberingValue.range', read.range)
      : verdict && !verdict.ok
        ? localizeDisabledReason(verdict.reason ?? null, t)
        : null;
  const canApply = verdict?.ok === true;
  const message = refusal ?? reason;
  const continueReason = numbering?.continueRefusal
    ? localizeDisabledReason(numbering.continueRefusal, t)
    : null;
  const preview = numbering ? numberingValuePreview(numbering, value) : null;

  const handleApply = useCallback(() => {
    if (!canApply || !editor || !read?.command) return;
    if (!validDocument()) {
      onClose();
      return;
    }
    const result = editor.exec(read.command);
    if (result.ok) onClose();
    else setRefusal(localizeDisabledReason(result.reason ?? null, t));
  }, [canApply, editor, read?.command, validDocument, onClose, t]);

  const state: UseNumberingValueDialogReturn = {
    values: { mode, value },
    setValue(field, next) {
      if (field === 'mode') {
        const draft = numbering
          ? numberingValueDraftForMode(numbering, next as NumberingValueMode)
          : { mode: next as NumberingValueMode, value };
        setMode(draft.mode);
        setValueText(draft.value);
      } else {
        setValueText(next as string);
      }
      setRefusal(null);
    },
    errors: message ? { form: message } : {},
    isEnabled: canApply,
    apply: handleApply,
    cancel: onClose,
    numbering,
    preview,
  };
  const modeOption = (option: NumberingValueMode, labelKey: TranslationKey, disabled: boolean) => (
    <label className="docx-dialog__checkbox-row">
      <input
        type="radio"
        name={titleId}
        value={option}
        checked={mode === option}
        disabled={disabled}
        {...(option === 'continue' && continueReason ? { 'aria-describedby': continueHintId } : {})}
        onChange={() => state.setValue('mode', option)}
      />
      {t(labelKey)}
    </label>
  );
  return (
    <DialogFrame
      kind="numberingValue"
      className={className}
      style={style}
      label={t('dialogs.numberingValue.title')}
      onClose={onClose}
      onKeyDown={(event) => {
        if (
          event.key === 'Enter' &&
          !isComposingKeyEvent(event.nativeEvent) &&
          event.keyCode !== 229 &&
          isHTMLElementNode(event.target) &&
          event.target.localName === 'input'
        ) {
          event.preventDefault();
          handleApply();
        }
      }}
    >
      <parts.Composition
        state={state}
        preset={preset}
        defaults={
          <>
            <div data-docx-part="header" className="docx-dialog__header">
              <span id={titleId} data-docx-part="title" className="docx-dialog__title">
                {t('dialogs.numberingValue.title')}
              </span>
            </div>
            <div data-docx-part="body" className="docx-dialog__body">
              <fieldset
                data-docx-part="field"
                data-docx-field="mode"
                aria-labelledby={titleId}
                className="docx-dialog__fieldset"
                disabled={!numbering}
              >
                {modeOption('restart', 'dialogs.numberingValue.startNewList', false)}
                {modeOption(
                  'continue',
                  'dialogs.numberingValue.continueList',
                  numbering?.continueValue == null
                )}
                {continueReason ? (
                  <p id={continueHintId} data-docx-part="hint" className="docx-dialog__hint">
                    {continueReason}
                  </p>
                ) : null}
              </fieldset>
              <div data-docx-part="field" data-docx-field="value" className="docx-dialog__row">
                <label className="docx-dialog__label" htmlFor={valueId}>
                  {t('dialogs.numberingValue.value')}
                </label>
                <input
                  id={valueId}
                  type="number"
                  inputMode="numeric"
                  className="docx-dialog__input"
                  min={mode === 'continue' ? (numbering?.continueValue ?? 0) : 0}
                  max={NUMBERING_VALUE_MAX}
                  step={1}
                  value={value}
                  disabled={!numbering}
                  aria-invalid={read?.range ? true : undefined}
                  aria-describedby={messageId}
                  onChange={(event) => state.setValue('value', event.target.value)}
                />
              </div>
              <div data-docx-part="preview" className="docx-dialog__row" aria-live="polite">
                {preview === null ? null : t('dialogs.numberingValue.preview', { value: preview })}
              </div>
              <div className="docx-dialog__row">
                <span
                  id={messageId}
                  data-docx-part="error"
                  role="status"
                  className="docx-dialog__error"
                >
                  {message}
                </span>
              </div>
            </div>
            <div data-docx-part="footer" className="docx-dialog__footer">
              <button
                type="button"
                className="docx-dialog__button docx-dialog__apply"
                data-docx-part="apply"
                disabled={!canApply}
                onClick={handleApply}
              >
                {t('dialogs.numberingValue.submit')}
              </button>
              <button
                type="button"
                className="docx-dialog__button"
                data-docx-part="cancel"
                onClick={onClose}
              >
                {t('common.cancel')}
              </button>
            </div>
          </>
        }
      >
        {children}
      </parts.Composition>
    </DialogFrame>
  );
}

const parts = createDialogParts<'mode' | 'value', UseNumberingValueDialogReturn>();

/** Read the enclosing Set numbering value dialog draft. @public */
export function useNumberingValueDialog(): UseNumberingValueDialogReturn {
  return parts.useState();
}

/** The Set numbering value dialog with replaceable controls and layout. @public */
export const DocxEditorNumberingValueDialog = Object.assign(NumberingValueDialogRoot, {
  Header: parts.Header,
  Title: parts.Title,
  Body: parts.Body,
  Footer: parts.Footer,
  /** OK: set the typed number at the caret's list item. */
  Apply: parts.Apply,
  Cancel: parts.Cancel,
  Error: parts.Error,
  Field: parts.Field,
  /** The typed value in the format of the item's level. */
  Preview: parts.part('preview'),
});
