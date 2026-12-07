// Restart and continue list numbering at the caret (`restartListNumbering`,
// `continueListNumbering`). A restart moves the caret item and the later items of its list to
// a new `w:num` with a `w:startOverride` (ECMA-376 §17.9.26); a continue moves them to the
// earlier list's `w:numId` (§17.9.18). Both are one undo step and survive save and reopen.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import { numberingValuePreview } from '../numbering-value-dialog-model.ts';
import {
  LIST_CONTINUE_FIRST_ITEM_REFUSAL,
  LIST_CONTINUE_REFUSAL,
  LIST_CONTINUE_VALUE_REFUSAL,
} from '../surface-list-restart.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const NUMREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
const STYLESREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';

const level = (ilvl: number, format: string, text: string) =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${format}"/>` +
  `<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
  `<w:pPr><w:ind w:left="${720 * (ilvl + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;

const NUMBERING =
  `<w:abstractNum w:abstractNumId="0">${level(0, 'decimal', '%1.')}${level(1, 'lowerLetter', '%2.')}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="1">${level(0, 'bullet', '•')}</w:abstractNum>` +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
  '<w:num w:numId="2"><w:abstractNumId w:val="0"/>' +
  '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>' +
  '<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>' +
  `<w:abstractNum w:abstractNumId="2">${level(0, 'upperRoman', '%1.')}</w:abstractNum>` +
  '<w:num w:numId="4"><w:abstractNumId w:val="2"/></w:num>';

function docx(body: string, extraNumbering = '', styles = ''): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId9" Type="${NUMREL}" Target="numbering.xml"/>` +
        `<Relationship Id="rId8" Type="${STYLESREL}" Target="styles.xml"/></Relationships>`
    ),
    'word/numbering.xml': strToU8(
      `<w:numbering xmlns:w="${W}">${NUMBERING}${extraNumbering}</w:numbering>`
    ),
    'word/styles.xml': strToU8(`<w:styles xmlns:w="${W}">${styles}</w:styles>`),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
  });
}

const item = (text: string, numId?: string, ilvl = 0): string =>
  `<w:p>${numId ? `<w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>` : ''}` +
  `<w:r><w:t>${text}</w:t></w:r></w:p>`;

const open: DocxEditorInstance[] = [];
afterEach(() => {
  for (const editor of open.splice(0)) editor.destroy();
});

function mount(bytes: Uint8Array, author?: string): DocxEditorInstance {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: bytes, ...(author ? { author } : {}) });
  open.push(editor);
  if (!editor.surface) throw new Error('surface failed to mount');
  return editor;
}

function caretIn(editor: DocxEditorInstance, index: number): void {
  const surface = editor.surface!;
  const point = { paragraphId: surface.session.paragraphIds()[index]!, offset: 0 };
  surface.setSelection({ anchor: point, head: point });
}

const markers = (editor: DocxEditorInstance) =>
  editor
    .surface!.layout()
    .pages.flatMap((page) => page.fragments)
    .flatMap((fragment) => (fragment.kind === 'paragraph' ? [fragment.marker?.text ?? null] : []));

async function reopened(editor: DocxEditorInstance): Promise<DocxEditorInstance> {
  return mount(new Uint8Array(await editor.save()));
}

describe('restartListNumbering', () => {
  test('restarts the caret item and the later items of its list at 1', async () => {
    const editor = mount(
      docx(item('a', '1') + item('b', '1') + item('c', '1') + item('d', '1', 1) + item('e', '1'))
    );
    caretIn(editor, 2);
    expect(editor.can({ type: 'restartListNumbering' }).ok).toBe(true);
    expect(editor.exec({ type: 'restartListNumbering' }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '2.', '1.', 'a.', '2.']);
    const again = await reopened(editor);
    expect(markers(again)).toEqual(['1.', '2.', '1.', 'a.', '2.']);
    // One undo step restores the single list.
    editor.exec({ type: 'undo' });
    expect(markers(editor)).toEqual(['1.', '2.', '3.', 'a.', '4.']);
  });

  test('sets the numbering value of the caret item', async () => {
    const editor = mount(docx(item('a', '1') + item('b', '1') + item('c', '1')));
    caretIn(editor, 1);
    expect(editor.exec({ type: 'restartListNumbering', startAt: 7 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '7.', '8.']);
    const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/numbering.xml']!);
    expect(xml).toContain('<w:startOverride w:val="7"/>');
  });

  test('refuses a caret outside a numbered item, a no-op, and a bad value', () => {
    const editor = mount(docx(item('plain') + item('bullet', '3') + item('a', '1')));
    caretIn(editor, 0);
    expect(editor.can({ type: 'restartListNumbering' }).ok).toBe(false);
    caretIn(editor, 1);
    expect(editor.can({ type: 'restartListNumbering' }).ok).toBe(false);
    // The first item of its list, already at 1.
    caretIn(editor, 2);
    expect(editor.can({ type: 'restartListNumbering' }).ok).toBe(false);
    expect(editor.can({ type: 'restartListNumbering', startAt: 3 }).ok).toBe(true);
    const noOp = editor.can({ type: 'restartListNumbering' });
    expect(noOp.ok ? null : noOp.code).toBe('unsupported');
    const bad = editor.exec({ type: 'restartListNumbering', startAt: 1.5 });
    expect(bad.ok ? null : bad.code).toBe('invalidArgs');
    const high = editor.exec({ type: 'restartListNumbering', startAt: 10000 });
    expect(high.ok ? null : high.code).toBe('invalidArgs');
    expect(markers(editor)).toEqual([null, '•', '1.']);
  });
});

describe('continueListNumbering', () => {
  test('moves a restarted list onto the list before it', async () => {
    const editor = mount(
      docx(item('a', '1') + item('b', '1') + item('gap') + item('c', '2') + item('d', '2'))
    );
    expect(markers(editor)).toEqual(['1.', '2.', null, '1.', '2.']);
    caretIn(editor, 3);
    expect(editor.can({ type: 'continueListNumbering' }).ok).toBe(true);
    expect(editor.exec({ type: 'continueListNumbering' }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '2.', null, '3.', '4.']);
    expect(markers(await reopened(editor))).toEqual(['1.', '2.', null, '3.', '4.']);
    editor.exec({ type: 'undo' });
    expect(markers(editor)).toEqual(['1.', '2.', null, '1.', '2.']);
  });

  test('refuses a later item, and a list with no earlier numbered list', () => {
    const editor = mount(docx(item('a', '2') + item('b', '2')));
    caretIn(editor, 0);
    expect(editor.can({ type: 'continueListNumbering' }).ok).toBe(false);
    caretIn(editor, 1);
    const refused = editor.exec({ type: 'continueListNumbering' });
    expect(refused.ok).toBe(false);
  });

  test('restart then continue round-trips the numbering', () => {
    const editor = mount(docx(item('a', '1') + item('b', '1') + item('c', '1')));
    caretIn(editor, 1);
    expect(editor.exec({ type: 'restartListNumbering' }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '1.', '2.']);
    expect(editor.exec({ type: 'continueListNumbering' }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '2.', '3.']);
  });
});

// "Set numbering value": continue the earlier list and advance the count to a value.
describe('continueListNumbering with startAt', () => {
  const twoLists = () =>
    docx(item('a', '4') + item('b', '4') + item('gap') + item('c', '1') + item('d', '1'));

  test('advances the continued list to the value, in the earlier list format', async () => {
    const editor = mount(twoLists());
    caretIn(editor, 3);
    expect(editor.can({ type: 'continueListNumbering', startAt: 5 }).ok).toBe(true);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 5 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I.', 'II.', null, 'V.', 'VI.']);
    const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/numbering.xml']!);
    expect(xml).toMatch(
      /<w:num w:numId="5"><w:abstractNumId w:val="2"\/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"\/>/
    );
    expect(markers(await reopened(editor))).toEqual(['I.', 'II.', null, 'V.', 'VI.']);
    // One undo step restores the separate lists.
    editor.exec({ type: 'undo' });
    expect(markers(editor)).toEqual(['I.', 'II.', null, '1.', '2.']);
  });

  test('a value equal to the next number is a plain continue', async () => {
    const editor = mount(twoLists());
    caretIn(editor, 3);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 3 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I.', 'II.', null, 'III.', 'IV.']);
    const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/numbering.xml']!);
    expect(xml.match(/<w:num /g)?.length).toBe(4);
  });

  test('in suggesting mode, the move is a paragraph property change to review', async () => {
    const editor = mount(twoLists(), 'Reviewer');
    editor.surface!.setEditingMode('suggest');
    caretIn(editor, 3);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 5 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I.', 'II.', null, 'V.', 'VI.']);
    const files = unzipSync(new Uint8Array(await editor.save()));
    expect(strFromU8(files['word/document.xml']!)).toContain('<w:pPrChange w:author="Reviewer"');
    // Rejecting every change restores the separate lists.
    editor.surface!.setEditingMode('edit');
    const rejected = editor.surface!.applyAutomationOps(() => [
      { op: 'rejectAllRevisions' as const },
    ]);
    expect(rejected.rejected).toBe(false);
    expect(markers(editor)).toEqual(['I.', 'II.', null, '1.', '2.']);
  });

  test('refuses a value below the next number, and a value out of range', () => {
    const editor = mount(twoLists());
    caretIn(editor, 3);
    const low = editor.exec({ type: 'continueListNumbering', startAt: 2 });
    expect(low.ok).toBe(false);
    expect(low.ok ? null : low.reason).toBe(LIST_CONTINUE_VALUE_REFUSAL);
    // A value refusal is about the argument, so its code is `invalidArgs`.
    expect(low.ok ? null : low.code).toBe('invalidArgs');
    const high = editor.can({ type: 'continueListNumbering', startAt: 10000 });
    expect(high.ok ? null : high.code).toBe('invalidArgs');
    expect(editor.can({ type: 'continueListNumbering', startAt: 10000 }).ok).toBe(false);
    expect(editor.can({ type: 'continueListNumbering', startAt: 2.5 }).ok).toBe(false);
    expect(markers(editor)).toEqual(['I.', 'II.', null, '1.', '2.']);
  });
});

describe('listNumberingValue', () => {
  test('reads the value, the format, and the continued value at the caret', () => {
    const editor = mount(
      docx(item('plain') + item('a', '4') + item('b', '4') + item('c', '1') + item('d', '1'))
    );
    caretIn(editor, 0);
    expect(editor.query({ type: 'listNumberingValue' })).toBeNull();
    caretIn(editor, 3);
    expect(editor.query({ type: 'listNumberingValue' })).toMatchObject({
      paragraphId: editor.surface!.session.paragraphIds()[3],
      markerPrefix: '',
      markerSuffix: '.',
      value: 1,
      numFmt: 'decimal',
      continueValue: 3,
      continueRefusal: null,
      refusal: null,
    });
    caretIn(editor, 4);
    expect(editor.query({ type: 'listNumberingValue' })).toMatchObject({
      value: 2,
      continueValue: null,
      continueRefusal: LIST_CONTINUE_FIRST_ITEM_REFUSAL,
    });
    caretIn(editor, 1);
    expect(editor.query({ type: 'listNumberingValue' })).toMatchObject({
      value: 1,
      numFmt: 'upperRoman',
      continueRefusal: LIST_CONTINUE_REFUSAL,
    });
  });

  test('counts a continued sub-level from the earlier list', () => {
    const editor = mount(
      docx(item('a', '1') + item('a1', '1', 1) + item('gap') + item('b1', '2', 1))
    );
    caretIn(editor, 3);
    expect(editor.query({ type: 'listNumberingValue' })?.continueValue).toBe(2);
    expect(editor.exec({ type: 'continueListNumbering' }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', 'a.', null, 'b.']);
  });
});

describe('an advanced continue in a multi-level list', () => {
  test('overrides the start of the item level only, so the higher level counts on', async () => {
    const editor = mount(
      docx(item('a', '1') + item('b', '1') + item('b1', '1', 1) + item('gap') + item('c1', '2', 1))
    );
    expect(markers(editor)).toEqual(['1.', '2.', 'a.', null, 'b.']);
    caretIn(editor, 4);
    expect(editor.query({ type: 'listNumberingValue' })?.continueValue).toBe(2);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 5 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['1.', '2.', 'a.', null, 'e.']);
    const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/numbering.xml']!);
    expect(xml).toContain(
      '<w:num w:numId="5"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride></w:num>'
    );
    expect(markers(await reopened(editor))).toEqual(['1.', '2.', 'a.', null, 'e.']);
  });
});

describe('a list that replaces a level with its own start', () => {
  // `w:num` 6 replaces level 0 of the roman definition, with its own `w:start` (§17.9.8).
  const replaced =
    '<w:num w:numId="6"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0">' +
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/>' +
    '<w:lvlJc w:val="left"/></w:lvl></w:lvlOverride></w:num>';
  const lists = () =>
    docx(item('a', '6') + item('b', '6') + item('gap') + item('c', '1') + item('d', '1'), replaced);

  test('an advanced continue draws the value, not the copied start', () => {
    const editor = mount(lists());
    expect(markers(editor)).toEqual(['I)', 'II)', null, '1.', '2.']);
    caretIn(editor, 3);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 9 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I)', 'II)', null, 'IX)', 'X)']);
  });

  test('a replacing level without its own start takes the value too', async () => {
    const editor = mount(
      docx(
        item('a', '6') + item('b', '6') + item('gap') + item('c', '1') + item('d', '1'),
        replaced.replace('<w:start w:val="1"/>', '')
      )
    );
    expect(markers(editor)).toEqual(['I)', 'II)', null, '1.', '2.']);
    caretIn(editor, 3);
    expect(editor.exec({ type: 'continueListNumbering', startAt: 9 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I)', 'II)', null, 'IX)', 'X)']);
    // `w:start` comes first in CT_Lvl, and the saved copy keeps that order.
    const reopenedEditor = await reopened(editor);
    expect(markers(reopenedEditor)).toEqual(['I)', 'II)', null, 'IX)', 'X)']);
    const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/numbering.xml']!);
    expect(xml).toContain(
      '<w:startOverride w:val="9"/><w:lvl w:ilvl="0"><w:start w:val="9"/><w:numFmt w:val="upperRoman"/>'
    );
  });

  test('a continue previews the earlier list format', () => {
    const editor = mount(lists());
    caretIn(editor, 3);
    const read = editor.query({ type: 'listNumberingValue' })!;
    expect(read.continueFormat).toEqual({
      numFmt: 'upperRoman',
      markerPrefix: '',
      markerSuffix: ')',
    });
    expect(numberingValuePreview(read, '9', 'continue')).toBe('IX)');
    expect(numberingValuePreview(read, '9', 'restart')).toBe('9.');
    // Without an earlier item at the same level, a continue has no preview to draw.
    expect(numberingValuePreview({ ...read, continueFormat: null }, '9', 'continue')).toBeNull();
  });

  test('a restart at a value draws the value', () => {
    const editor = mount(lists());
    caretIn(editor, 1);
    expect(editor.exec({ type: 'restartListNumbering', startAt: 7 }).ok).toBe(true);
    expect(markers(editor)).toEqual(['I)', 'VII)', null, '1.', '2.']);
  });
});

describe('a heading numbered through its style', () => {
  const headingNumbering =
    '<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/>' +
    '<w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/>' +
    '<w:lvlJc w:val="left"/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="6"><w:abstractNumId w:val="3"/></w:num>';
  const headingStyle =
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:numPr><w:numId w:val="6"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';
  const heading = (text: string) =>
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

  test('is not a list that a continue joins', () => {
    const editor = mount(
      docx(
        heading('One') + heading('Two') + item('c', '1') + item('d', '1'),
        headingNumbering,
        headingStyle
      )
    );
    expect(markers(editor)).toEqual(['1', '2', '1.', '2.']);
    caretIn(editor, 2);
    expect(editor.can({ type: 'continueListNumbering' }).ok).toBe(false);
    expect(editor.query({ type: 'listNumberingValue' })?.continueValue ?? null).toBeNull();
  });
});
