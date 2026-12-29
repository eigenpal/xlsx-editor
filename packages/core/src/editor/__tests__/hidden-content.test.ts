// The content of a cell that a protected sheet hides (`CT_CellProtection/@hidden`, ECMA-376 Part 1,
// 18.8.33, with `CT_SheetProtection/@sheet`, 18.3.1.85). The grid shows the value. The formula bar,
// the cell editor, the snapshot, and the live region never give the content, for "all types of cell
// content, including formula, text, or numbers". An unlocked cell still takes a new entry.

import { afterEach, describe, expect, test } from 'bun:test';
import { readZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  destroyEditors,
  key,
  mount,
  revision,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const xf = (inner: string, attrs = 'applyProtection="1"') =>
  `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" ${attrs}>${inner}</xf>`;
/** The cell formats: 1 is locked and hidden, 2 is unlocked and hidden, 3 is unlocked. */
const STYLES = {
  cellXfs: [
    xf('<protection hidden="1"/>'),
    xf('<protection locked="0" hidden="1"/>'),
    xf('<protection locked="0"/>'),
  ],
};
const [LOCKED, OPEN, PLAIN] = [1, 2, 3];
const FORMULA = 'SUM(D1:D2)*977';
const PROTECTED = { beforeMerges: '<sheetProtection sheet="1"/>' };

/** B2 has a formula with the result 14655, B3 a text, B4 a number, and B5 nothing. */
const sheet = (s: number, extra: Partial<FixtureSheet> = PROTECTED): FixtureSheet => ({
  name: 'Costs',
  headings: true,
  rows: [
    row(1, [c('D1', 5)]),
    row(2, [c('B2', 14655, { f: FORMULA, s }), c('D2', 10)]),
    row(3, [c('B3', 'shown text', { t: 'str', s })]),
    row(4, [c('B4', 4321, { s })]),
    row(5, [`<c r="B5" s="${s}"/>`]),
    row(6, [c('B6', 1, { s: PLAIN })]),
  ].join(''),
  ...extra,
});

async function opened(s: number, extra?: Partial<FixtureSheet>): Promise<Mounted> {
  const m = await mount();
  await m.editor.load(buildXlsx({ sheets: [sheet(s, extra)], styles: STYLES }));
  flushEditor(m.editor);
  return m;
}
const pick = (m: Mounted, ref: string) => {
  m.editor.selectReference(ref);
  flushEditor(m.editor);
  return m.editor.snapshot();
};
/** All the text of the page, with the fields and the attributes. */
const page = (m: Mounted): string => {
  const fields = [...m.doc.querySelectorAll<HTMLTextAreaElement>('textarea')].map((f) => f.value);
  return [m.doc.documentElement.outerHTML, ...fields].join('\n');
};
const said = (m: Mounted) =>
  [...m.host.querySelectorAll('[aria-live]')].map((el) => el.textContent).join('|');
/** The worksheet of a save, as XML. */
const saved = (m: Mounted): string => {
  const zip = readZip(m.editor.save()!);
  if (!zip.ok) throw new Error(zip.reason);
  return new TextDecoder().decode(zip.entries.get('/xl/worksheets/sheet1.xml'));
};
/** Put `text` in a field in one input event. */
const put = (field: HTMLTextAreaElement, text: string) => {
  field.value = text;
  field.dispatchEvent(new (win(field).InputEvent)('input', { bubbles: true }));
};

describe('a protected sheet with a hidden cell', () => {
  test('gives no content of a formula, a text, or a number, and paints the value', async () => {
    for (const s of [LOCKED, OPEN]) {
      const m = await opened(s);
      for (const [ref, value] of [
        ['B2', '14655'],
        ['B3', 'shown text'],
        ['B4', '4321'],
      ] as const) {
        const snap = pick(m, ref);
        expect([ref, snap.activeCell]).toEqual([ref, { ref, content: '' }]);
        expect(snap.activeCellContentHidden).toBe(true);
        expect(m.bar.value).toBe('');
        expect(page(m)).not.toContain('SUM(');
        expect(page(m)).not.toContain('977');
        expect(m.host.textContent).toContain(value);
        expect(said(m)).toContain(value);
      }
    }
  });

  test('says nothing is hidden for an empty cell and for a cell that shows its content', async () => {
    const m = await opened(OPEN);
    expect(pick(m, 'B5').activeCellContentHidden).toBe(false);
    const plain = pick(m, 'B6');
    expect([plain.activeCellContentHidden, plain.activeCell?.content]).toEqual([false, '1']);
  });

  test('hides nothing while the sheet has no active protection', async () => {
    for (const beforeMerges of ['', '<sheetProtection/>', '<sheetProtection sheet="0"/>']) {
      const m = await opened(LOCKED, { beforeMerges });
      const snap = pick(m, 'B2');
      expect(snap.activeCell?.content).toBe(`=${FORMULA}`);
      expect(snap.activeCellContentHidden).toBe(false);
      m.editor.beginEdit();
      expect(m.input.value).toBe(`=${FORMULA}`);
    }
  });

  test('a cell takes the hidden state of its cell style', async () => {
    const m = await mount();
    await m.editor.load(
      buildXlsx({
        sheets: [sheet(1)],
        styles: {
          cellStyleXfs: [
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"><protection hidden="1"/></xf>',
          ],
          cellXfs: ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/>'],
        },
      })
    );
    flushEditor(m.editor);
    expect(pick(m, 'B2').activeCell?.content).toBe('');
  });

  test('a formula with no result is not announced as empty', async () => {
    const m = await opened(OPEN, {
      ...PROTECTED,
      rows: row(2, [`<c r="B2" s="${OPEN}"><f>${FORMULA}</f></c>`]),
    });
    pick(m, 'B2');
    expect(said(m)).toContain('B2, content hidden by sheet protection');
    expect(said(m)).not.toContain('empty');
    expect(page(m)).not.toContain('977');
  });

  test('a locked cell still opens no editor', async () => {
    const m = await opened(LOCKED);
    pick(m, 'B2');
    expect(m.editor.beginEdit()).toMatchObject({ ok: false, refusal: { code: 'locked' } });
    expect(m.editor.setEditText('5')).toMatchObject({ ok: false, refusal: { code: 'locked' } });
    expect(page(m)).not.toContain('977');
  });

  test('view mode shows the value and not the content', async () => {
    const m = await opened(OPEN);
    m.editor.setMode('view');
    expect(pick(m, 'B2').activeCell?.content).toBe('');
    expect(page(m)).not.toContain('977');
  });
});

describe('an entry in an unlocked cell with hidden content', () => {
  const begin = async (ref = 'B2') => {
    const m = await opened(OPEN);
    pick(m, ref);
    return m;
  };

  test('the editor opens blank, and a blank commit keeps the cell', async () => {
    const starts: readonly ((m: Mounted) => void)[] = [
      (m) => void m.editor.beginEdit(),
      (m) => void m.editor.beginEdit('', 'enter'),
      (m) => void m.editor.setEditText(''),
      (m) => {
        m.editor.beginEdit();
        type(m.input, 'x');
        put(m.input, '');
      },
    ];
    for (const start of starts) {
      const m = await begin();
      const before = revision(m);
      start(m);
      flushEditor(m.editor);
      expect([m.input.value, m.editor.snapshot().editText]).toEqual(['', '']);
      expect(page(m)).not.toContain('977');
      expect(m.editor.commitEdit()).toEqual({ ok: true });
      flushEditor(m.editor);
      const snap = pick(m, 'B2');
      expect([snap.editing, snap.canUndo, revision(m)]).toEqual([false, false, before]);
      expect(snap.activeCellContentHidden).toBe(true);
      expect(m.host.textContent).toContain('14655');
    }
  });

  test('Escape keeps the cell', async () => {
    const m = await begin();
    m.editor.beginEdit();
    type(m.input, '12');
    key(m.input, 'Escape');
    flushEditor(m.editor);
    expect(m.editor.snapshot().canUndo).toBe(false);
    expect(m.bar.value).toBe('');
  });

  test('a new entry replaces the cell, and its content is hidden after the commit', async () => {
    const m = await begin();
    m.editor.beginEdit('8', 'enter');
    type(m.input, '80');
    expect(m.editor.snapshot().editText).toBe('880');
    m.editor.commitEdit();
    flushEditor(m.editor);
    const snap = pick(m, 'B2');
    expect([snap.activeCell?.content, snap.activeCellContentHidden]).toEqual(['', true]);
    expect(m.host.textContent).toContain('880');
    expect(m.host.textContent).not.toContain('14655');
    m.editor.undo();
    flushEditor(m.editor);
    expect(m.host.textContent).toContain('14655');
    expect(m.bar.value).toBe('');
  });

  test('a new formula shows while it is typed, and not after the commit', async () => {
    const m = await begin('B5');
    m.editor.beginEdit('=', 'enter');
    type(m.input, 'D1*3');
    expect(m.editor.snapshot().editText).toBe('=D1*3');
    m.editor.commitEdit();
    flushEditor(m.editor);
    const snap = pick(m, 'B5');
    expect([snap.activeCell?.content, snap.activeCellContentHidden]).toEqual(['', true]);
    expect(page(m)).not.toContain('D1*3');
  });

  test('Clear contents empties the cell, and so does an empty value of the host', async () => {
    for (const clear of [
      (m: Mounted) => m.editor.clearValues(),
      (m: Mounted) => m.editor.enterValue(''),
    ]) {
      const m = await begin();
      expect(clear(m)).toEqual({ ok: true });
      flushEditor(m.editor);
      const snap = pick(m, 'B2');
      expect([snap.activeCellContentHidden, snap.canUndo]).toEqual([false, true]);
      expect(m.host.textContent).not.toContain('14655');
    }
  });

  test('a save during a blank edit keeps the formula, and a save after an entry keeps the format', async () => {
    const m = await begin();
    m.editor.beginEdit();
    expect(saved(m)).toContain(`<f>${FORMULA}</f>`);
    m.editor.enterValue('6');
    const after = saved(m);
    expect(after).not.toContain(FORMULA);
    expect(after).toContain(`<c r="B2" s="${OPEN}"><v>6</v></c>`);
    expect(after).toContain('<sheetProtection sheet="1"/>');
  });
});
