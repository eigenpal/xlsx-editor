// The live help of an open formula edit (`formula-draft.ts`) in a happy-dom window: a press and a
// drag on the grid write a reference in the draft of the cell editor and of a formula bar field,
// F4 changes its markers, the function list takes its keys, and the outlines follow the draft.
//
// A draft becomes `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) only at the commit: the
// store revision does not move before it, and one undo takes the formula back. The active cell
// (`x:selection/@activeCell`, Part 1, 18.3.1.78) stays where the edit is. The standard does not
// say how an editor takes a reference from the pointer, so these tests hold the rules.
//
// The undo steps of a press and a drag are in `formula-draft-history.test.ts`.
//
// happy-dom has no `execCommand`. The tests run with one that types as a browser does, and
// without one, which is the path of a document that refuses the command.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { bindFormulaField } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  at,
  caret,
  chosen,
  click,
  content,
  D1,
  destroyEditors,
  draft,
  drag,
  hover,
  hovers,
  key,
  mount,
  type Mounted,
  open,
  options,
  OTHER,
  outlines,
  pointer,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

for (const where of ['cell', 'bar'] as const)
  for (const typing of [true, false])
    describe(`a formula in the ${where}, ${typing ? 'with' : 'without'} the insert command`, () => {
      test('a drag writes its range, and the edit stays open where it was', async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        press(m, 'C2');
        expect(draft(m)).toBe('=SUM(C2');
        drag(m, 'C4');
        expect(draft(m)).toBe('=SUM(C2:C4');
        drag(m, 'C6');
        drag(m, 'B5');
        // Each step starts from the draft of the press, in any direction from its cell.
        expect(draft(m)).toBe('=SUM(B2:C5');
        drag(m, 'C6');
        release(m, 'C6');
        drag(m, 'C1');
        expect([draft(m), m.field.value, m.input.value]).toEqual(Array(3).fill('=SUM(C2:C6'));
        expect(caret(m.field)).toEqual([10, 10]);
        expect(m.doc.activeElement).toBe(m.field);
        expect(active(m)).toEqual(D1);
        expect(revision(m)).toBe(before);
        type(m.field, ')');
        if (where === 'cell') key(m.field, 'Enter');
        else expect(m.editor.commitEdit('down').ok).toBe(true);
        expect(content(m, 'D1')).toBe('=SUM(C2:C6)');
        expect(m.editor.undo().ok).toBe(true);
        expect(content(m, 'D1')).toBe('');
        expect(m.editor.undo().ok).toBe(false);
      });

      test('a press replaces the last pointed reference, and typing ends that', async () => {
        const m = await open(where, '=', { typing });
        click(m, 'B2');
        click(m, 'C3');
        expect(draft(m)).toBe('=C3');
        type(m.field, '+');
        click(m, 'B1');
        expect(draft(m)).toBe('=C3+B1');
        expect(active(m)).toEqual(D1);
      });

      test('Escape in a drag puts the draft and the caret back, and a second one cancels', async () => {
        const m = await open(where, '=SUM(,1)', { typing });
        m.field.setSelectionRange(5, 5);
        press(m, 'B1');
        drag(m, 'C3');
        expect(draft(m)).toBe('=SUM(B1:C3,1)');
        expect(key(m.field, 'Escape').defaultPrevented).toBe(true);
        expect(draft(m)).toBe('=SUM(,1)');
        expect(caret(m.field)).toEqual([5, 5]);
        drag(m, 'C4');
        release(m, 'C4');
        expect(draft(m)).toBe('=SUM(,1)');
        // A key that is held does not go on to cancel the edit.
        key(m.field, 'Escape', { repeat: true });
        expect(m.editor.snapshot().editing).toBe(true);
        if (where === 'cell') {
          key(m.field, 'Escape');
          expect(m.editor.snapshot().editing).toBe(false);
        }
      });

      test('a selected reference takes the new range and keeps the rest of the text', async () => {
        const m = await open(where, '=SUM($B$1:$B$2,2)*3', { typing });
        m.field.setSelectionRange(5, 14);
        press(m, 'C2');
        drag(m, 'C4');
        release(m, 'C4');
        expect(draft(m)).toBe('=SUM($C$2:$C$4,2)*3');
        expect(caret(m.field)).toEqual([14, 14]);
        type(m.field, '+1');
        expect(draft(m)).toBe('=SUM($C$2:$C$4+1,2)*3');
      });

      test('F4 cycles the markers and leaves the caret after the reference', async () => {
        const m = await open(where, '=B1*2', { typing });
        m.field.setSelectionRange(1, 3);
        const seen = [1, 2, 3, 4].map(() => {
          expect(key(m.field, 'F4').defaultPrevented).toBe(true);
          return draft(m);
        });
        expect(seen).toEqual(['=$B$1*2', '=B$1*2', '=$B1*2', '=B1*2']);
        expect(caret(m.field)).toEqual([3, 3]);
        for (const init of [{ altKey: true }, { ctrlKey: true }, { metaKey: true }])
          expect(key(m.field, 'F4', init).defaultPrevented).toBe(false);
        expect(draft(m)).toBe('=B1*2');
      });

      test('a function name, a drag, and the close make one formula', async () => {
        const m = await open(where, '=su', { typing });
        expect(chosen(m)).toBe('SUM');
        expect(key(m.field, 'Tab').defaultPrevented).toBe(true);
        expect(draft(m)).toBe('=SUM(');
        expect(caret(m.field)).toEqual([5, 5]);
        expect(options(m)).toHaveLength(0);
        press(m, 'C2');
        drag(m, 'C6');
        release(m, 'C6');
        type(m.field, ')');
        expect(m.editor.commitEdit('down').ok).toBe(true);
        expect(content(m, 'D1')).toBe('=SUM(C2:C6)');
      });
    });

describe('a press that belongs to the grid', () => {
  test('a complete formula commits, and the pressed cell becomes active', async () => {
    const m = await open('cell', '=SUM(B1:B2)');
    hover(m, 'C3');
    expect(hovers(m)).toBe(0);
    click(m, 'C3');
    expect(m.editor.snapshot().editing).toBe(false);
    expect(active(m)).toEqual({ row: 2, col: 2 });
    expect(content(m, 'D1')).toBe('=SUM(B1:B2)');
  });

  test('a value commits, as before', async () => {
    const m = await open('bar', '12');
    click(m, 'C3');
    expect(active(m)).toEqual({ row: 2, col: 2 });
    expect(content(m, 'D1')).toBe('12');
  });

  test('a composing input method keeps its text', async () => {
    const m = await open('bar', '=SUM(');
    m.editor.setEditText('=SUM(', { composing: true });
    hover(m, 'C3');
    expect(hovers(m)).toBe(0);
    click(m, 'C3');
    expect([draft(m), m.editor.snapshot().refusal?.code]).toEqual(['=SUM(', 'composing']);
    expect(active(m)).toEqual(D1);
  });

  test('a field without the keyboard takes no reference', async () => {
    const m = await open('bar', '=B1*2');
    m.bar.blur();
    click(m, 'C3');
    expect(active(m)).toEqual({ row: 2, col: 2 });
    expect(content(m, 'D1')).toBe('=B1*2');
  });

  test('a press on a heading writes nothing', async () => {
    const m = await open('cell', '=B1*2');
    press(m, 'C3', { clientY: 2 });
    release(m, 'C3', { clientY: 2 });
    expect(content(m, 'D1')).toBe('=B1*2');
  });
});

describe('the formula bar with no open edit', () => {
  async function stored() {
    const m = await mount();
    m.editor.enterValue('=SUM(B1:B2)*2', D1);
    m.editor.select(D1);
    flushEditor(m.editor);
    const before = revision(m);
    m.bar.focus();
    expect([m.editor.snapshot().editing, revision(m)]).toEqual([false, before]);
    return m;
  }

  test('a selected argument shows its hint without changing the formula or taking keys', async () => {
    const m = await stored();
    m.editor.enterValue('=SUMIF(B1:B5,">0",C1:C5)', D1);
    flushEditor(m.editor);
    const before = revision(m);
    const start = m.bar.value.indexOf('C1:C5');
    expect(start).toBeGreaterThan(0);
    m.bar.setSelectionRange(start, start + 5);
    m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
    const hint = m.doc.querySelector('.xlsx-formula-menu-signature');
    expect(hint?.textContent).toContain('SUMIF');
    expect(hint?.querySelector('strong')?.textContent).toContain('sum range');
    expect(options(m)).toHaveLength(0);
    expect([m.doc.activeElement === m.bar, m.editor.snapshot().editing, revision(m)]).toEqual([
      true,
      false,
      before,
    ]);
    m.bar.blur();
    expect(m.doc.querySelector('.xlsx-formula-menu-signature')).toBeNull();
  });

  test('a selected reference takes the pointed cells and keeps the text after it', async () => {
    const m = await stored();
    const before = revision(m);
    m.bar.setSelectionRange(5, 10);
    m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
    expect(m.editor.snapshot().editing).toBe(false);
    hover(m, 'C2');
    expect(hovers(m)).toBe(1);
    press(m, 'C2');
    drag(m, 'C5');
    release(m, 'C5');
    expect([draft(m), m.bar.value]).toEqual(['=SUM(C2:C5)*2', '=SUM(C2:C5)*2']);
    expect(caret(m.bar)).toEqual([10, 10]);
    expect(m.doc.activeElement).toBe(m.bar);
    expect([active(m), revision(m)]).toEqual([D1, before]);
    expect(m.editor.commitEdit().ok).toBe(true);
    expect(content(m, 'D1')).toBe('=SUM(C2:C5)*2');
  });

  test('the field shows the marks and the outlines of the formula, and opens no edit', async () => {
    const m = await stored();
    const shown = () => [
      m.doc.querySelectorAll('.xlsx-formula-ink-mark').length,
      outlines(m),
      m.host.querySelectorAll('.xlsx-formula-outline--active').length,
    ];
    const before = revision(m);
    key(m.bar, 'End');
    m.bar.setSelectionRange(6, 6);
    m.bar.dispatchEvent(new (win(m.bar).KeyboardEvent)('keyup', { key: 'ArrowLeft' }));
    expect(shown()).toEqual([1, 1, 1]);
    expect(m.doc.querySelector('.xlsx-formula-menu')).toBeNull();
    expect([m.editor.snapshot().editing, revision(m)]).toEqual([false, before]);
    // Another active cell with no formula, with the keyboard still in the field.
    m.editor.select({ row: 0, col: 1 });
    expect(shown()).toEqual([0, 0, 0]);
    m.editor.select(D1);
    flushEditor(m.editor);
    expect(shown().slice(0, 2)).toEqual([1, 1]);
    m.editor.setMode('view');
    m.bar.readOnly = true;
    m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
    expect(shown().slice(0, 2)).toEqual([1, 1]);
    m.bar.blur();
    expect(shown()).toEqual([0, 0, 0]);
  });

  test('a caret alone starts no edit: the press selects a cell', async () => {
    const m = await stored();
    m.bar.setSelectionRange(6, 6);
    hover(m, 'C3');
    expect(hovers(m)).toBe(0);
    click(m, 'C3');
    expect(m.editor.snapshot().editing).toBe(false);
    expect(active(m)).toEqual({ row: 2, col: 2 });
    expect(content(m, 'D1')).toBe('=SUM(B1:B2)*2');
  });

  test('a read-only field takes no reference and no key', async () => {
    const m = await stored();
    m.editor.setMode('view');
    m.bar.readOnly = true;
    m.bar.setSelectionRange(5, 10);
    expect(key(m.bar, 'F4').defaultPrevented).toBe(false);
    click(m, 'C3');
    expect(m.editor.snapshot().editing).toBe(false);
    expect(active(m)).toEqual({ row: 2, col: 2 });
  });

  test('a locked cell stays as it is, and the press selects', async () => {
    const m = await mount({
      sheets: [
        {
          name: 'Costs',
          headings: true,
          rows: row(1, [c('B1', 1), '<c r="D1"><f>SUM(B1:B2)</f><v>1</v></c>']),
          beforeMerges: '<sheetProtection sheet="1"/>',
        },
      ],
    });
    m.editor.select(D1);
    flushEditor(m.editor);
    expect(m.editor.snapshot().protection).not.toBeNull();
    const before = revision(m);
    m.bar.focus();
    m.bar.setSelectionRange(5, 10);
    key(m.bar, 'F4');
    expect([m.bar.value, caret(m.bar)]).toEqual(['=SUM(B1:B2)', [5, 10]]);
    expect(m.editor.snapshot().refusal?.code).toBe('locked');
    click(m, 'C3');
    expect([m.editor.snapshot().editing, revision(m)]).toEqual([false, before]);
    expect(m.editor.snapshot().refusal).toBeNull();
    expect(content(m, 'D1')).toBe('=SUM(B1:B2)');
  });
});

describe('the gesture', () => {
  test('Shift extends the last pointed reference from its first cell', async () => {
    const m = await open('cell', '=SUM(');
    click(m, 'B4');
    click(m, 'C2', { shiftKey: true });
    expect(draft(m)).toBe('=SUM(B2:C4');
  });

  test('F4 keeps the last pointed reference live', async () => {
    const m = await open('cell', '=');
    click(m, 'B2');
    key(m.field, 'F4');
    click(m, 'C3');
    expect(draft(m)).toBe('=$C$3');
  });

  test('the press and its double-click keep the keyboard and open nothing', async () => {
    const m = await open('bar', '=');
    click(m, 'B2');
    for (const type of ['mousedown', 'dblclick']) {
      const e = new (win(m.stage).MouseEvent)(type, {
        bubbles: true,
        cancelable: true,
        ...at(m, 'B2'),
      });
      m.stage.dispatchEvent(e);
      expect(e.defaultPrevented).toBe(true);
    }
    expect([draft(m), m.doc.activeElement === m.bar]).toEqual(['=B2', true]);
  });

  test('a small move inside the press writes no range', async () => {
    const m = await open('cell', '=');
    const p = at(m, 'B2');
    const colHead = m.host.querySelector('[data-col="1"]') as HTMLElement;
    const edge = p.clientX + Number.parseFloat(colHead.style.width) / 2;
    press(m, 'B2', { clientX: edge - 1 });
    drag(m, 'B2', { clientX: edge + 1 });
    expect(draft(m)).toBe('=B2');
    drag(m, 'B2', { clientX: edge + 10 });
    expect(draft(m)).toBe('=B2:C2');
  });

  for (const [name, end] of [
    ['pointercancel', (m: Mounted) => pointer(m, 'pointercancel', 'C4')],
    ['lostpointercapture', (m: Mounted) => pointer(m, 'lostpointercapture', 'C4')],
    ['a move with no button', (m: Mounted) => pointer(m, 'pointermove', 'C5', { buttons: 0 })],
    ['another zoom', (m: Mounted) => m.editor.setZoom(1.5)],
    ['another revision', (m: Mounted) => m.editor.enterValue('9', { row: 5, col: 0 })],
    ['the keyboard on another control', (m: Mounted) => m.input.blur()],
  ] as const)
    test(`${name} ends the drag and puts the draft back`, async () => {
      const m = await open('cell', '=SUM(,1)');
      m.field.setSelectionRange(5, 5);
      press(m, 'B1');
      drag(m, 'C4');
      expect(draft(m)).toBe('=SUM(B1:C4,1)');
      end(m);
      expect(draft(m)).toBe('=SUM(,1)');
      drag(m, 'C6');
      expect(draft(m)).toBe('=SUM(,1)');
    });

  test('the capture that ends after the release keeps the reference', async () => {
    const m = await open('cell', '=SUM(');
    click(m, 'B2');
    pointer(m, 'lostpointercapture', 'B2');
    expect(draft(m)).toBe('=SUM(B2');
  });

  test('a text typed during the drag stays', async () => {
    const m = await open('cell', '=SUM(');
    press(m, 'B2');
    type(m.field, ',');
    drag(m, 'C4');
    release(m, 'C4');
    expect(draft(m)).toBe('=SUM(B2,');
  });

  test('a surface that closes in a drag drops its reference', async () => {
    const m = await open('bar', '=1+2*');
    m.field.setSelectionRange(5, 5);
    press(m, 'B2');
    m.editor.detach();
    expect(m.editor.snapshot().editing).toBe(false);
    expect(m.doc.querySelector('.xlsx-formula-menu')).toBeNull();
    expect(m.editor.snapshot().refusal).not.toBeNull();
  });

  test('a touch points with a tap, and a pan writes nothing', async () => {
    const m = await open('cell', '=SUM(');
    const touch = { pointerType: 'touch' };
    press(m, 'B2', touch);
    expect(draft(m)).toBe('=SUM(');
    pointer(m, 'pointermove', 'C5', { ...touch, buttons: 1 });
    release(m, 'C5', touch);
    expect(draft(m)).toBe('=SUM(');
    click(m, 'B3', touch);
    expect([draft(m), active(m)]).toEqual(['=SUM(B3', D1]);
  });

  test('a merged range alone gives its first cell', async () => {
    const m = await open('cell', '=SUM(', {
      sheets: [{ ...SHEET, merges: ['B2:C3'] }],
    });
    press(m, 'C3');
    expect(draft(m)).toBe('=SUM(B2');
    drag(m, 'C4');
    expect(draft(m)).toBe('=SUM(B2:C4');
    drag(m, 'C2');
    expect(draft(m)).toBe('=SUM(B2');
  });
});

describe('the outlines', () => {
  test('hovering an address emphasizes its range without moving the caret', async () => {
    for (const where of ['cell', 'bar'] as const) {
      const text = '=SUM(B1:B3)-SUM(C1:C3)';
      const m = await open(where, text);
      const { field } = m;
      // The caret is after the text, so no reference is at it.
      field.setSelectionRange(text.length, text.length);
      const w = win(field);
      const strong = () =>
        [...m.host.querySelectorAll('.xlsx-formula-outline--active')].map((el) => el.className);
      const spans = [...m.doc.querySelectorAll<HTMLElement>('.xlsx-formula-ink-mark')];
      const box = (left: number) => new w.DOMRect(left, 0, 40, 20);
      m.doc.querySelector('.xlsx-formula-ink-view')!.getBoundingClientRect = () =>
        new w.DOMRect(0, 0, 400, 20);
      spans.forEach((el, i) => {
        el.getClientRects = () => [box(i * 100)] as unknown as DOMRectList;
      });
      let run: FrameRequestCallback = () => {};
      w.requestAnimationFrame = (next) => ((run = next), 1);
      const over = (type: string, clientX: number) => {
        const at = { bubbles: true, pointerType: 'mouse', buttons: 0, clientX, clientY: 10 };
        field.dispatchEvent(new w.PointerEvent(type, at));
        run(0);
      };
      expect(strong()).toEqual([]);
      over('pointermove', 10);
      expect(strong()).toEqual([expect.stringContaining('xlsx-formula-color-0')]);
      over('pointermove', 110);
      expect(strong()).toEqual([expect.stringContaining('xlsx-formula-color-1')]);
      over('pointermove', 60);
      expect(strong()).toEqual([]);
      over('pointermove', 10);
      over('pointerleave', 10);
      expect(strong()).toEqual([]);
      expect([draft(m), ...caret(field)]).toEqual([text, text.length, text.length]);
      // No outline is left when the edit ends with the pointer over a reference.
      over('pointermove', 10);
      m.editor.cancelEdit();
      expect(outlines(m)).toBe(0);
    }
  });

  test('follow the draft and the pointer, and go with the edit', async () => {
    const m = await open('cell', '=B1+C1+');
    expect([outlines(m), hovers(m)]).toEqual([2, 0]);
    hover(m, 'B4');
    expect([outlines(m), hovers(m)]).toEqual([3, 1]);
    flushEditor(m.editor);
    expect(outlines(m)).toBe(3);
    click(m, 'B4');
    flushEditor(m.editor);
    // The pressed cell has the outline of its reference, not one more of the pointer.
    expect([outlines(m), hovers(m)]).toEqual([3, 0]);
    hover(m, 'B5');
    expect(hovers(m)).toBe(1);
    pointer(m, 'pointerleave', 'B5');
    expect(hovers(m)).toBe(0);
    m.editor.cancelEdit();
    expect(outlines(m)).toBe(0);
  });

  test('mark the reference at the caret, and never the text of a value', async () => {
    const m = await open('cell', 'B1');
    expect(outlines(m)).toBe(0);
    m.editor.cancelEdit();
    m.editor.beginEdit('=B1+C2', 'edit');
    m.input.setSelectionRange(2, 2);
    key(m.input, 'Shift');
    m.input.dispatchEvent(new (win(m.input).KeyboardEvent)('keyup', { key: 'ArrowLeft' }));
    expect(m.host.querySelectorAll('.xlsx-formula-outline--active')).toHaveLength(1);
  });
});

describe('the marks in the text', () => {
  const marks = (m: Mounted) =>
    [...m.doc.querySelectorAll('.xlsx-formula-ink-mark')].map((el) => el.textContent);

  test('stand in the field with the keyboard, in the colors of the grid', async () => {
    const m = await open('cell', '=B1+C1');
    expect(marks(m)).toEqual(['B1', 'C1']);
    const color = (el: Element | null) => /xlsx-formula-color-\d/.exec(el?.className ?? '')?.[0];
    expect(color(m.doc.querySelector('.xlsx-formula-ink-mark--active'))).toBe(
      color(m.doc.querySelector('.xlsx-formula-outline--active'))
    );
    const first = m.doc.querySelector('.xlsx-formula-ink-mark');
    m.field.setSelectionRange(2, 2);
    key(m.field, 'Shift');
    m.field.dispatchEvent(new (win(m.field).KeyboardEvent)('keyup', { key: 'ArrowLeft' }));
    expect(m.doc.querySelector('.xlsx-formula-ink-mark--active')).toBe(first);
    m.bar.focus();
    expect(
      [m.input, m.bar].map((f) => !!f.parentNode!.querySelector(':scope > .xlsx-formula-ink'))
    ).toEqual([false, true]);
    m.bar.blur();
    expect(marks(m)).toEqual([]);
    expect(outlines(m)).toBe(2);
    m.bar.focus();
    m.editor.cancelEdit();
    expect([marks(m).length, outlines(m)]).toEqual([0, 0]);
  });

  test('go with the field and with the editor', async () => {
    const m = await open('bar', '=B1+C1');
    bindFormulaField(m.editor, m.bar, null);
    expect(marks(m)).toEqual([]);
    bindFormulaField(m.editor, null, m.bar);
    expect(marks(m)).toEqual(['B1', 'C1']);
    m.editor.destroy();
    expect(marks(m)).toEqual([]);
  });
});

describe('a sheet or a defined name in the formula list', () => {
  const definedNames = [
    '<definedName name="CostRate" localSheetId="0">Costs!$B$1</definedName>',
    '<definedName name="Supply">Costs!$B$2</definedName>',
    '<definedName name="SupplyPrice">Costs!$B$3</definedName>',
  ].join('');
  for (const where of ['cell', 'bar'] as const) {
    test(`${where} inserts the quoted sheet prefix and lets the user type the cell`, async () => {
      const m = await open(where, '=SUM(Ki', {
        sheets: [SHEET, { ...OTHER, name: "Kit's stock" }],
      });
      const rev = revision(m);
      expect(chosen(m)).toBe("Kit's stock");
      expect(options(m)[0]?.textContent).toContain('Worksheet');
      key(m.field, 'Tab');
      expect(draft(m)).toBe("=SUM('Kit''s stock'!");
      expect(options(m)).toHaveLength(0);
      type(m.field, 'A1)');
      expect(draft(m)).toBe("=SUM('Kit''s stock'!A1)");
      expect(revision(m)).toBe(rev);
      expect(m.doc.activeElement).toBe(m.field);
    });

    test(`${where} shows both functions and names and commits an exact name on Tab`, async () => {
      const m = await open(where, '=su', { definedNames });
      const rows = options(m).map((row) => row.textContent);
      expect(rows.some((row) => row?.startsWith('SUM('))).toBe(true);
      expect(rows.some((row) => row?.includes('Supply Workbook name'))).toBe(true);
      expect(rows.length).toBeLessThanOrEqual(8);
      type(m.field, 'pply');
      expect(chosen(m)).toBe('Supply');
      const tab = key(m.field, 'Tab');
      if (where === 'bar') {
        expect(tab.defaultPrevented).toBe(false);
        expect(m.editor.commitEdit('right').ok).toBe(true);
      }
      expect([m.editor.snapshot().editing, active(m)]).toEqual([false, { row: 0, col: 4 }]);
      expect(content(m, 'D1')).toBe('=supply');
    });

    test(`${where} Enter keeps a complete name when a longer name starts with it`, async () => {
      const m = await open(where, '=supply', { definedNames });
      expect(chosen(m)).toBe('Supply');
      const before = revision(m);
      if (where === 'cell') key(m.field, 'Enter');
      else {
        expect(key(m.field, 'Enter').defaultPrevented).toBe(false);
        expect(m.editor.commitEdit('down').ok).toBe(true);
      }
      expect(revision(m)).not.toBe(before);
      expect(content(m, 'D1')).toBe('=supply');
    });

    test(`${where} gives the scope of the name without its definition`, async () => {
      const m = await open(where, '=CostR', { definedNames });
      expect(options(m)[0]?.textContent).toBe("CostRate Name on the formula's sheet");
      key(m.field, 'Tab');
      expect(draft(m)).toBe('=CostRate');
      expect(options(m)).toHaveLength(0);
      expect(m.doc.activeElement).toBe(m.field);
    });
  }
});

describe('the function list', () => {
  for (const where of ['cell', 'bar'] as const) {
    for (const accept of ['Tab', 'Enter']) {
      test(`${where} replaces the name and keeps the arguments with ${accept}`, async () => {
        const m = await open(where, '=SUM(F5:F14)');
        m.field.setSelectionRange(1, 4);
        type(m.field, 'count');
        key(m.field, 'ArrowDown');
        expect(chosen(m)).toBe('COUNTA');
        expect(key(m.field, accept).defaultPrevented).toBe(true);
        expect(draft(m)).toBe('=COUNTA(F5:F14)');
        expect(caret(m.field)).toEqual([8, 8]);
        expect(options(m)).toHaveLength(0);
        expect(m.doc.activeElement).toBe(m.field);
        key(m.field, 'z', { ctrlKey: true });
        expect(draft(m)).toBe('=count(F5:F14)');
      });
    }

    for (const accept of ['Enter', 'Tab'])
      test(`${where} ${accept} commits a complete call after a name change`, async () => {
        const m = await open(where, '=SUM(F5:F14)');
        m.field.setSelectionRange(1, 4);
        type(m.field, 'count');
        expect(options(m).length).toBeGreaterThan(1);
        const event = key(m.field, accept);
        if (where === 'bar') {
          // The adapter handles the key when the list leaves it to the formula bar.
          expect(event.defaultPrevented).toBe(false);
          expect(m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down').ok).toBe(true);
        }
        expect(m.editor.snapshot().editing).toBe(false);
        expect(content(m, 'D1')).toBe('=COUNT(F5:F14)');
      });
  }

  test('the arrows move the highlight and Enter takes that row', async () => {
    const m = await open('cell', '=su');
    const first = chosen(m);
    key(m.field, 'ArrowDown');
    const second = chosen(m);
    expect(second).not.toBe(first);
    expect(m.field.getAttribute('aria-activedescendant')).toBeTruthy();
    key(m.field, 'ArrowUp');
    key(m.field, 'ArrowDown');
    key(m.field, 'Enter');
    expect(draft(m)).toBe(`=${second}(`);
    expect(m.editor.snapshot().editing).toBe(true);
  });

  for (const where of ['cell', 'bar'] as const) {
    test(`${where} Enter takes the first highlighted function without an arrow key`, async () => {
      const m = await open(where, '=su');
      const before = revision(m);
      expect(chosen(m)).toBe('SUM');
      expect(key(m.field, 'Enter').defaultPrevented).toBe(true);
      expect(draft(m)).toBe('=SUM(');
      expect(options(m)).toHaveLength(0);
      expect(revision(m)).toBe(before);
      expect(m.doc.activeElement).toBe(m.field);
    });
  }

  for (const where of ['cell', 'bar'] as const)
    test(`${where} Escape hides argument help and keeps the formula for a range pick`, async () => {
      const m = await open(where, '=AVERAGE(');
      const hint = () => m.doc.querySelector('.xlsx-formula-menu-signature');
      expect(hint()?.textContent).toContain('AVERAGE');
      const before = revision(m);
      expect(key(m.field, 'Escape').defaultPrevented).toBe(true);
      expect(hint()).toBeNull();
      key(m.field, 'Escape', { repeat: true });
      expect(draft(m)).toBe('=AVERAGE(');
      expect(m.doc.activeElement).toBe(m.field);
      click(m, 'B3');
      expect(draft(m)).toBe('=AVERAGE(B3');
      expect(hint()).not.toBeNull();
      expect(revision(m)).toBe(before);
    });

  test('Escape closes the list first, and then the edit', async () => {
    const m = await open('cell', '=su');
    key(m.field, 'Escape');
    expect([options(m).length, draft(m)]).toEqual([0, '=su']);
    key(m.field, 'Escape', { repeat: true });
    expect(draft(m)).toBe('=su');
    type(m.field, 'm');
    expect(options(m).length).toBeGreaterThan(0);
    key(m.field, 'Escape');
    key(m.field, 'Escape');
    expect(m.editor.snapshot().editing).toBe(false);
    expect(m.doc.querySelector('.xlsx-formula-menu')).toBeNull();
  });

  test('Shift+Tab, a key with a modifier, and a composed key keep their use', async () => {
    const m = await open('bar', '=su');
    for (const [k, init] of [
      ['Tab', { shiftKey: true }],
      ['Tab', { ctrlKey: true }],
      ['ArrowDown', { altKey: true }],
      ['Tab', { isComposing: true }],
    ] as const)
      expect(key(m.field, k, init).defaultPrevented).toBe(false);
    expect(draft(m)).toBe('=su');
  });

  test('a stored or a pasted formula shows no list', async () => {
    const m = await open('cell', '=su');
    m.editor.cancelEdit();
    m.editor.beginEdit('=su', 'edit');
    expect(options(m)).toHaveLength(0);
    type(m.input, 'm', 'insertFromPaste');
    expect(options(m)).toHaveLength(0);
  });

  test('a press on a row completes the name in the field', async () => {
    const m = await open('bar', '=1+su');
    const e = new (win(m.stage).MouseEvent)('click', { bubbles: true, cancelable: true });
    options(m)[0]!.dispatchEvent(e);
    expect([draft(m), m.doc.activeElement === m.bar]).toEqual(['=1+SUM(', true]);
  });
});

test('the reason of a refused commit takes the place of the argument hint', async () => {
  const m = await open('cell', '=SUM(B1');
  const hint = () => m.doc.querySelector('.xlsx-formula-menu-signature');
  expect(hint()).not.toBeNull();
  key(m.field, 'Enter');
  expect([m.editor.snapshot().editing, hint()]).toEqual([true, null]);
  type(m.field, ',');
  expect(hint()).not.toBeNull();
  expect(m.field.hasAttribute('aria-invalid')).toBe(false);
});

for (const where of ['cell', 'bar'] as const)
  describe(`a refused commit of a formula in the ${where}`, () => {
    const said = (m: Mounted) => m.editor.snapshot().refusal?.code ?? null;
    /** Pick B2:C3 after `=SUM(`, and commit it without its closing bracket. */
    async function refused() {
      const m = await open(where, '=SUM(');
      press(m, 'B2');
      drag(m, 'C3');
      release(m, 'C3');
      if (where === 'cell') key(m.field, 'Enter');
      else expect(m.editor.commitEdit('down').ok).toBe(false);
      expect([draft(m), said(m)]).toEqual(['=SUM(B2:C3', 'unreadable-formula']);
      return m;
    }

    test('a press fills a missing operand after Enter without changing the previous reference', async () => {
      const m = await open(where, '=B2*');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      expect(said(m)).toBe('formula-syntax');
      hover(m, 'C5');
      expect(hovers(m)).toBe(1);
      click(m, 'C5');
      expect([draft(m), said(m), active(m)]).toEqual(['=B2*C5', null, D1]);
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=B2*C5');
    });

    test('a drag fills a missing argument after Enter and keeps the edit open', async () => {
      const m = await open(where, '=SUM(');
      expect(m.editor.commitEdit('down').ok).toBe(false);
      press(m, 'B2');
      drag(m, 'C3');
      release(m, 'C3');
      expect([draft(m), said(m), active(m)]).toEqual(['=SUM(B2:C3', null, D1]);
      type(m.field, ')');
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=SUM(B2:C3)');
    });

    test('a press keeps the picked range and says the reason again', async () => {
      const m = await refused();
      hover(m, 'C5');
      expect(hovers(m)).toBe(0);
      for (const init of [{}, { shiftKey: true }, { pointerType: 'touch' }]) {
        click(m, 'C5', init);
        expect([draft(m), said(m)]).toEqual(['=SUM(B2:C3', 'unreadable-formula']);
        expect([active(m), m.doc.activeElement === m.field]).toEqual([D1, true]);
      }
    });

    test('typed text clears the message, and presses point again', async () => {
      const m = await refused();
      type(m.field, ',');
      expect([draft(m), said(m)]).toEqual(['=SUM(B2:C3,', null]);
      hover(m, 'C5');
      expect(hovers(m)).toBe(1);
      click(m, 'C5');
      expect(draft(m)).toBe('=SUM(B2:C3,C5');
      type(m.field, ')');
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=SUM(B2:C3,C5)');
    });

    test('a moved caret lets a press point, and the message stays until the text changes', async () => {
      const m = await refused();
      m.field.setSelectionRange(5, 10);
      m.field.dispatchEvent(new (win(m.field).KeyboardEvent)('keyup', { key: 'ArrowLeft' }));
      expect([draft(m), said(m)]).toEqual(['=SUM(B2:C3', 'unreadable-formula']);
      click(m, 'C5');
      expect([draft(m), said(m)]).toEqual(['=SUM(C5', null]);
    });
  });

test('text that needs more room does not scroll the sheet during a drag', async () => {
  const m = await open('cell', '=SUM(');
  const most = () => Number.parseFloat(m.input.style.maxWidth);
  Object.defineProperties(m.input, {
    offsetWidth: { get: () => Math.min(most(), m.input.value.length * 80) },
    clientWidth: { get: () => Math.min(most(), m.input.value.length * 80) },
    scrollWidth: { get: () => m.input.value.length * 80 },
  });
  const left = () => at(m, 'F1').clientX;
  const [from, to, start] = [at(m, 'C2'), at(m, 'C5'), left()];
  press(m, 'C2', from);
  drag(m, 'C4');
  expect(m.input.scrollWidth).toBeGreaterThan(most());
  flushEditor(m.editor);
  expect(left()).toBe(start);
  // The text of the last step waits for its paint when the button goes up.
  drag(m, 'C5', to);
  release(m, 'C5', to);
  flushEditor(m.editor);
  expect([draft(m), left()]).toEqual(['=SUM(C2:C5', start]);
  // A typed character asks for the room again.
  type(m.field, ',');
  flushEditor(m.editor);
  expect(left()).toBeLessThan(start);
});

describe('unmatched parentheses in a formula', () => {
  for (const where of ['cell', 'bar'] as const) {
    test(`${where} shows the problem and keeps the draft until correction`, async () => {
      const m = await open(where, '=ROUND(SUM(A2:A4');
      const before = revision(m);
      expect(m.editor.commitEdit().ok).toBe(false);
      expect(m.editor.snapshot().refusal?.formulaCorrection).toBe('close-parentheses');
      expect(draft(m)).toBe('=ROUND(SUM(A2:A4');
      type(m.field, '),2))');
      expect(m.editor.commitEdit().ok).toBe(false);
      expect(m.editor.snapshot().refusal?.formulaCorrection).toBe('extra-parenthesis');
      expect(draft(m)).toBe('=ROUND(SUM(A2:A4),2))');
      expect(revision(m)).toBe(before);
      m.field.setSelectionRange(m.field.value.length - 2, m.field.value.length);
      type(m.field, ')');
      expect(draft(m)).toBe('=ROUND(SUM(A2:A4),2)');
      expect(m.editor.commitEdit().ok).toBe(true);
      expect(content(m, 'D1')).toBe('=ROUND(SUM(A2:A4),2)');
    });
  }
});

describe('a pick with the edited cell out of the window', () => {
  const LONG: FixtureSheet = {
    name: 'Costs',
    headings: true,
    rows: Array.from({ length: 80 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join(''),
  };
  const D60 = { row: 59, col: 3 };
  const scrollTo = (m: Mounted, top: number) => {
    m.scroller.scrollTop = top;
    m.scroller.dispatchEvent(new (win(m.scroller).Event)('scroll'));
    flushEditor(m.editor);
  };
  const unseen = (m: Mounted) => m.input.hasAttribute('data-offscreen');
  /** An edit in D60, scrolled to the top of the sheet, where D60 does not show. */
  async function scrolled(text: string) {
    const m = await mount({ sheets: [LONG] });
    m.editor.select(D60);
    flushEditor(m.editor);
    m.editor.beginEdit('', 'enter');
    type(m.input, text);
    flushEditor(m.editor);
    scrollTo(m, 0);
    expect([unseen(m), m.doc.activeElement === m.input]).toEqual([true, true]);
    return m;
  }

  for (const [name, init, to] of [
    ['Enter', {}, { row: 60, col: 3 }],
    ['Enter', { shiftKey: true }, { row: 58, col: 3 }],
    ['Tab', {}, { row: 59, col: 4 }],
  ] as const)
    test(`${init && 'shiftKey' in init ? 'Shift+' : ''}${name} commits once`, async () => {
      const m = await scrolled('=B1+');
      const before = revision(m)!;
      press(m, 'B2');
      drag(m, 'B4');
      release(m, 'B4');
      flushEditor(m.editor);
      expect([draft(m), unseen(m)]).toEqual(['=B1+B2:B4', true]);
      key(m.input, name, init);
      expect([m.editor.snapshot().editing, active(m)]).toEqual([false, to]);
      expect(revision(m)).toBe(before + 1);
      expect(content(m, 'D60')).toBe('=B1+B2:B4');
      expect(m.editor.undo().ok).toBe(true);
      expect([content(m, 'D60'), m.editor.snapshot().canUndo]).toEqual(['', false]);
    });

  test('a formula that cannot commit shows its cell and its message', async () => {
    const m = await scrolled('=SUM(');
    click(m, 'B2');
    key(m.input, 'Enter');
    expect([draft(m), unseen(m)]).toEqual(['=SUM(B2', false]);
    expect(m.editor.snapshot().refusal?.code).toBe('unreadable-formula');
  });

  test('F4 changes the picked reference at the first press', async () => {
    const m = await scrolled('=');
    click(m, 'B2');
    key(m.input, 'F4');
    expect([draft(m), unseen(m)]).toEqual(['=$B$2', false]);
  });

  test('an edit with no pick, or a moved caret, holds the first key', async () => {
    for (const pick of [false, true]) {
      const m = await scrolled('=B1');
      if (pick) {
        m.input.setSelectionRange(1, 3);
        click(m, 'B2');
        expect(draft(m)).toBe('=B2');
        m.input.setSelectionRange(1, 1);
      }
      const text = draft(m);
      key(m.input, 'Enter');
      expect([draft(m), unseen(m)]).toEqual([text, false]);
      key(m.input, 'Enter');
      expect(m.editor.snapshot().editing).toBe(false);
    }
  });
});

test('two editors of one page keep their drafts apart', async () => {
  const a = await open('bar', '=SUM(');
  const b = await mount({ doc: a.doc });
  click(b, 'C3');
  expect(active(b)).toEqual({ row: 2, col: 2 });
  expect([draft(a), draft(b)]).toEqual(['=SUM(', null]);
  a.bar.focus();
  hover(b, 'C2');
  expect([hovers(a), hovers(b), outlines(b)]).toEqual([0, 0, 0]);
  click(a, 'B2');
  expect(draft(a)).toBe('=SUM(B2');
});

describe('a misspelled function and a semicolon in a formula', () => {
  const EXITS = {
    'a commit': (m: Mounted) => m.editor.commitEdit('down'),
    'a save': (m: Mounted) => m.editor.save(),
  };
  for (const where of ['cell', 'bar'] as const)
    for (const [exit, leave] of Object.entries(EXITS))
      test(`${where}: ${exit} explains each one and changes nothing`, async () => {
        for (const [text, advice, right] of [
          ['=SUMM(B1:B2)', { suggestedFunction: 'SUM' }, '=SUM(B1:B2)'],
          ['=SUM(B1;B2)', { formulaCorrection: 'comma-separator' }, '=SUM(B1,B2)'],
        ] as const) {
          const m = await open(where, text);
          const before = revision(m);
          await leave(m);
          expect(m.editor.snapshot().refusal).toMatchObject(advice);
          expect([draft(m), revision(m)]).toEqual([text, before]);
          m.field.setSelectionRange(0, text.length);
          type(m.field, right);
          expect(m.editor.commitEdit().ok).toBe(true);
          expect([content(m, 'D1'), m.editor.snapshot().refusal]).toEqual([right, null]);
        }
      });

  test('a name without a call and a value from code keep their results', async () => {
    const m = await open('cell', '=SUMM');
    expect(m.editor.commitEdit().ok).toBe(true);
    expect(content(m, 'D1')).toBe('=SUMM');
    const typed = m.editor.enterValue('=SUMM(B1)');
    expect(typed.ok ? null : typed.refusal.suggestedFunction).toBeUndefined();
    expect(content(m, 'D1')).toBe('=SUMM');
  });
});
