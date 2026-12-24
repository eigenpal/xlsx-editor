// A range in a call becomes part of x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40)
// only on commit. These tests specify Escape in a draft. The format has no key bindings.
import { afterEach, describe, expect, test } from 'bun:test';
import {
  caret,
  click,
  content,
  destroyEditors,
  draft,
  drag,
  key,
  open,
  press,
  release,
  revision,
  type,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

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

for (const where of ['cell', 'bar'] as const)
  for (const typing of [true, false])
    describe('a released range in the ' + where + ', insert command ' + typing, () => {
      test('Escape removes one range from an open call, preserves the previous argument and allows redo', async () => {
        const m = await open(where, '=SUM(B2,', { typing });
        const before = revision(m);
        press(m, 'C2');
        drag(m, 'C6');
        release(m, 'C6');
        expect(draft(m)).toBe('=SUM(B2,C2:C6');
        expect(key(m.field, 'Escape').defaultPrevented).toBe(true);
        expect([draft(m), ...caret(m.field)]).toEqual(['=SUM(B2,', 8, 8]);
        key(m.field, 'Escape', { repeat: true });
        expect([m.editor.snapshot().editing, content(m, 'D1'), revision(m)]).toEqual([
          true,
          '',
          before,
        ]);
        key(m.field, 'y', { ctrlKey: true });
        expect(draft(m)).toBe('=SUM(B2,C2:C6');
        type(m.field, ')');
        expect(m.editor.commitEdit('down').ok).toBe(true);
        expect(content(m, 'D1')).toBe('=SUM(B2,C2:C6)');
      });

      test('after a refused call, Escape retracts the range and the next press cancels', async () => {
        const m = await open(where, '=SUM(', { typing });
        const before = revision(m);
        expect(m.editor.commitEdit('down').ok).toBe(false);
        expect(m.editor.snapshot().refusal?.code).toBe('unreadable-formula');
        press(m, 'C2');
        drag(m, 'C6');
        release(m, 'C6');
        expect(draft(m)).toBe('=SUM(C2:C6');
        key(m.field, 'Escape');
        expect(draft(m)).toBe('=SUM(');
        key(m.field, 'Escape', { repeat: true });
        expect(m.editor.snapshot().editing).toBe(true);
        const cancel = key(m.field, 'Escape');
        if (where === 'bar') {
          // The adapter cancels when the draft does not take the key.
          expect(cancel.defaultPrevented).toBe(false);
          m.editor.cancelEdit();
        }
        expect([m.editor.snapshot().editing, content(m, 'D1'), revision(m)]).toEqual([
          false,
          '',
          before,
        ]);
      });

      test('the user can pick again after Escape', async () => {
        const m = await open(where, '=SUM(', { typing });
        press(m, 'C2');
        drag(m, 'C6');
        release(m, 'C6');
        key(m.field, 'Escape');
        click(m, 'C4');
        expect(draft(m)).toBe('=SUM(C4');
        if (where === 'cell') {
          key(m.field, 'Escape');
          expect(m.editor.snapshot().editing).toBe(false);
        }
      });
    });

for (const [label, body, after] of [
  ['a complete expression', '=', ''],
  ['a closing parenthesis typed after the drag', '=SUM(', ')'],
  ['a later argument', '=SUM(', ',B1'],
] as const)
  test('Escape still cancels the cell edit with ' + label, async () => {
    const m = await open('cell', body);
    const before = revision(m);
    press(m, 'C2');
    drag(m, 'C6');
    release(m, 'C6');
    expect(draft(m)).toBe(body + 'C2:C6');
    type(m.field, after);
    if (after === ',B1') {
      // A later argument has its own hint. Dismissing it never takes back the range.
      const hint = () => m.doc.querySelector('.xlsx-formula-menu[data-hint]');
      expect(hint()).not.toBeNull();
      key(m.field, 'Escape');
      expect([hint(), draft(m), revision(m)]).toEqual([null, '=SUM(C2:C6,B1', before]);
    }
    key(m.field, 'Escape');
    expect([m.editor.snapshot().editing, content(m, 'D1'), revision(m)]).toEqual([
      false,
      '',
      before,
    ]);
  });
