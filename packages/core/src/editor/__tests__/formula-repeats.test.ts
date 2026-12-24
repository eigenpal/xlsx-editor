// The references of a draft that one change writes together (`formula-repeats.ts`): which ones are
// the same as the selected one, and what a pick or F4 writes at each. A draft marks its selection
// with two `|`. The result marks each written reference.

import { describe, expect, test } from 'bun:test';
import type { GridRange } from '../../contracts/index.ts';
import { MAX_FORMULA_LENGTH } from '../../store/index.ts';
import type { Draft } from '../formula-draft-history.ts';
import { MAX_REPEATS, pointDraft, repeatsOf, toggleDraft } from '../formula-repeats.ts';

const C3: GridRange = { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } };
const C3D5: GridRange = { start: { row: 2, col: 2 }, end: { row: 4, col: 3 } };

function marked(draft: string): Draft {
  const [a, b, c] = draft.split('|');
  if (c === undefined) throw new Error('no selection');
  return { text: a! + b + c, start: a!.length, end: a!.length + b!.length };
}

/** `draft` with `|` around its own reference and each other one. */
function show(draft: Draft | null): string | null {
  if (!draft) return null;
  const spans = [draft, ...(draft.also ?? [])].sort((a, b) => b.start - a.start);
  return spans.reduce(
    (text, { start, end }) =>
      `${text.slice(0, start)}|${text.slice(start, end)}|${text.slice(end)}`,
    draft.text
  );
}

/** `draft` with the repeated references of its selection, or the reason that there are none. */
function chosen(draft: string): Draft | string {
  const base = marked(draft);
  const also = repeatsOf(base);
  return typeof also === 'string' ? also : { ...base, also };
}
function found(draft: string): string | null {
  const to = chosen(draft);
  return typeof to === 'string' ? to : show(to);
}
function pick(draft: string, range = C3, sheet = 'Data', home = 'Data'): string | null {
  const base = chosen(draft);
  if (typeof base === 'string') throw new Error(base);
  return show(pointDraft(base, range, sheet, undefined, home));
}
function toggle(draft: string): string | null {
  const base = chosen(draft);
  if (typeof base === 'string') throw new Error(base);
  return show(toggleDraft(base));
}

describe('repeatsOf', () => {
  test.each([
    ['=|A1|+A1*A1', '=|A1|+|A1|*|A1|'],
    // The selection can be any one of them, in any letter case.
    ['=A1+a1*|A1|', '=|A1|+|a1|*|A1|'],
    ['=SUM(|B2:C6|)/COUNT(B2:C6)', '=SUM(|B2:C6|)/COUNT(|B2:C6|)'],
    ['=SUM(|B:B|)+MAX(B:B)-SUM(2:2)', '=SUM(|B:B|)+MAX(|B:B|)-SUM(2:2)'],
    // One sheet, with and without the quotes that its name does not need (18.17.2.3).
    ["=|Other!A1|+'Other'!A1+other!A1", "=|Other!A1|+|'Other'!A1|+|other!A1|"],
    ["=|'It''s here'!A1|*'it''s here'!A1", "=|'It''s here'!A1|*|'it''s here'!A1|"],
  ])('%s: finds %s', (draft, all) => expect(found(draft)).toBe(all));

  test.each([
    ['another anchor', '=|A1|+$A1+A$1+$A$1'],
    ['a longer row, a longer column', '=|A1|+A10+AA1'],
    ['a range, and a corner of a range', '=|A1|+A1:B2+B2:A1'],
    ['a corner beside a spaced colon', '=|A1|+SUM(A1 : B2)+SUM(B2 : A1)'],
    ['the other order of the corners', '=SUM(|A1:B2|)+SUM(B2:A1)'],
    ['another sheet', '=|A1|+Other!A1'],
    ['the own sheet, by name', '=|A1|+Data!A1'],
    ['another workbook', '=|Other!A1|+[1]Other!A1'],
    ['a text constant', '=|A1|&"A1"&"say ""A1"""'],
    ['a function name', '=|LOG10|+LOG10(5)'],
    ['a defined name', '=|A1|+A1_total+My.A1'],
    ['a text constant and a quoted sheet name', `=|A1|&"A1"+'A1'!B2`],
  ])('does not match %s', (_name, draft) => expect(found(draft)).toBe('none'));

  test.each([
    ['a part of a reference', '=|A|1+A1'],
    ['a corner of a range', '=|A1|:B2+A1:B2'],
    ['a corner beside a spaced colon', '=SUM(|A1| : B2)+A1'],
    ['more than a reference', '=|A1+|A1'],
    ['a caret', '=A1||+A1'],
    ['a text constant', '="|A1|"&A1'],
    ['a number', '=|12|+12'],
    ['a function name', '=|SUM|(A1)+SUM(A1)'],
    ['a defined name', '=|Total|+Total'],
    ['a value', '|A1| A1'],
  ])('needs one whole reference, not %s', (_name, draft) => expect(found(draft)).toBe('choose'));

  test('takes the most that the grid outlines, and never a part of more', () => {
    const many = (count: number) => `=|A1|${'+A1'.repeat(count - 1)}`;
    expect((chosen(many(MAX_REPEATS)) as Draft).also).toHaveLength(MAX_REPEATS - 1);
    expect(chosen(many(MAX_REPEATS + 1))).toBe('many');
  });
});

describe('pointDraft', () => {
  test('writes one reference at each of them, and nothing else', () => {
    expect(pick('=|A1|+A10*A1&"A1"')).toBe('=|C3|+A10*|C3|&"A1"');
    expect(pick('=A1+|A1|+$A$1', C3D5)).toBe('=|C3:D5|+|C3:D5|+$A$1');
    expect(pick('=SUM(|B2:C6|)/COUNT(B2:C6)')).toBe('=SUM(|C3|)/COUNT(|C3|)');
  });

  test('spans the reference that the user selected', () => {
    const next = pointDraft(chosen('=A1+|A1|') as Draft, C3D5, 'Data', undefined, 'Data')!;
    expect(next.text.slice(0, next.start)).toBe('=C3:D5+');
  });

  test('without other ones, changes the selected reference alone', () => {
    const next = pointDraft(marked('=|A1|+A1'), C3, 'Data', undefined, 'Data');
    expect(show(next)).toBe('=|C3|+A1');
  });

  test('keeps the markers, as one pick does', () => {
    expect(pick('=|$A1|*$A1')).toBe('=|$C3|*|$C3|');
  });

  test('keeps the spelling of each prefix on the same sheet', () => {
    expect(pick("=|Other!A1|+'Other'!A1", C3, 'Other')).toBe("=|Other!C3|+|'Other'!C3|");
  });

  test('names another sheet at each of them, with quotes where its name needs them', () => {
    expect(pick('=|A1|+A1', C3, "It's here")).toBe("=|'It''s here'!C3|+|'It''s here'!C3|");
  });

  test('refuses the whole change when the formula gets too long', () => {
    const one = pick('=|A1|+A1', C3, "It's here")!.replaceAll('|', '').length;
    const pad = (extra: number) =>
      `=|A1|+A1&"${'x'.repeat(MAX_FORMULA_LENGTH - one - '&""'.length + extra)}"`;
    // The limit counts the text after the equals sign.
    expect(pick(pad(1), C3, "It's here")).not.toBeNull();
    expect(pick(pad(2), C3, "It's here")).toBeNull();
  });
});

test('toggleDraft gives each of them the next markers', () => {
  expect(toggle('=|A1|+A1+$A$1')).toBe('=|$A$1|+|$A$1|+$A$1');
  expect(toggle("=|Other!$A$1|*'Other'!$A$1")).toBe("=|Other!A$1|*|'Other'!A$1|");
  expect(show(toggleDraft(marked('=|A1|+A1')))).toBe('=|$A$1|+A1');
});
