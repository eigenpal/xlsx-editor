// The texts of the two notices about new rows of a filtered list (`filter-row-notices.ts`).

import type { NumberLocale } from '../cascade/index.ts';
import { qualifyFormula, sheetPrefixText } from '../store/index.ts';
import { displayName, noRecordText, refusalText, type EditorTranslate } from './cell-input.ts';
import { omitsRow } from './insert-formulas.ts';
import type { CellFormulas, InsertSteps, RowsBelowFilter, RowTotals } from './filter-row-model.ts';

/**
 * The formula that counts the new amount, for a cell of any sheet that links to one of `cells`, or
 * undefined when the text cannot show one. A reference with no sheet gets the sheet of `cells`.
 */
function linkedFormula(cells: readonly string[], opening: string): string | undefined {
  const sheets = new Set(cells.map((c) => c.slice(0, c.lastIndexOf('!'))));
  const read = qualifyFormula(opening.slice(1), sheetPrefixText([...sheets].slice(0, 1)));
  if (!read.ok) return undefined;
  const text = `=${read.text}`;
  return (sheets.size === 1 || text === opening) && displayName(text) === text ? text : undefined;
}

/** The most cells or rows that a text names one by one. */
const NAMED = 3;

/** The first cells of a list by name, and the number of the others. */
function cellNames(cells: readonly string[], t: EditorTranslate): string {
  const first = cells.slice(0, NAMED).map(displayName).join(', ');
  const count = cells.length - NAMED;
  return count > 0 ? t('status.insertSteps.more', { cells: first, count }) : first;
}

/** What to enter in each empty cell, when one question does not fit all of them. */
function formulasText(
  cells: readonly string[],
  formulas: readonly CellFormulas[],
  { row, sheet }: { readonly row: number; readonly sheet: string },
  t: EditorTranslate
): readonly string[] {
  const byCell = new Map(formulas.filter(isWhole).map((f) => [f.cell, f]));
  // The next cells come into the text when the first ones are filled.
  const known = cells.slice(0, NAMED).flatMap((name) => byCell.get(name) ?? []);
  const texts = known.map(({ closing, opening, moved = '', conditional, ...f }) => {
    const cell = displayName(f.cell);
    if (opening === undefined) {
      const host = f.cell.slice(0, f.cell.lastIndexOf('!'));
      const omits = omitsRow(moved.slice(1), host, sheet, row - 1);
      return t(`status.insertSteps.${omits ? 'fillOmits' : 'fillMoved'}`, { cell, moved, row });
    }
    if (closing !== undefined)
      return t(`status.insertSteps.${f.group ? 'fillGroup' : 'fillChoice'}`, {
        cell,
        opening,
        closing,
        row,
      });
    return t(`status.insertSteps.${conditional ? 'fillIf' : 'fillCounted'}`, {
      cell,
      opening,
      row,
    });
  });
  const words = cells.filter((name, k) => k >= NAMED || !byCell.has(name));
  if (words.length > 0)
    texts.push(
      t('status.insertSteps.fillWords', {
        row,
        sheet: displayName(sheet),
        cells: cellNames(words, t),
      })
    );
  const choices = known.filter((f) => f.closing !== undefined);
  if (choices.some((f) => f.conditional))
    texts.push(t('status.insertSteps.fillCondition', { row }));
  const isGroup = choices.length > 0 && choices.every((f) => f.group);
  if (isGroup && choices.length > 1) texts.push(t('status.insertSteps.fillGroupOnce', { row }));
  else if (!isGroup && choices.length > 0 && cells.length > 1)
    texts.push(t('status.insertSteps.fillOnce', { row }));
  for (const balance of new Set(known.flatMap((f) => f.balance ?? [])))
    texts.push(t('status.insertSteps.fillBalance', { balance: displayName(balance) }));
  return choices.length > 0 && !isGroup ? [...texts, t('status.insertSteps.fillLinks')] : texts;
}

/** Whether a notice can show each formula as it is. A text that it must cut is no formula to enter. */
const isWhole = ({ closing = '', opening = '', moved = '' }: Partial<CellFormulas>) =>
  [closing, opening, moved].every((text) => displayName(text) === text);

/** The column letters of a cell name such as `Bank!D2`. */
const columnOf = (cell: string) => /([A-Z]+)\d+$/.exec(cell)?.[1] ?? '';

/** The text for cells that add a column of totals (`InsertSteps.totals`). */
function totalsText(
  { step, row, cells, formulas, cellFormulas }: InsertSteps,
  totals: RowTotals,
  t: EditorTranslate
): readonly string[] {
  const { state, formula } = totals;
  const own = displayName(totals.own);
  const list = cellNames(totals.cells, t);
  const named = cellNames(cells, t);
  const count = cells.length;
  const at = { row, cells: named, count, own, column: columnOf(totals.own) };
  const { opening, closing } = formulas ?? cellFormulas?.[0] ?? {};
  const known = isWhole({ opening, closing });
  const isFill = step === 'fill';
  if (state === 'input')
    return [t(`status.insertSteps.${isFill ? 'input' : 'checkInput'}`, { ...at, inputs: list })];
  if (state === 'missing' && formula === undefined && opening !== undefined)
    return [t('status.insertSteps.checkChange', { ...at, opening })];
  if (state === 'missing') {
    const enter = { ...at, formula: formula ?? '' };
    if (!isFill) return [t('status.insertSteps.checkMissing', enter)];
    const texts = [t('status.insertSteps.missing', enter)];
    if (closing !== undefined && known)
      texts.push(t('status.insertSteps.missingOut', { ...at, closing }));
    return texts;
  }
  if (state === 'twice') {
    const key = totals.cells.length === 1 ? 'twiceOne' : 'twice';
    const texts = [t(`status.insertSteps.${key}`, { ...at, totals: list })];
    if (totals.cells.length > 1 && totals.cells.includes(totals.own))
      texts.push(t('status.insertSteps.clearOwn', { own }));
    for (const f of (cellFormulas ?? []).slice(0, NAMED))
      if (f.closing !== undefined && isWhole(f)) {
        const enter = { cell: displayName(f.cell), closing: f.closing };
        texts.push(t('status.insertSteps.leaveOut', enter));
      }
    return texts;
  }
  const texts: string[] = [];
  if (opening === undefined && closing !== undefined && known)
    texts.push(t('status.insertSteps.already', { ...at, closing, totals: list }));
  if (opening !== undefined && known) {
    const enter = { ...at, opening, totals: list };
    if (state === 'once') texts.push(t('status.insertSteps.once', enter));
    else texts.push(t('status.insertSteps.fillMoved', { row, cell: named, moved: opening }));
    if (state === 'once' && closing !== undefined)
      texts.push(t('status.insertSteps.onceOut', { row, closing }));
  }
  if (state === 'unclear') texts.push(t('status.insertSteps.unclear', at));
  return texts;
}

/**
 * The full and the brief text of the steps, or null when the refusal, which shows now (`refused`),
 * says it all.
 */
export function insertStepsText(
  steps: InsertSteps,
  t: EditorTranslate,
  locale: NumberLocale,
  refused: boolean
): { readonly text: string; readonly brief: string } | null {
  const { step, sheet, row, cells, later, refusal, formulas, cellFormulas, restore } = steps;
  const place = { sheet: displayName(sheet), row };
  // x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) can lose its x:f (CT_CellFormula,
  // 18.3.1.40). Only the editor keeps the steps to put it back (filter-row-open.test.ts).
  // Put the warning first so that it survives the cut at the edge of the status strip.
  const finish = t('status.insertSteps.fillShort');
  const temporary = t('status.insertSteps.unsaved');
  const pending = (texts: readonly string[], blank = true) => ({
    text: [finish, ...(blank ? [t('status.insertSteps.blank')] : []), ...texts, temporary].join(
      ' '
    ),
    brief: finish,
  });
  if (step === 'change') {
    const texts = refused || !refusal ? [] : [refusalText(refusal, t, locale)];
    if (restore)
      return pending([...texts, t('status.insertSteps.restore', { cells: cellNames(restore, t) })]);
    // No row goes in while the user cannot change what refuses it.
    if (!refused && !refusal?.unchangeable) texts.push(t('status.insertSteps.place', place));
    return texts.length > 0
      ? { text: texts.join(' '), brief: t('status.insertSteps.short') }
      : null;
  }
  if (step === 'insert') {
    const next = t('status.insertSteps.insert', place);
    if (cells.length === 0) return { text: next, brief: t('status.insertSteps.short') };
    return pending([
      next,
      t('status.insertSteps.insertCells', { ...place, cells: cellNames(cells, t) }),
    ]);
  }
  const start = [t(`status.insertSteps.${steps.changed ? 'changed' : 'inPlace'}`, place)];
  const named = cellNames(cells, t);
  if (step === 'check') {
    const review = () => [
      t('status.insertSteps.review', { cells: named, count: cells.length, row }),
    ];
    // No blank remains. A total can be wrong or still need a check.
    const totals = steps.totals ? totalsText(steps, steps.totals, t) : review();
    const brief = steps.changed
      ? t('status.insertSteps.changedShort', { row })
      : t(steps.totals ? 'status.insertSteps.checkShort' : 'status.insertSteps.reviewShort');
    return { text: [...start, ...totals, finish, temporary].join(' '), brief };
  }
  // Restoring the old row numbers can leave a formula to fix even after all blanks are gone.
  const said = (texts: readonly string[]) =>
    pending(texts, cells.length > (steps.old?.length ?? 0));
  const next = later?.length ? [t('status.insertSteps.later', { cells: cellNames(later, t) })] : [];
  if (steps.old?.length)
    start.push(
      t('status.insertSteps.old', { cells: cellNames(steps.old, t), count: steps.old.length })
    );
  if (steps.totals) return said([...start, ...totalsText(steps, steps.totals, t), ...next]);
  const linked = formulas && linkedFormula(cells, formulas.opening);
  if (formulas && linked !== undefined) {
    const { balance } = formulas;
    const enter = t('status.insertSteps.fillFormulas', {
      cells: named,
      count: cells.length,
      closing: displayName(formulas.closing),
      opening: displayName(formulas.opening),
    });
    const texts = [...start, enter, t('status.insertSteps.fillLinked', { linked })];
    if (balance !== undefined)
      texts.push(t('status.insertSteps.fillBalance', { balance: displayName(balance) }));
    return said([...texts, ...next]);
  }
  const own = cellFormulas ?? (formulas && cells.map((cell) => ({ cell, ...formulas })));
  if (own)
    return said([
      ...start,
      t('status.insertSteps.fillEach'),
      ...formulasText(cells, own, { row, sheet }, t),
      ...next,
    ]);
  const words = t('status.insertSteps.fillCells', { ...place, cells: named });
  return said([...start, words, ...next]);
}

/** The full and the brief text of the notice for rows below a filter. */
export function rowsBelowFilterText(
  { first, last, range, more, unclear = [], refusal, lastHidden, insertAbove }: RowsBelowFilter,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  // View mode has no step, so the notice only says what is outside the filter.
  const own = refusal?.code === 'view-mode' ? 'View' : refusal ? 'Kept' : '';
  const guide = own || (insertAbove !== undefined ? 'Merged' : lastHidden ? 'Hidden' : '');
  const key = `${first === last ? 'one' : 'many'}${guide}`;
  const texts = [
    t(`status.rowsBelowFilter.${key}`, {
      first,
      last,
      range,
      record: first - 1,
      ...(insertAbove !== undefined && { above: insertAbove }),
    }),
  ];
  if (refusal && own === 'Kept') texts.push(noRecordText(refusal, t));
  if (unclear.length > 0) {
    const named = unclear.slice(0, NAMED).join(', ');
    const count = unclear.length - NAMED;
    const rows = count > 0 ? t('status.rowsBelowFilter.moreRows', { rows: named, count }) : named;
    const some = unclear.length === 1 ? 'unclear' : 'unclearMany';
    texts.push(t(`status.rowsBelowFilter.${some}${own}`, { rows }));
  }
  if (more) texts.push(t('status.rowsBelowFilter.more', { last }));
  return { text: texts.join(' '), brief: t('status.rowsBelowFilter.short') };
}
