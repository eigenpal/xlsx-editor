import type { ConnectedCellResults } from '../../../packages/core/src/editor/connected-editor';
import type { CalculationState } from '../../../packages/core/src/editor/connection/types';
import type { CopyCalculation } from '../transport/protocol';

// The number format of the total applies here, as in the grid (CT_NumFmt,
// 18.8.30 and 18.8.31). Call this only for a result that can be shown.
export function totalText(
  results: ConnectedCellResults,
  cell: NonNullable<ReturnType<ConnectedCellResults['cell']>>
) {
  return results.text?.('Items', cell) ?? cell.text;
}

// A settled run may leave an unresolved formula and all its dependents
// without a value. The generation alone does not prove a cell's result.
// A prior x:v (ECMA-376 Part 1, 18.3.1.96, ST_Xstring) can still exist.
export function showTotal(
  online: boolean,
  pending: number,
  calculation: CalculationState,
  results: ConnectedCellResults | null
) {
  const hidden = (tag: string) => ({ tag, text: '—', incomplete: false });
  if (!online) return hidden('Unavailable');
  if (pending) return hidden('Pending');
  if (results && (results.current || (results.state === 'stored' && calculation === 'stored'))) {
    const { range } = results;
    if (
      results.sheet !== 'Items' ||
      range.left > 3 ||
      range.right < 3 ||
      range.top > 3 ||
      range.bottom < 3
    )
      return hidden('Outside view');
  }
  const cell = results?.cell('Items', 3, 3);
  if (calculation === 'stored' && results?.state === 'stored' && cell?.state === 'stored')
    return { tag: 'Stored', text: totalText(results, cell), incomplete: false };
  if (calculation !== 'current')
    return hidden(
      calculation === 'stored' && cell?.state === 'stale'
        ? 'Stale'
        : calculation.charAt(0).toUpperCase() + calculation.slice(1)
    );
  if (!results?.current) return hidden('Updating');
  return settledTotal(results, cell, 'view');
}

export function settledTotal(
  results: ConnectedCellResults,
  cell: ReturnType<ConnectedCellResults['cell']>,
  source: 'view' | 'watch'
) {
  // A user can also replace the total formula with a literal or clear it.
  // Distinguish that case from a stale or missing result on a partial run.
  if (
    (results.input?.('Items', 3, 3, source) ?? (source === 'view' && results.complete)) &&
    (!cell || cell.state === 'stored')
  )
    return {
      tag: cell ? 'Entered' : 'Empty',
      text: cell ? totalText(results, cell) : '—',
      incomplete: results.unresolved,
    };
  if (cell?.state === 'current')
    return {
      tag: cell.valueKind === 'error' ? 'Error' : 'Current',
      text: totalText(results, cell),
      incomplete: results.unresolved,
    };
  return { tag: 'Incomplete', text: '—', incomplete: true };
}

// A fixed value or a blank in D4 has no formula to update. Leave the recovery message on its own.
// While results are stale, the previous x:v cannot tell us whether D4 still has an x:f
// (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). Wait for confirmation before suggesting B2.
export function quantityGuide(
  online: boolean,
  unconfirmed: number,
  answer: ReturnType<typeof showTotal>
) {
  if (!online || unconfirmed || answer.incomplete) return '';
  switch (answer.tag) {
    case 'Stored':
      return 'Change B2 from 2 to 4 and press Enter. Then select Calculate to update the total in D4.';
    case 'Current':
      return 'Edit the quantity in B2 and press Enter. Select Calculate to update the total in D4.';
    default:
      return '';
  }
}

export function savedCopy(calculation: CopyCalculation) {
  if (calculation === 'incomplete')
    return {
      name: 'Items-incomplete.xlsx',
      message: 'Saved Items-incomplete.xlsx. Some results are missing or out of date.',
    };
  return {
    name: 'Items.xlsx',
    message:
      calculation === 'unchanged'
        ? 'Saved Items.xlsx with the original values.'
        : 'Saved Items.xlsx.',
  };
}
