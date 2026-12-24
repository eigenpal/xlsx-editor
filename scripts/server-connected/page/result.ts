import type { ConnectedCellResults } from '../../../packages/core/src/editor/connected-editor';
import type {
  CalculationReason,
  CalculationState,
  ConnectionStatus,
  ViewRefusalCode,
} from '../../../packages/core/src/editor/connection/types';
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
  results: ConnectedCellResults | null,
  refused: ViewRefusalCode | null = null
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
  // No page follows a refused view. A run that waits or gave no result keeps its own state.
  if (
    refused &&
    (calculation === 'current' ? !results?.current : calculation === 'stored' && !results)
  )
    return hidden('Unavailable');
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

/** What a user can do about a work limit, or null for another reason. */
export function limitText(calculation: CalculationState, reason: CalculationReason | null) {
  if (reason !== 'limits') return null;
  return calculation === 'current'
    ? 'Some formulas need too much work. Calculate again. If results are still missing, use smaller ranges. A saved copy can contain old results.'
    : 'Calculation reached a server limit. Try again, or use smaller ranges.';
}

export function label(text: string) {
  return text.charAt(0).toUpperCase() + text.slice(1).replaceAll('-', ' ');
}

/** Why the server sends no results for the requested range, and a next step that can help. */
function refusalText(code: ViewRefusalCode, calculation: CalculationState) {
  switch (code) {
    // The range follows the viewport, so the user cannot select a smaller one.
    case 'too-large':
      return 'The requested range is too large to show results.';
    case 'forbidden':
      return 'You do not have access to results for the requested range.';
    case 'unknown-sheet':
      return 'The server cannot find the worksheet of the requested range.';
    case 'closed':
      return 'The server stopped sending results for the requested range.';
    // The session requests this range again after the next run. Calculate is off during a run.
    case 'unavailable':
      return calculation === 'queued' || calculation === 'calculating'
        ? 'Results for the requested range are unavailable.'
        : 'Results for the requested range are unavailable. Calculate again to request them.';
  }
}

/** The message that comes before the state of the total, or null. */
export function priorityNotice(
  pending: number,
  status: Pick<ConnectionStatus, 'calculation' | 'calculationReason' | 'viewRefusal'>,
  incomplete: boolean
) {
  // An edit that waits disables Calculate, so its message comes before the advice to calculate.
  if (pending) return 'Waiting for confirmation…';
  const textConversion =
    status.calculation === 'current' && status.calculationReason === 'text-conversion'
      ? 'Check the inputs. A saved copy can contain old results.'
      : null;
  // A refused view sends no results, so another calculation alone might not show them.
  // The session clears the refusal when it requests a view again.
  if (status.viewRefusal) {
    const text = refusalText(status.viewRefusal, status.calculation);
    if (textConversion) return text + ' A text conversion failed. ' + textConversion;
    // The user can still save a partial run. Its usual advice to calculate again is left out,
    // because a new run shows results only for the refusal that already says so.
    return status.calculation === 'current' && status.calculationReason === 'limits'
      ? `${text} Some formulas need too much work. A saved copy can contain old results.`
      : text;
  }
  return (
    textConversion ??
    limitText(status.calculation, status.calculationReason) ??
    (incomplete ? 'Calculation is incomplete. A saved copy can contain old results.' : null)
  );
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
