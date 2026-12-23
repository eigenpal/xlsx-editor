// Read the writer's proven scalar. A change of type is legal, e.g. an
// expression can now return the text "1" where x:v held a number. The
// previous x:c/@t never supplies a new result's type (ECMA-376 Part 1,
// 18.3.1.4, CT_Cell, and 18.18.11, ST_CellType).
import { cellKey, child, sheetIndex, type XmlPart } from '../store/index.ts';
import { NS } from '../store/package/namespaces.ts';
import type { Element } from '../store/package/tree.ts';
import type { CellValue } from '../cascade/index.ts';
import type { FormulaResultReader } from '../layout/formula-result.ts';
import { arrayFormulaIn, xmlPartOf } from '../store/index.ts';
import type { EditTarget, EditRoute } from './editing-host.ts';
import type { ConnectionCell } from './connection/types.ts';

/** The typed value of a proven cell. Without a type tag, the text itself. */
export function scalar(cell: ConnectionCell): CellValue {
  switch (cell.valueKind) {
    case 'number':
      return { kind: 'number', value: Number(cell.text) };
    case 'boolean':
      return { kind: 'boolean', value: cell.text === 'TRUE' };
    case 'date':
      return { kind: 'date', iso: cell.text };
    case 'error':
      return { kind: 'error', code: cell.text };
    case 'none':
      return { kind: 'empty' };
    default:
      return { kind: 'string', text: cell.text };
  }
}

// The index counts direct x:f children of indexed x:c elements (CT_Cell,
// ECMA-376 Part 1, 18.3.1.4 and 18.3.1.40). The stale notice also covers
// cells in compatibility branches (Part 3, 7.3 and 7.5). Verify equality
// before clearing the notice. This only runs when a bounded view covers
// the whole index of formulas, never for a paint. Stop after a fixed
// number of children and keep the notice if no proof fits.
const MAX_COVERAGE_NODES = 65_536;
export function coversFormulas(part: XmlPart, cells: ReadonlyMap<string, ConnectionCell>): boolean {
  const indexed = sheetIndex(part);
  if (indexed.formulas > cells.size || indexed.problems.length > 0) return false;
  let proven = 0;
  for (const c of cells.values()) {
    if (c.state === 'current' && child(indexed.cells.get(cellKey(c.row, c.col))?.el, 'x:f'))
      proven++;
  }
  if (proven !== indexed.formulas) return false;
  let left = MAX_COVERAGE_NODES;
  const stack: { el: Element; at: number }[] = [{ el: part.root, at: 0 }];
  while (stack.length) {
    const frame = stack[stack.length - 1]!;
    if (frame.at === frame.el.children.length) {
      stack.pop();
      continue;
    }
    if (!left--) return false;
    const node = frame.el.children[frame.at++]!;
    if (node.type !== 'element') continue;
    if (node.ns === NS.x && node.local === 'f' && --proven < 0) return false;
    if (node.children.length) stack.push({ el: node, at: 0 });
  }
  return proven === 0;
}

/** A single input is independent of the completeness of other pages.
 * A missing result is not proof of an empty cell. Refuse uncertain
 * positions and any possible formula owner (18.3.1.40, CT_CellFormula). */
export function confirmedInput(part: XmlPart | undefined, row: number, col: number): boolean {
  if (!part || !Number.isInteger(row) || !Number.isInteger(col)) return false;
  const index = sheetIndex(part);
  if (index.problems.length || arrayFormulaIn(part, row, col, row, col)) return false;
  const cell = index.cells.get(cellKey(row, col))?.el;
  return !cell?.children.some((n) => n.type === 'element' && (n.ns !== NS.x || n.local === 'f'));
}

/**
 * Why a reader withholds a result:
 *
 * - `stale`: the result can be out of date.
 * - `notLoaded`: the editor did not get the result. A view holds a bounded range of one sheet.
 * - `incomplete`: the view covers the cell, and the host has no result for it.
 */
export type ResultGap = 'stale' | 'notLoaded' | 'incomplete';

/** A reader that can tell why it gives null for a cell. */
export type ConnectedReader = FormulaResultReader & {
  readonly gap?: (row: number, col: number) => ResultGap;
};

/** Why there is no current view of the sheet `name`. The same for each of its cells. */
function missingView(
  route: EditRoute,
  result: ReturnType<EditRoute['results']>,
  name: string,
  pending: boolean
): ResultGap {
  if (pending) return 'stale';
  switch (route.notice?.(name, true)) {
    case 'receiving':
    case 'unconfirmed':
      return 'notLoaded';
    case 'incomplete':
      return 'incomplete';
    default:
      return result?.current && result.sheet !== name ? 'notLoaded' : 'stale';
  }
}

/** Pin one view for a paint or an announcement. No formula evaluation. */
export function connectedValues(
  route: EditRoute | null | undefined,
  source: Pick<EditTarget, 'pkg'> | null | undefined,
  entry: EditTarget['entry'] | undefined
): ConnectedReader | undefined {
  if (!route || !entry || !source) return undefined;
  const pending = route.waiting();
  const result = pending ? null : route.results();
  if (!pending && (result ? result.state === 'stored' : route.useStoredValues())) return undefined;
  const { name } = entry;
  const view = result?.current && result.sheet === name ? result : null;
  const part = xmlPartOf(source.pkg, entry.partName);
  const read = (row: number, col: number, formula: boolean) => {
    const cell = view?.cell(name, row, col);
    if (cell?.state === 'current') return scalar(cell);
    // A data table or array output has no x:f of its own. Its owner's
    // ref covers the output even while another view is pending.
    // ECMA-376 Part 1, 18.3.1.40, CT_CellFormula.
    if (formula || cell?.state === 'stale' || (part && arrayFormulaIn(part, row, col, row, col)))
      return null;
    return undefined;
  };
  if (!view) return Object.assign(read, { gap: () => missingView(route, result, name, pending) });
  const { top, left, bottom, right } = view.range;
  const gap = (row: number, col: number): ResultGap => {
    if (row < top || row > bottom || col < left || col > right) return 'notLoaded';
    return view.cell(name, row, col)?.state === 'stale' ? 'stale' : 'incomplete';
  };
  // The rows of a current view: layout fits their wrapped results (`layout/row-results.ts`).
  return Object.assign(read, { rows: { top, bottom }, view: view.identity ?? view, gap });
}
