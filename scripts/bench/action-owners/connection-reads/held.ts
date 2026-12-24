// The key that ends a typed entry, after the active cell refused that entry (`heldEntry`,
// `packages/core/src/editor/held-entry.ts`). The key checks the cell again with one lookup in the
// warm index of the sheet. While the cell still takes no entry, the key moves nothing. When an edit
// removed the reason of the refusal, the key moves once. With no typed text, the key reads nothing.
//
// The refused cell is B1 in the range A1:B1 of an array formula (x:f/@t and @ref, CT_CellFormula,
// ECMA-376 Part 1, 18.3.1.40). The editor writes no part of such a range.
import { Window } from 'happy-dom';
import { EN_US } from '../../../../packages/core/src/cascade/index.ts';
import { sheetIndex, xmlPartOf } from '../../../../packages/core/src/store/index.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { CellEditing, type EditTarget } from '../../../../packages/core/src/editor/cell-editing.ts';
import type { EditResult } from '../../../../packages/core/src/editor/cell-input.ts';
import { selectCell } from '../../../../packages/core/src/editor/selection.ts';
import { countLookups, countProperty, type Probe } from './case.ts';
import { B1, book, loaded } from './fixture.ts';

const TYPED = '7';
type Fault = 'extra-read' | 'untyped' | null;

const codeOf = (r: EditResult) => (r.ok ? 'ok' : r.refusal.code);

/** Open an entry on B1 of `refusing`, then press the key that ends it while `now` is the target. */
function measure(refusing: EditTarget, now: EditTarget, stage: HTMLElement, fault: Fault) {
  let target = refusing;
  let moves = 0;
  const unexpected = () => {
    throw new Error('unexpected-command');
  };
  const edits = new CellEditing({
    target: () => target,
    viewing: () => false,
    loading: () => false,
    locale: () => EN_US,
    t: (key) => key,
    surface: () => null,
    say: () => {},
    holds: () => true,
    silence: () => {},
    merges: () => [],
    cellFont: unexpected,
    publish: () => {},
    publishDraft: unexpected,
    schedule: () => {},
    render: () => {},
    reveal: () => {},
    showSheet: unexpected,
    moveFrom: () => {
      moves++;
    },
    restore: unexpected,
  });
  const part = xmlPartOf(now.pkg, now.entry.partName);
  if (!part) throw new Error('sheet');
  const sheet = sheetIndex(part);
  const recorder = sheetIndexTestRecorder();
  const keys: number[] = [];
  let hits = 0;
  edits.attach(stage);
  try {
    const entry = codeOf(edits.begin(fault === 'untyped' ? undefined : TYPED));
    target = now;
    const restoreCells = countLookups(sheet.cells, keys);
    const restore = countProperty(sheet, 'cells', () => {
      hits++;
    });
    recorder.reset();
    try {
      if (fault === 'extra-read') sheetIndex(part).cells.get(0);
      const key = codeOf(edits.commitMoving('down'));
      return { entry, key, moves, hits, keys, builds: recorder.builds, cells: recorder.cells };
    } finally {
      restore();
      restoreCells();
      recorder.reset();
    }
  } finally {
    edits.reset();
    edits.detach();
  }
}

function expectation(kept: boolean, fault: Fault) {
  const typed = fault !== 'untyped';
  const extra = fault === 'extra-read';
  const stays = kept && typed;
  return {
    entry: 'shared-formula',
    key: stays ? 'shared-formula' : 'ok',
    moves: Number(!stays),
    hits: Number(typed) + Number(extra),
    // Column 1 of row 0 has the key 1.
    keys: [...(extra ? [0] : []), ...(typed ? [B1.col] : [])],
    builds: 0,
    cells: 0,
  };
}

export async function heldCases(): Promise<Probe[]> {
  const win = new Window();
  const stage = (win.document as unknown as Document).createElement('div');
  const array = book('array');
  const plain = book();
  const handles: Awaited<ReturnType<typeof loaded>>[] = [];
  try {
    for (const bytes of [array, plain]) handles.push(await loaded(bytes));
    const at = (n: number): EditTarget => ({
      ...handles[n]!.target,
      selection: selectCell(0, B1, []),
    });
    return [true, false].map((kept): Probe => {
      const run = (fault: Fault) => measure(at(0), at(kept ? 0 : 1), stage, fault);
      return {
        site: 'held',
        state: 'active',
        variant: kept ? 'kept' : 'released',
        books: kept ? [array] : [array, plain],
        args: { point: B1, typed: TYPED, move: 'down', kept },
        expected: expectation(kept, null),
        actual: run(null),
        controls: (['extra-read', 'untyped'] as const).map((fault) => ({
          name: fault,
          expected: expectation(kept, fault),
          actual: run(fault),
        })),
      };
    });
  } finally {
    for (const h of handles) h.editor.destroy();
    await win.happyDOM.close();
  }
}
