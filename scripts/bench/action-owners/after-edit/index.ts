// Use a separate input for the posted turn. A close must withdraw it and
// prevent a copy that the host has already taken from starting any work.
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { code, inputDigest } from '../supervisor/observe.ts';
import { openWriter } from '../../../../packages/server/src/workbook-writer/writer.ts';
import { WriterCalculation } from '../../../../packages/server/src/workbook-calculation/writer.ts';
import { GraphBudget } from '../../../../packages/server/src/workbook-calculation/budget.ts';
import { createResultLedger } from '../../../../packages/server/src/workbook-results/ledger.ts';
import type { SessionGeneration } from '../../../../packages/server/src/workbook-command/types.ts';

const SITE = 'lifecycle:server/AfterEdit:dispose>AfterEdit.dispose';
const withdrawn = 'posted-1.withdrawn-1.started-0.finished-0';
const CASES = [
  { closes: 1, state: 'active', check: 'after-edit.withdraw', expected: withdrawn },
  { closes: 2, state: 'disposed', check: 'after-edit.again', expected: withdrawn },
  {
    closes: 0,
    state: 'active',
    check: 'after-edit.deliver',
    expected: 'posted-1.withdrawn-0.started-1.finished-1',
  },
] as const;

const edit = {
  kind: 'edit',
  baseRevision: 1,
  ops: [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: 5 } }],
  selectionBefore: null,
  selectionAfter: null,
} as const;

function observe(bytes: Uint8Array, closes: number) {
  const opened = openWriter(bytes, 1);
  if (!opened.ok) throw Error('workbook refused');
  const { writer } = opened;
  const created = createResultLedger({
    writerToken: 1,
    generation: 'work-check' as SessionGeneration,
    view: writer.view()!,
  });
  if (!created.ok) {
    writer.dispose();
    throw Error(created.code);
  }
  const { ledger } = created;
  const engine = new WriterCalculation(writer, ledger);
  try {
    const turns: (() => void)[] = [];
    let withdrawals = 0,
      starts = 0,
      completions = 0;
    engine.scheduleAfterEdits(
      {
        post(turn) {
          turns.push(turn);
          return () => {
            withdrawals++;
          };
        },
        begin() {
          starts++;
          return { budget: new GraphBudget(), utcMillis: 0 };
        },
        end(_, result) {
          if (result.ok) completions++;
        },
      },
      { automatic: true }
    );
    const p = writer.prepare(edit);
    if (!p.ok || !writer.commit(p.ticket, { sequence: 1 }).ok) throw Error('edit refused');
    const queued = turns.length;
    for (let i = 0; i < closes; i++) engine.dispose();
    for (let i = 0; i < 128 && turns.length; i++) turns.shift()!();
    if (turns.length) throw Error('turns left');
    return code([
      ['posted', queued],
      ['withdrawn', withdrawals],
      ['started', starts],
      ['finished', completions],
    ]);
  } finally {
    engine.dispose();
    writer.dispose();
    ledger.dispose();
  }
}

export async function runChecks(
  head: Inventory
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const site = subjectsOf(head).get(SITE);
  if (
    !site ||
    site.kind !== 'route' ||
    site.adapters.join() !== 'core' ||
    [...site.states].sort().join() !== 'active,disposed'
  )
    return { records: [], errors: ['after-edit.drift'] };
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const { check, state, expected, closes } of CASES) {
    const bytes = buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) }],
    });
    let actual: string;
    try {
      actual = observe(bytes, closes);
    } catch {
      errors.push(check + '.execution');
      continue;
    }
    if (actual !== expected) errors.push(check + '.outcome');
    records.push({
      subject: { kind: site.kind, id: SITE },
      fingerprint: site.fingerprint,
      check,
      adapter: 'core',
      state,
      inputDigest: inputDigest(check, { book: bytes, edit, closes }),
      expected,
      actual,
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
