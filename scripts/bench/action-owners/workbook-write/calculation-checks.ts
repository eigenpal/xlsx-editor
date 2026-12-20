// Check the writer's calculation subscription independently of the original
// receipt and writer inputs. Its scenarios have their own harness digest.
import type { WriterInput } from '../../../../packages/server/src/workbook-writer/types.ts';
import {
  openWriter,
  type WorkbookWriter,
} from '../../../../packages/server/src/workbook-writer/writer.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { harnessDigest } from '../supervisor/harness.ts';
import type { FixedSubject } from './subjects.ts';
import { REAL_STEPS, type WriterSteps, type WriterCase } from './writer-checks.ts';
import { WriterCalculation } from '../../../../packages/server/src/workbook-calculation/writer.ts';
import { GraphBudget } from '../../../../packages/server/src/workbook-calculation/budget.ts';
import { validateCalculationRequest } from '../../../../packages/server/src/workbook-calculation/request/validate.ts';
import { createResultLedger } from '../../../../packages/server/src/workbook-results/ledger.ts';
import type { SessionGeneration } from '../../../../packages/server/src/workbook-command/types.ts';

const SRC = 'packages/server/src';
export const RESULT_SUBSCRIBE = `consumer:${SRC}/workbook-calculation/writer.ts#WriterCalculation.constructor:editor.subscribe:1`;
export const RESULT_DISPOSE =
  'lifecycle:server/WriterCalculation:dispose>WriterCalculation.dispose';
export const RESULTS: readonly FixedSubject[] = [
  {
    id: RESULT_SUBSCRIBE,
    kind: 'consumer',
    adapters: ['server'],
    states: ['active', 'inactive', 'reopened', 'disposed'],
  },
  { id: RESULT_DISPOSE, kind: 'route', adapters: ['core'], states: ['active', 'disposed'] },
];
const OWN = 'scripts/bench/action-owners/workbook-write';
export const CALCULATION_FILES = [
  OWN + '/calculation-checks.ts',
  OWN + '/writer-checks.ts',
  OWN + '/index.ts',
  'scripts/fixtures/builder.ts',
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
] as const;
export function calculationDigest() {
  return harnessDigest(CALCULATION_FILES);
}
const loaded = calculationDigest();
type Steps = WriterSteps & { stopCalculation(c: WriterCalculation): void };
const steps: Steps = { ...REAL_STEPS, stopCalculation: (c) => c.dispose() };
const SHEET = 'S';
const book = (): Uint8Array =>
  buildXlsx({
    calcPr: 'calcId="191029"',
    sheets: [{ name: SHEET, rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) }],
  });
/** The stored number of A1 in the synthetic workbook, and the number each edit writes. */
const FIRST = 1;
const EDITED = 5;

const edit = (base: number, value: number): WriterInput => ({
  kind: 'edit',
  baseRevision: base,
  ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value } }],
  selectionBefore: null,
  selectionAfter: null,
});

function open(bytes = book(), revision = 1): WorkbookWriter {
  const r = openWriter(bytes, revision);
  if (!r.ok) throw new Error('synthetic workbook refused');
  return r.writer;
}

function prepared(w: WorkbookWriter, input: WriterInput) {
  const p = w.prepare(input);
  if (!p.ok) throw new Error('synthetic edit refused');
  return p;
}

// Observe the ledger before requesting work. The request itself could
// otherwise hide a lost subscription by observing the current revision.
async function calculation(
  s: Steps,
  mode: 'change' | 'noop' | 'resume' | 'detached' | 'cancel' | 'dispose' | 'twice' | 'refuse'
) {
  let w = open();
  if (mode === 'resume') {
    s.commit(w, prepared(w, edit(1, EDITED)).ticket, 1);
    const image = w.checkpoint();
    if (!image) return 'checkpoint-none';
    w.dispose();
    w = open(image.bytes, image.revision);
  }
  const created = createResultLedger({
    writerToken: 1,
    generation: 'work-check' as SessionGeneration,
    view: w.view()!,
  });
  if (!created.ok) throw Error(created.code);
  const { ledger } = created;
  const engine = new WriterCalculation(w, ledger);
  const detached = mode === 'detached' || mode === 'twice';
  if (detached) s.stopCalculation(engine);
  const p = prepared(
    w,
    edit(w.revision, mode === 'noop' || mode === 'cancel' || mode === 'refuse' ? FIRST : EDITED + 1)
  );
  const before = ledger.status().revision;
  s.commit(w, p.ticket, 1);
  const after = ledger.status().revision;
  if (mode === 'dispose' || mode === 'twice') s.stopCalculation(engine);
  const req = validateCalculationRequest({
    job: 'explicit',
    scope: { kind: 'workbook' },
    mode: 'auto',
    revision: mode === 'refuse' ? 2 : w.revision,
  });
  if (!req.ok) throw Error(req.code);
  const budget = new GraphBudget({}, mode === 'cancel' ? AbortSignal.abort() : undefined);
  const work = engine.run(req.request, budget, 0);
  let progress = work.next();
  while (!progress.done) progress = work.next();
  const outcome = progress.value;
  engine.dispose();
  w.dispose();
  ledger.dispose();
  return code([
    ['before', before],
    ['after', after],
    ['run', outcome.ok ? outcome.counts.evaluations : outcome.code],
  ]);
}

export const CALCULATION_CASES: readonly (Omit<WriterCase, 'body'> & {
  body: (s: Steps) => Promise<string>;
})[] = [
  {
    id: RESULT_SUBSCRIBE,
    check: 'workbook-write.calculation.active.change',
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'before-1.after-2.run-1',
    body: (s) => calculation(s, 'change'),
  },
  {
    id: RESULT_SUBSCRIBE,
    check: 'workbook-write.calculation.inactive.noop',
    adapter: 'server',
    state: 'inactive',
    role: 'positive',
    expected: 'before-1.after-1.run-1',
    body: (s) => calculation(s, 'noop'),
  },
  {
    id: RESULT_SUBSCRIBE,
    check: 'workbook-write.calculation.reopened.resume',
    adapter: 'server',
    state: 'reopened',
    role: 'positive',
    expected: 'before-2.after-3.run-1',
    body: (s) => calculation(s, 'resume'),
  },
  {
    id: RESULT_SUBSCRIBE,
    check: 'workbook-write.calculation.disposed.detached',
    adapter: 'server',
    state: 'disposed',
    role: 'positive',
    expected: 'before-1.after-1.run-unavailable',
    body: (s) => calculation(s, 'detached'),
  },
  {
    id: RESULT_SUBSCRIBE,
    check: 'workbook-write.calculation.active.cancel',
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'before-1.after-1.run-cancelled',
    body: (s) => calculation(s, 'cancel'),
  },
  {
    id: RESULT_DISPOSE,
    check: 'workbook-write.calculation.active.dispose',
    adapter: 'core',
    state: 'active',
    role: 'positive',
    expected: 'before-1.after-2.run-unavailable',
    body: (s) => calculation(s, 'dispose'),
  },
  {
    id: RESULT_DISPOSE,
    check: 'workbook-write.calculation.disposed.twice',
    adapter: 'core',
    state: 'disposed',
    role: 'positive',
    expected: 'before-1.after-1.run-unavailable',
    body: (s) => calculation(s, 'twice'),
  },
  {
    id: RESULT_DISPOSE,
    check: 'workbook-write.calculation.active.refuse',
    adapter: 'core',
    state: 'active',
    role: 'control',
    expected: 'before-1.after-1.run-revision-mismatch',
    body: (s) => calculation(s, 'refuse'),
  },
];
async function check(k: (typeof CALCULATION_CASES)[number], s: Steps): Promise<Observation> {
  return runCase({
    id: k.id,
    check: k.check,
    adapter: k.adapter,
    state: k.state,
    role: k.role,
    input: {
      harness: 'writer-calculation',
      source: loaded,
      first: FIRST,
      edited: EDITED,
      check: k.check,
    },
    expected: k.expected,
    run: () => k.body(s),
  });
}
export async function calculationChecks(browser: boolean) {
  const result: Observation[] = [];
  for (const test of CALCULATION_CASES)
    if (browser || test.adapter === 'core') result.push(await check(test, steps));
  return result;
}
export async function calculationFaults() {
  const faults = [];
  for (const [suffix, control, changed] of [
    [
      '.disposed.detached',
      'calculation-dispose-skipped',
      { ...steps, stopCalculation: () => undefined },
    ],
    ['.active.change', 'calculation-commit-skipped', { ...steps, commit: () => 'ok' }],
  ] as const) {
    const sample = CALCULATION_CASES.find((k) => k.check.endsWith(suffix))!;
    const out = await check(sample, changed);
    faults.push({
      control,
      detected: out.actual !== out.expected && out.actual !== 'error' && out.actual !== 'timeout',
    });
  }
  return faults;
}
export function sameHarness() {
  return loaded === calculationDigest();
}
