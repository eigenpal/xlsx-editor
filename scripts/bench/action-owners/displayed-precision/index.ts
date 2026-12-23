// The executed checks of the number format reader for calculation at displayed precision, for the
// action coverage (`scripts/bench/action-runner/coverage.ts`). A group of its own, so no input of
// another owner changes. Each case runs the real writer calculation on a synthetic workbook and
// gives the total in cents, so it needs the answer and not only the read.
//
// The amounts come from `x:calcPr/@fullPrecision` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2): two cells
// of 10.005 show 10.01, so their sum is 20.02. The stored values give 20.01.
import { parseEvidence, subjectsOf } from '../../action-inventory/index.ts';
import type { Inventory, OutcomeEvidence } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { code, inputDigest } from '../supervisor/observe.ts';
import { GraphBudget } from '../../../../packages/server/src/workbook-calculation/budget.ts';
import { validateCalculationRequest } from '../../../../packages/server/src/workbook-calculation/request/validate.ts';
import { WriterCalculation } from '../../../../packages/server/src/workbook-calculation/writer.ts';
import type { SessionGeneration } from '../../../../packages/server/src/workbook-command/types.ts';
import { createResultLedger } from '../../../../packages/server/src/workbook-results/ledger.ts';
import { openWriter } from '../../../../packages/server/src/workbook-writer/writer.ts';

const READ =
  'consumer:packages/server/src/workbook-calculation/displayed-precision.ts#displayedValues:store.styleLists';
/** The cell format of an input: its number format and its font. */
export const SITE = `${READ}:1`;
/** The default font, whose digits measure each column (`x:col/@width`, 18.3.1.13). */
export const FONT_SITE = `${READ}:2`;

export interface PrecisionCase {
  readonly site: string;
  readonly check: string;
  readonly role: 'positive' | 'control';
  readonly fullPrecision: 0 | 1;
  /** The number format id of the inputs (18.8.30). */
  readonly numFmtId: number;
  /** The size of the default font. The font of each cell has 11 points. */
  readonly defaultSize?: number;
  readonly expected: string;
}

export const CASES: readonly PrecisionCase[] = [
  {
    check: 'displayed-precision.two-places',
    site: SITE,
    role: 'positive',
    fullPrecision: 0,
    numFmtId: 2,
    expected: 'total-2002',
  },
  {
    check: 'displayed-precision.no-places',
    site: SITE,
    role: 'positive',
    fullPrecision: 0,
    numFmtId: 1,
    expected: 'total-2000',
  },
  {
    check: 'displayed-precision.unverified-format',
    site: SITE,
    role: 'control',
    fullPrecision: 0,
    numFmtId: 0,
    expected: 'total-precision-unverified',
  },
  {
    check: 'displayed-precision.default-font',
    site: FONT_SITE,
    role: 'positive',
    fullPrecision: 0,
    numFmtId: 2,
    expected: 'total-2002',
  },
  {
    // The digits of the cells can be wider than the digits that the columns count.
    check: 'displayed-precision.small-default-font',
    site: FONT_SITE,
    role: 'control',
    fullPrecision: 0,
    numFmtId: 2,
    defaultSize: 8,
    expected: 'total-precision-unverified',
  },
];

function book(k: PrecisionCase): Uint8Array {
  const xf = (id: number) => `<xf numFmtId="${id}" fontId="1" fillId="0" borderId="0" xfId="0"/>`;
  const font = (size: number) => `<sz val="${size}"/><name val="Carlito"/>`;
  return buildXlsx({
    calcPr: `fullPrecision="${k.fullPrecision}"`,
    defaultFont: font(k.defaultSize ?? 11),
    styles: { fonts: [`<font>${font(11)}</font>`], cellXfs: [xf(k.numFmtId), xf(2)] },
    sheets: [
      {
        name: 'S',
        rows: row(1, [
          c('A1', 10.005, { s: 1 }),
          c('B1', 10.005, { s: 1 }),
          c('C1', 0, { s: 2, f: 'A1+B1' }),
        ]),
      },
    ],
  });
}

/** The total of one case, in cents, or the refusal code. */
export function observe(k: PrecisionCase): string {
  const opened = openWriter(book(k), 1);
  if (!opened.ok) throw new Error('synthetic workbook refused');
  const { writer } = opened;
  const created = createResultLedger({
    writerToken: 1,
    generation: 'work-check' as SessionGeneration,
    view: writer.view()!,
  });
  if (!created.ok) throw new Error(created.code);
  const { ledger } = created;
  const engine = new WriterCalculation(writer, ledger);
  try {
    const checked = validateCalculationRequest({
      job: 'explicit',
      scope: { kind: 'workbook' },
      mode: 'auto',
      revision: writer.revision,
    });
    if (!checked.ok) throw new Error(checked.code);
    const work = engine.run(checked.request, new GraphBudget(), 0);
    let progress = work.next();
    while (!progress.done) progress = work.next();
    if (!progress.value.ok) return code([['total', progress.value.code]]);
    const cell = ledger.cell('S', 0, 2);
    if (cell.state !== 'current' || cell.value.kind !== 'number')
      return code([['total', cell.state]]);
    const cents = cell.value.value * 100;
    // A total that is not whole cents is another answer, never a rounded one.
    const whole = Math.round(cents);
    return code([['total', Math.abs(cents - whole) < 1e-6 ? whole : 'fraction']]);
  } finally {
    engine.dispose();
    writer.dispose();
    ledger.dispose();
  }
}

export async function runChecks(
  head: Inventory,
  _browser = false
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const subjects = subjectsOf(head);
  const fingerprints = new Map<string, string>();
  for (const id of [SITE, FONT_SITE]) {
    const site = subjects.get(id);
    if (
      !site ||
      site.kind !== 'consumer' ||
      site.adapters.join() !== 'server' ||
      site.states.join() !== 'active'
    )
      return { records: [], errors: ['displayed-precision.drift'] };
    fingerprints.set(id, site.fingerprint);
  }
  const errors: string[] = [];
  const records: OutcomeEvidence[] = [];
  for (const k of CASES) {
    let actual: string;
    try {
      actual = observe(k);
    } catch {
      errors.push(`${k.check}.execution`);
      continue;
    }
    if (actual !== k.expected) errors.push(`${k.check}.outcome`);
    records.push({
      subject: { kind: 'consumer', id: k.site },
      fingerprint: fingerprints.get(k.site)!,
      check: k.check,
      adapter: 'server',
      state: 'active',
      inputDigest: inputDigest(k.check, { book: book(k) }),
      expected: k.expected,
      actual,
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
