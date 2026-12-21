/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Work check `batch.order`: the real runtime over the real host sends each sync as one request,
// with its operations in call order. A read in a sync gives the workbook as it was before the
// sync. A read queued after a write refuses before any request. A refused write in the middle of
// a sync applies none of that sync and keeps the earlier accepted sync. A refused sync fills no
// proxy. Each count is exact, so a change of work fails here, not on a clock.
//
// The negative controls put a faulty transport between the runtime and the real host. The check
// rejects each one: a transport that applies the writes of a sync before its earlier read, one
// that answers a later read from a workbook before an earlier accepted write, and one that
// gives the results out of order. The runtime refuses the last two itself, because a revision
// cannot move back and a result must fit its operation.
//
// The workbook is `sampleWorkbook()`: `Data!A1:E1` holds 42, a shared string, an inline string,
// TRUE, and #DIV/0!, and `Data!B2` holds a formula (`x:f`, `CT_CellFormula`, ECMA-376 Part 1,
// 18.3.1.40), whose value this API neither reads nor writes.

import { afterEach, describe, expect, test } from 'bun:test';
import type {
  AutomationBatchRequest,
  AutomationBatchResponse,
  AutomationHost,
  AutomationOperationResult,
} from '@xlsx-editor.dev/core/automation';
import { openAutomationHost } from '@xlsx-editor.dev/core/automation';
import { isXlsxEditorError, type XlsxEditorServerRuntime } from '../index.ts';
import { disposeProbes, probeRuntime, type ProbeCounts, type ProbeFault } from './probe-host.ts';
import { sampleWorkbook } from './support.ts';

/** The values of `Data!A1:E1` before the case, and after it when the case is correct. */
const BEFORE = [[42, 'shared text', 'inline text', true, '#DIV/0!']];
const AFTER = [[7, 'shared text', 'x', true, '#DIV/0!']];

/** The operation kinds of each request of a correct case, in order. */
const REQUESTS = [
  ['getWorksheet', 'readRange', 'writeValues', 'writeValues'],
  ['writeValues', 'writeValues', 'writeValues'],
  ['readRange'],
];

/** What one sync of the case gave: its refusal code and diagnostic, or `ok`. */
type Outcome = 'ok' | `${string} ${string}`;

/** What the case observed. */
interface OrderReport {
  readonly outcomes: Outcome[];
  /** The values that the first sync read before its own writes. */
  readonly read: unknown;
  /** The values that the last sync read. */
  readonly after: unknown;
  /** The proxies that a refused sync filled. */
  readonly filledByRefusal: number;
  readonly counts?: ProbeCounts;
}

async function outcomeOf(sync: Promise<unknown>): Promise<Outcome> {
  try {
    await sync;
    return 'ok';
  } catch (error) {
    if (!isXlsxEditorError(error)) throw error;
    return `${error.code} ${error.debugInfo.innerError?.code ?? '-'}`;
  }
}

/** Whether a loaded property is readable. */
function loaded(read: () => unknown): boolean {
  try {
    read();
    return true;
  } catch {
    return false;
  }
}

/** Run the case once. */
async function runCase(runtime: XlsxEditorServerRuntime, counts?: ProbeCounts) {
  return runtime.run(async (context): Promise<OrderReport> => {
    const outcomes: Outcome[] = [];
    let filledByRefusal = 0;
    const sheet = context.workbook.worksheets.getItem('Data');
    // 1. A read, then two writes: the read gives the workbook before the writes.
    const first = sheet.getRange('A1:B1').load('values');
    sheet.getRange('A1').values = [[7]];
    sheet.getRange('C1').values = [['x']];
    outcomes.push(await outcomeOf(context.sync()));
    const read = loaded(() => first.values) ? first.values : undefined;
    // 2. A read queued after a write in the same sync refuses before any request.
    sheet.getRange('D1').values = [[8]];
    const late = sheet.getRange('A1').load('values');
    outcomes.push(await outcomeOf(context.sync()));
    if (loaded(() => late.values)) filledByRefusal += 1;
    // 3. A refused write in the middle of a sync: none of the three applies.
    sheet.getRange('D1').values = [[1]];
    sheet.getRange('B2').values = [[5]];
    sheet.getRange('E1').values = [[2]];
    outcomes.push(await outcomeOf(context.sync()));
    // 4. A later read sees the first sync, and nothing of the refused ones.
    const last = sheet.getRange('A1:E1').load('values');
    outcomes.push(await outcomeOf(context.sync()));
    const after = loaded(() => last.values) ? last.values : undefined;
    return { outcomes, read, after, filledByRefusal, ...(counts ? { counts } : {}) };
  });
}

/** What the check finds wrong with a report: an empty list for a correct case. */
function violations(report: OrderReport): string[] {
  const found: string[] = [];
  const expectedOutcomes = [
    'ok',
    'NotSupported sync.read-after-write',
    'NotSupported range.formula-cell',
    'ok',
  ];
  report.outcomes.forEach((outcome, at) => {
    if (outcome !== expectedOutcomes[at]) found.push(`sync ${at + 1} gave ${outcome}`);
  });
  if (JSON.stringify(report.read) !== JSON.stringify([BEFORE[0]!.slice(0, 2)]))
    found.push('the first read did not give the workbook before its own writes');
  if (JSON.stringify(report.after) !== JSON.stringify(AFTER))
    found.push('the last read did not give the accepted writes alone');
  if (report.filledByRefusal !== 0) found.push('a refused sync filled a proxy');
  if (report.counts && JSON.stringify(report.counts.operations) !== JSON.stringify(REQUESTS))
    found.push('the requests do not carry the operations in call order');
  return found;
}

/** Run `request` on `host`, and give back its results at `positions` of a response. */
function place(
  results: AutomationOperationResult[],
  positions: readonly number[],
  response: AutomationBatchResponse
): void {
  positions.forEach((position, at) => (results[position] = response.results[at]!));
}

/** A transport that applies the writes of a batch first, then the rest, in one answer. */
const writesFirst: ProbeFault = (request, host) => {
  const writes = request.operations.flatMap((op, at) => (op.op === 'writeValues' ? [at] : []));
  const others = request.operations.flatMap((op, at) => (op.op === 'writeValues' ? [] : [at]));
  if (writes.length === 0 || others.length === 0) return host.execute(request);
  const pick = (positions: number[]): AutomationBatchRequest => ({
    ...request,
    operations: positions.map((at) => request.operations[at]!),
  });
  const applied = host.execute(pick(writes));
  const read = host.execute({ operations: pick(others).operations });
  const results: AutomationOperationResult[] = [];
  place(results, writes, applied);
  place(results, others, read);
  return { ok: applied.ok && read.ok, results, revision: read.revision, changed: applied.changed };
};

/** A transport that answers each batch with no write from a copy of the workbook as opened. */
function staleReads(bytes: Uint8Array): ProbeFault {
  const opened = openAutomationHost(bytes);
  if (!opened.ok) throw new Error('the copy did not open');
  const copy: AutomationHost = opened.host;
  return (request, host) =>
    request.operations.some((op) => op.op === 'writeValues')
      ? host.execute(request)
      : copy.execute(request);
}

/** A transport that gives the results of each batch in reverse order. */
const reversedResults: ProbeFault = (request, host) => {
  const response = host.execute(request);
  return { ...response, results: [...response.results].reverse() };
};

/** A transport that drops the last result of each batch. */
const droppedResult: ProbeFault = (request, host) => {
  const response = host.execute(request);
  return { ...response, results: response.results.slice(0, -1) };
};

afterEach(disposeProbes);

describe('batch.order', () => {
  test('the real runtime keeps call order, reads before writes, and refuses atomically', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    const report = await runCase(runtime, counts);
    expect(violations(report)).toEqual([]);
    // Work: three requests for four syncs, because the read after a write refuses before any
    // request. Received: 4, 3, and 1 operations, naming 2 + 1 + 1, then 1 + 1 + 1, then 5 cells.
    // Validated: the host read all 4, then stopped at the refused formula cell B2, the second
    // of 3, then read 1. Evaluated: the 2 values of the first read and the 5 of the last.
    expect(counts.requests).toBe(3);
    expect(counts.refusals).toBe(1);
    expect(counts.operations.map((ops) => ops.length)).toEqual([4, 3, 1]);
    expect(counts.validated).toEqual([4, 2, 1]);
    expect([counts.receivedCells, counts.validatedCells, counts.valuesResolved]).toEqual([
      12, 11, 7,
    ]);
    expect(report.outcomes).toEqual([
      'ok',
      'NotSupported sync.read-after-write',
      'NotSupported range.formula-cell',
      'ok',
    ]);
  });

  test('the public entry gives the same values as the probed runtime', async () => {
    const { XlsxEditor } = await import('../index.ts');
    const runtime = await XlsxEditor.createServer(sampleWorkbook());
    const report = await runCase(runtime);
    runtime.dispose();
    expect([report.outcomes, report.read, report.after, report.filledByRefusal]).toEqual([
      ['ok', 'NotSupported sync.read-after-write', 'NotSupported range.formula-cell', 'ok'],
      [BEFORE[0]!.slice(0, 2)],
      AFTER,
      0,
    ]);
  });

  test('a refused middle write names its own call, and the next run sees the accepted sync', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    await runCase(runtime, counts);
    const values = await runtime.run(async (context) => {
      const range = context.workbook.worksheets.getItem('Data').getRange('A1:E1').load('values');
      await context.sync();
      return range.values;
    });
    expect(values).toEqual(AFTER);
    // The runtime keeps no queue between runs: the next run cost one request.
    expect(counts.requests).toBe(4);
  });

  test('the probe reads addresses as the host does, and a lookup refusal follows the local rule', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    const seen = await runtime.run(async (context) => {
      // Eight row digits: the host reads A00000001 as A1.
      const range = context.workbook.worksheets.getItem('Data').getRange('A00000001');
      range.load('values');
      await context.sync();
      // A read after a write refuses before any request, before the host could find that no
      // worksheet has the name.
      const missing = context.workbook.worksheets.getItem('Nope');
      missing.getRange('A1').values = [[72]];
      missing.getRange('A1').load('values');
      return [range.values, await outcomeOf(context.sync())];
    });
    expect(seen).toEqual([[[42]], 'NotSupported sync.read-after-write']);
    expect([
      counts.requests,
      counts.receivedCells,
      counts.validatedCells,
      counts.valuesResolved,
    ]).toEqual([1, 1, 1, 1]);
  });

  describe('negative controls', () => {
    test('a transport that applies writes before an earlier read fails the check', async () => {
      const { runtime, counts } = probeRuntime(sampleWorkbook(), { fault: writesFirst });
      const report = await runCase(runtime, counts);
      // The runtime cannot see this fault: the revision and the result shapes are consistent.
      // The check sees it in the values.
      expect(violations(report)).toEqual([
        'the first read did not give the workbook before its own writes',
      ]);
    });

    test('a transport that answers a later read from before an accepted write is refused', async () => {
      const bytes = sampleWorkbook();
      const { runtime, counts } = probeRuntime(bytes, { fault: staleReads(bytes) });
      const report = await runCase(runtime, counts);
      expect(violations(report)).toEqual([
        'sync 4 gave GeneralException sync.response-mismatch',
        'the last read did not give the accepted writes alone',
      ]);
      expect(report.after).toBeUndefined();
    });

    test('a transport that reorders or drops results is refused, and fills no proxy', async () => {
      for (const fault of [reversedResults, droppedResult]) {
        const { runtime, counts } = probeRuntime(sampleWorkbook(), { fault });
        const report = await runCase(runtime, counts);
        expect(report.outcomes[0]).toBe('GeneralException sync.response-mismatch');
        expect(report.read).toBeUndefined();
        expect(violations(report)).toContain(
          'the first read did not give the workbook before its own writes'
        );
      }
    });

    test('a transport that swaps two reads of one shape is refused by their addresses', async () => {
      const swapped: ProbeFault = (request, host) => {
        const response = host.execute(request);
        const results = [...response.results];
        [results[1], results[2]] = [results[2]!, results[1]!];
        return { ...response, results };
      };
      for (const [fault, expected] of [
        [undefined, 'ok [[42]] [["inline text"]]'],
        [swapped, 'GeneralException sync.response-mismatch'],
      ] as const) {
        const { runtime } = probeRuntime(sampleWorkbook(), fault ? { fault } : {});
        const seen = await runtime.run(async (context) => {
          const sheet = context.workbook.worksheets.getItem('Data');
          const a = sheet.getRange('A1').load('values');
          const c = sheet.getRange('C1').load('values');
          const outcome = await outcomeOf(context.sync());
          return outcome === 'ok'
            ? `ok ${JSON.stringify(a.values)} ${JSON.stringify(c.values)}`
            : outcome;
        });
        expect(seen).toBe(expected);
      }
    });
  });
});
