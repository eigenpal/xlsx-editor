/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The answer check of a sync, second set: worksheet identity over the whole answer, proof of an
// unknown name of an id, null lookups, lists, refusal answers, a write that leaves every cell,
// names that the host gives, and the work of the check. Each fault changes one answer of the
// real host; the runtime and the host are the real ones.

import { afterEach, describe, expect, test } from 'bun:test';
import { openAutomationHost, type AutomationBatchResponse } from '@xlsx-editor.dev/core/automation';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { judgeAnswer, knownWorksheets } from '../runtime/response-check.ts';
import {
  hostValues,
  loaded,
  MISMATCH,
  onRequest,
  outcomeOf,
  sheets,
  swap,
} from './fault-support.ts';
import { disposeProbes, probeRuntime } from './probe-host.ts';
import { sampleWorkbook } from './support.ts';

afterEach(disposeProbes);

/** `Data` (active, A1 = 1) and `DATA` (A1 = 2): two names that differ only by case. */
const twoCases = () =>
  buildXlsx({
    sheets: [
      { name: 'Data', rows: row(1, [c('A1', 1)]) },
      { name: 'DATA', rows: row(1, [c('A1', 2)]) },
    ],
  });

describe('identity over the whole answer', () => {
  test('a case match swapped with the active answer refuses in either order', async () => {
    for (const activeFirst of [false, true]) {
      const { runtime, host } = probeRuntime(twoCases(), { fault: onRequest(1, swap(0, 1)) });
      const seen = await runtime.run(async (context) => {
        if (activeFirst) sheets(context).getActiveWorksheet();
        const named = sheets(context).getItem('DATA');
        if (!activeFirst) sheets(context).getActiveWorksheet();
        const first = await outcomeOf(context.sync());
        named.getRange('A1').values = [[72]];
        return [first, await outcomeOf(context.sync())];
      });
      expect(seen).toEqual([MISMATCH, 'ok']);
      expect(hostValues(host, ['Data', 'DATA'])).toEqual([1, 72]);
    }
  });

  test('the valid answers of two names that differ by case pass', async () => {
    const { runtime, counts } = probeRuntime(twoCases());
    const names = await runtime.run(async (context) => {
      const named = sheets(context).getItem('DATA').load('name');
      const active = sheets(context).getActiveWorksheet().load('name');
      const exact = sheets(context).getItem('Data').load('name');
      await context.sync();
      return [named.name, active.name, exact.name];
    });
    expect(names).toEqual(['DATA', 'Data', 'Data']);
    expect(counts.refusals).toBe(0);
  });

  test('a read by id that names an unseen worksheet asks for the list, and refuses', async () => {
    // Only Data is known. The transport answers the read of Data!A1 with the read of My Sheet.
    let count = 0;
    const { runtime, counts, host } = probeRuntime(sampleWorkbook(), {
      fault: (request, real) => {
        count += 1;
        if (count !== 2) return real.execute(request);
        const response = real.execute(request);
        const mine = real.execute({
          operations: [
            { op: 'readRange', sheet: { name: 'My Sheet' }, address: 'A1', values: true },
          ],
        });
        return { ...response, results: mine.results };
      },
    });
    const seen = await runtime.run(async (context) => {
      const data = sheets(context).getItem('Data');
      await context.sync();
      const range = data.getRange('A1').load('values');
      return [await outcomeOf(context.sync()), loaded(() => range.values)];
    });
    expect(seen).toEqual([MISMATCH, false]);
    // The lookup, the read, and the list that proves the name belongs to another worksheet.
    expect(counts.operations).toEqual([['getWorksheet'], ['readRange'], ['listWorksheets']]);
    expect(hostValues(host)).toEqual([42, 'x']);
  });

  test('a read by id of the second entry of a part proves its first name with one list', async () => {
    const bytes = buildXlsx({
      sheets: [
        { name: 'One', rows: row(1, [c('A1', 1)]) },
        { name: 'Two', rows: row(1, [c('A1', 2)]) },
      ],
      extraSheets: '<sheet name="Alias" sheetId="9" r:id="rId2"/>',
    });
    const { runtime, counts } = probeRuntime(bytes);
    const seen = await runtime.run(async (context) => {
      const alias = sheets(context).getItem('Alias');
      await context.sync();
      const first = alias.getRange('A1').load('address,values');
      await context.sync();
      const again = alias.getRange('A1').load('address');
      await context.sync();
      return [first.address, first.values, again.address];
    });
    expect(seen).toEqual(['Two!A1', [[2]], 'Two!A1']);
    // The list proves `Two` once; the next read by id needs no proof.
    expect(counts.operations).toEqual([
      ['getWorksheet'],
      ['readRange'],
      ['listWorksheets'],
      ['readRange'],
    ]);
    expect(counts.refusals).toBe(0);
  });
});

describe('null lookups and lists', () => {
  /** Run two syncs of lookups of `name`, with the answer of request `n` changed to null. */
  async function lookups(name: string, n: number, at: number, twice: boolean) {
    const nulled = onRequest(n, (response) => {
      const results = [...response.results];
      results[at] = { status: 'ok', value: null };
      return { ...response, results };
    });
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: nulled });
    return runtime.run(async (context) => {
      sheets(context).getItemOrNullObject('Data');
      if (twice) sheets(context).getItemOrNullObject(name);
      const first = await outcomeOf(context.sync());
      sheets(context).getItemOrNullObject(name);
      return [first, await outcomeOf(context.sync())];
    });
  }

  test('a null answer that another answer contradicts refuses', async () => {
    // In one sync: the same selector found and missing.
    expect(await lookups('Data', 1, 1, true)).toEqual([MISMATCH, 'ok']);
    // In a later sync: a known exact name, and a name that folds to one known worksheet. The
    // list proves that each has one entry, so the null answer does not fit.
    expect(await lookups('Data', 2, 0, false)).toEqual(['ok', MISMATCH]);
    expect(await lookups('DATA', 2, 0, false)).toEqual(['ok', MISMATCH]);
  });

  test('an ambiguous null answer passes after one list proves the ambiguity', async () => {
    // `data` folds to both `Data` and `DATA`, so the host finds neither and answers null.
    for (const variant of ['same sync', 'later sync', 'listed first', 'with a write'] as const) {
      const { runtime, counts, host } = probeRuntime(twoCases());
      const seen = await runtime.run(async (context) => {
        if (variant === 'listed first') sheets(context).load('items/name');
        const exact = sheets(context).getItem('Data');
        if (variant === 'with a write') exact.getRange('A1').values = [[42]];
        if (variant === 'later sync') await context.sync();
        const ambiguous = sheets(context).getItemOrNullObject('data');
        const outcome = await outcomeOf(context.sync());
        return [outcome, ambiguous.isNullObject];
      });
      expect([variant, ...seen]).toEqual([variant, 'ok', true]);
      const lists = counts.operations.filter((ops) => ops.join() === 'listWorksheets').length;
      // A list in the run already counts the entries; otherwise one list is the proof.
      expect([variant, lists]).toEqual([variant, variant === 'listed first' ? 0 : 1]);
      expect(counts.refusals).toBe(0);
      expect(hostValues(host, ['Data', 'DATA'])).toEqual([variant === 'with a write' ? 42 : 1, 2]);
    }
  });

  test('a null answer for a name of two entries of one part passes: the list counts entries', async () => {
    // `Dup` names one part twice, and `Two` and `TWO` name another part: one id, two entries,
    // so the host finds no single entry for `Dup` or `two`.
    const bytes = buildXlsx({
      sheets: [
        { name: 'Dup', rows: '' },
        { name: 'Two', rows: '' },
      ],
      extraSheets:
        '<sheet name="Dup" sheetId="8" r:id="rId1"/><sheet name="TWO" sheetId="9" r:id="rId2"/>',
    });
    const { runtime, counts } = probeRuntime(bytes);
    const seen = await runtime.run(async (context) => {
      sheets(context).load('items/name');
      await context.sync();
      const dup = sheets(context).getItemOrNullObject('Dup');
      const two = sheets(context).getItemOrNullObject('two');
      const outcome = await outcomeOf(context.sync());
      return [outcome, dup.isNullObject, two.isNullObject];
    });
    expect(seen).toEqual(['ok', true, true]);
    expect(counts.refusals).toBe(0);
  });

  test('a true null answer passes', async () => {
    const { runtime } = probeRuntime(sampleWorkbook());
    const seen = await runtime.run(async (context) => {
      sheets(context).load('items/name');
      await context.sync();
      const missing = sheets(context).getItemOrNullObject('Nope');
      await context.sync();
      return missing.isNullObject;
    });
    expect(seen).toBe(true);
  });

  test('a later list in another order refuses', async () => {
    const reversed = onRequest(2, (response) => {
      const [first] = response.results as { status: 'ok'; value: unknown[] }[];
      return { ...response, results: [{ status: 'ok', value: [...first!.value].reverse() }] };
    });
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: reversed });
    const seen = await runtime.run(async (context) => {
      sheets(context).load('items/name');
      const first = await outcomeOf(context.sync());
      sheets(context).load('items/name');
      return [first, await outcomeOf(context.sync())];
    });
    expect(seen).toEqual(['ok', MISMATCH]);
  });
});

describe('refusal answers', () => {
  test('a refusal that says it changed, or that keeps a success, refuses as a mismatch', async () => {
    // Operations: getWorksheet, writeValues. Each shape breaks one rule of a refusal answer.
    const error = {
      status: 'error',
      error: { code: 'item-not-found', message: 'm', detail: 'name' },
    };
    const skipped = { status: 'skipped' };
    const refusal =
      (results: unknown[], changed: boolean) => (response: AutomationBatchResponse) => ({
        ...response,
        ok: false,
        changed,
        results,
      });
    const shapes: Record<string, (response: AutomationBatchResponse) => unknown> = {
      'says it changed': refusal([skipped, error], true),
      'keeps a success': (response) => refusal([response.results[0], error], false)(response),
      'has two errors': refusal([error, error], false),
      'has no error': refusal([skipped, skipped], false),
    };
    for (const change of Object.values(shapes)) {
      const { runtime, host } = probeRuntime(sampleWorkbook(), { fault: onRequest(1, change) });
      const seen = await runtime.run(async (context) => {
        sheets(context).getItem('Data').getRange('A1').values = [[72]];
        return outcomeOf(context.sync());
      });
      // The host applied the write: the mismatch says so, where ItemNotFound would not.
      expect(seen).toBe(MISMATCH);
      expect(hostValues(host)[0]).toBe(72);
    }
  });

  test('a valid refusal keeps its public code', async () => {
    const { runtime } = probeRuntime(sampleWorkbook());
    const seen = await runtime.run(async (context) => {
      sheets(context).getItem('Nope').getRange('A1').values = [[1]];
      return outcomeOf(context.sync());
    });
    expect(seen).toBe('ItemNotFound read.worksheet-not-found');
  });
});

describe('a write that leaves every cell', () => {
  test('a read may follow it in the same sync, and the host still checks its range', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    const seen = await runtime.run(async (context) => {
      const data = sheets(context).getItem('Data');
      data.getRange('A1').values = [[null]];
      const read = data.getRange('A1').load('values');
      const first = await outcomeOf(context.sync());
      const value = loaded(() => read.values) ? read.values : undefined;
      // A write with one item that changes a cell is a write: a read after it refuses.
      data.getRange('A1:B1').values = [[null, 1]];
      data.getRange('A1').load('values');
      const second = await outcomeOf(context.sync());
      // The host checks the shape of a write that leaves every cell.
      data.getRange('A1').values = [[null, null]];
      data.getRange('A1').load('values');
      return [first, value, second, await outcomeOf(context.sync())];
    });
    expect(seen).toEqual([
      'ok',
      [[42]],
      'NotSupported sync.read-after-write',
      'InvalidArgument write.array-shape',
    ]);
    // The host read the lookup, the write, and the read of the first sync, and stopped at the
    // write of the third, the first of its 2 operations. The second sync sent nothing.
    expect(counts.validated).toEqual([3, 1]);
  });
});

describe('names that the host gives', () => {
  test('an empty name, a quote, a !, and a name that two entries share pass', async () => {
    const bytes = buildXlsx({
      sheets: [
        { name: '', rows: row(1, [c('A1', 1)]) },
        { name: "O'Brien", rows: row(1, [c('A1', 2)]) },
        { name: 'A!B', rows: row(1, [c('A1', 3)]) },
        { name: 'Same', rows: row(1, [c('A1', 4)]) },
        { name: 'Same', rows: row(1, [c('A1', 5)]) },
      ],
    });
    const { runtime, counts } = probeRuntime(bytes);
    const seen = await runtime.run(async (context) => {
      const list = sheets(context).load('items/name');
      await context.sync();
      const reads = list.items.map((sheet) => sheet.getRange('A1').load('address,values'));
      await context.sync();
      return reads.map((read) => [read.address, read.values[0]![0]]);
    });
    expect(seen).toEqual([
      ["''!A1", 1],
      ["'O''Brien'!A1", 2],
      ["'A!B'!A1", 3],
      ['Same!A1', 4],
      ['Same!A1', 5],
    ]);
    expect(counts.refusals).toBe(0);
  });
});

describe('the work of the check', () => {
  test('null lookups next to a list of N worksheets visit a number of map entries linear in N', async () => {
    /** Count each entry that a map iterator gives while `run` runs. */
    function mapVisits(run: () => void): number {
      let visits = 0;
      const proto = Map.prototype as unknown as Record<
        PropertyKey,
        (...a: unknown[]) => Iterator<unknown>
      >;
      const methods = ['keys', 'values', 'entries', Symbol.iterator] as const;
      const saved = methods.map((method) => proto[method]!);
      methods.forEach((method, at) => {
        const original = saved[at]!;
        proto[method] = function (this: unknown, ...args: unknown[]) {
          const inner = original.apply(this, args);
          const counted: IterableIterator<unknown> = {
            next() {
              const step = inner.next();
              if (!step.done) visits += 1;
              return step;
            },
            [Symbol.iterator]() {
              return counted;
            },
          };
          return counted;
        };
      });
      try {
        run();
      } finally {
        methods.forEach((method, at) => (proto[method] = saved[at]!));
      }
      return visits;
    }
    const visits: Record<string, number> = {};
    for (const n of [32, 256])
      for (const mode of ['one name', 'other names'] as const) {
        const opened = openAutomationHost(
          buildXlsx({
            sheets: Array.from({ length: n }, (_, at) => ({ name: `Sheet${at}`, rows: '' })),
          })
        );
        if (!opened.ok) throw new Error('the workbook did not open');
        const operations = [
          { op: 'listWorksheets' as const },
          ...Array.from({ length: n }, (_, at) => ({
            op: 'getWorksheet' as const,
            sheet: { name: mode === 'one name' ? 'missing' : `missing${at}` },
            orNull: true,
          })),
        ];
        const response = opened.host.execute({ operations });
        let verdict = '';
        visits[`${mode} ${n}`] = mapVisits(() => {
          verdict = judgeAnswer(operations, response, undefined, knownWorksheets());
        });
        expect(verdict).toBe('fits');
      }
    // Each lookup costs map reads, never a pass over the answer: at most 8 entries a worksheet.
    for (const [key, count] of Object.entries(visits))
      expect([key, count <= 8 * Number(key.split(' ').at(-1))]).toEqual([key, true]);
  });

  test('256 reads of one long name fold each spelling once and decode its quotes once', async () => {
    const name = "a'b".repeat(683);
    const opened = openAutomationHost(
      buildXlsx({ sheets: [{ name, rows: row(1, [c('A1', 1)]) }] })
    );
    if (!opened.ok) throw new Error('the workbook did not open');
    const asked = name.toUpperCase();
    const operations = [
      { op: 'getWorksheet' as const, sheet: { name: asked } },
      ...Array.from({ length: 256 }, () => ({
        op: 'readRange' as const,
        sheet: { name: asked },
        address: 'A1',
        values: true,
      })),
    ];
    const response = opened.host.execute({ operations });
    expect(response.ok).toBe(true);
    // Count the folds and the quote decodes of long text in the check alone.
    const counted = { folds: 0, decodes: 0 };
    const { toUpperCase, replaceAll } = String.prototype;
    String.prototype.toUpperCase = function (this: string) {
      if (this.length >= 1000) counted.folds += 1;
      return toUpperCase.call(this);
    };
    String.prototype.replaceAll = function (this: string, ...args: never[]) {
      if (this.length >= 1000) counted.decodes += 1;
      return (replaceAll as (...a: never[]) => string).apply(this, args);
    } as typeof replaceAll;
    let verdict: string;
    try {
      verdict = judgeAnswer(operations, response, undefined, knownWorksheets());
    } finally {
      String.prototype.toUpperCase = toUpperCase;
      String.prototype.replaceAll = replaceAll;
    }
    expect(verdict).toBe('fits');
    // The asked spelling and the answered name, once each; one quoted address text.
    expect(counted).toEqual({ folds: 2, decodes: 1 });
  });
});
