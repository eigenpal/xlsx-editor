/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The answer check of a sync, fourth set: names of one worksheet part that differ by case, and
// the cost and the retention of what a context knows. The work counts are the entries that the
// check visits in its maps and sets, so a pass over the answer for each lookup fails here.

import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { openAutomationHost, type AutomationOperation } from '@xlsx-editor.dev/core/automation';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import {
  forgetWorksheets,
  judgeAnswer,
  knownWorksheets,
  MAX_PENDING_NULLS,
} from '../runtime/response-check.ts';
import { hostValues, MISMATCH, outcomeOf, sheets } from './fault-support.ts';
import { disposeProbes, probeRuntime } from './probe-host.ts';

afterEach(disposeProbes);

/** Count each entry that a map, set, or array iterator gives while `run` runs. */
function visitsOf(run: () => void): number {
  let visits = 0;
  type Proto = Record<PropertyKey, (...args: unknown[]) => Iterator<unknown>>;
  const methods = ['keys', 'values', 'entries', Symbol.iterator] as const;
  const protos = [Map.prototype, Set.prototype, Array.prototype] as unknown as Proto[];
  const saved = protos.map((proto) => methods.map((method) => proto[method]!));
  protos.forEach((proto, p) =>
    methods.forEach((method, m) => {
      const original = saved[p]![m]!;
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
    })
  );
  try {
    run();
  } finally {
    protos.forEach((proto, p) => methods.forEach((method, m) => (proto[method] = saved[p]![m]!)));
  }
  return visits;
}

/** A host over `n` worksheets. */
function hostOf(names: readonly string[]) {
  const opened = openAutomationHost(
    buildXlsx({ sheets: names.map((name, at) => ({ name, rows: row(1, [c('A1', at + 1)]) })) })
  );
  if (!opened.ok) throw new Error('the workbook did not open');
  return opened.host;
}

describe('two names of one worksheet part that differ by case', () => {
  // `Data` and `DATA` are two entries of one part: one id, two names, so `data` finds none.
  const bytes = () =>
    buildXlsx({
      sheets: [{ name: 'Data', rows: row(1, [c('A1', 1)]) }],
      extraSheets: '<sheet name="DATA" sheetId="2" r:id="rId1"/>',
    });
  const DATA_PAIR = { id: '/xl/worksheets/sheet1.xml', name: 'Data' };

  for (const variant of ['same sync', 'later sync', 'listed'] as const)
    test(`a null answer that a fault turns into Data refuses: ${variant}`, async () => {
      for (const faulty of [false, true]) {
        let lookup = 0;
        const { runtime, host, counts } = probeRuntime(bytes(), {
          fault: (request, real) => {
            const response = real.execute(request);
            if (!faulty || !request.operations.some((op) => op.op === 'getWorksheet' && op.orNull))
              return response;
            lookup += 1;
            const results = [...response.results];
            results[results.length - 1] = { status: 'ok', value: DATA_PAIR };
            return { ...response, results };
          },
        });
        const seen = await runtime.run(async (context) => {
          if (variant === 'listed') sheets(context).load('items/name');
          sheets(context).getItem('Data');
          sheets(context).getItem('DATA');
          if (variant === 'later sync') await context.sync();
          const folded = sheets(context).getItemOrNullObject('data');
          const outcome = await outcomeOf(context.sync());
          if (outcome === 'ok' && !folded.isNullObject) folded.getRange('A1').values = [[72]];
          await context.sync();
          return [outcome, outcome === 'ok' && folded.isNullObject];
        });
        expect([variant, faulty, ...seen]).toEqual(
          faulty ? [variant, true, MISMATCH, false] : [variant, false, 'ok', true]
        );
        expect(hostValues(host, ['Data'])).toEqual([1]);
        // Two names prove the clean null: no list request.
        expect(counts.operations.filter((ops) => ops.join() === 'listWorksheets')).toEqual([]);
        expect(lookup).toBe(faulty ? 1 : 0);
      }
    });
});

describe('the cost of what a context knows', () => {
  test('N lookups of one name that folds to N worksheets visit entries linear in N', () => {
    // N names that differ only by case, and N lookups of one more spelling: each finds none.
    const spelling = (v: number) =>
      Array.from({ length: 10 }, (_, at) => (v & (1 << at) ? 'a' : 'A')).join('');
    for (const n of [64, 256])
      for (const mode of ['list in the answer', 'list known', 'pairs only'] as const) {
        const host = hostOf(Array.from({ length: n }, (_, at) => spelling(at)));
        const known = knownWorksheets();
        const list: AutomationOperation[] = [{ op: 'listWorksheets' }];
        if (mode === 'list known')
          expect(judgeAnswer(list, host.execute({ operations: list }), undefined, known)).toBe(
            'fits'
          );
        // With pairs only, two known spellings prove each null with no list.
        const pairs: AutomationOperation[] = Array.from({ length: n }, (_, at) => ({
          op: 'getWorksheet' as const,
          sheet: { name: spelling(at) },
        }));
        const lookups: AutomationOperation[] = [
          ...(mode === 'list in the answer' ? list : mode === 'pairs only' ? pairs : []),
          ...Array.from({ length: n }, () => ({
            op: 'getWorksheet' as const,
            sheet: { name: spelling(512) },
            orNull: true,
          })),
        ];
        const response = host.execute({ operations: lookups });
        let verdict = '';
        const visits = visitsOf(() => {
          verdict = judgeAnswer(lookups, response, 0, known);
        });
        expect([n, mode, verdict, visits <= 32 * n]).toEqual([n, mode, 'fits', true]);
      }
  });

  test('N syncs of a new miss and the same list recheck no miss and keep none', () => {
    // A list of 64 worksheets: a list that each sync made new would cost 64 visits a sync.
    const host = hostOf(Array.from({ length: 64 }, (_, at) => `Sheet${at}`));
    for (const n of [16, 256]) {
      const known = knownWorksheets();
      let visits = 0;
      for (let at = 0; at < n; at += 1) {
        const operations: AutomationOperation[] = [
          { op: 'getWorksheet', sheet: { name: `missing${at}` }, orNull: true },
          { op: 'listWorksheets' },
        ];
        const response = host.execute({ operations });
        visits += visitsOf(() => {
          expect(judgeAnswer(operations, response, 0, known)).toBe('fits');
        });
      }
      // The first list decides each miss, so none is kept, and a later equal list is that list.
      expect([n, known.nulls.size, visits <= 16 * n + 32 * 64]).toEqual([n, 0, true]);
    }
  });

  test('misses kept before a list are decided by it, and then forgotten', () => {
    const host = hostOf(['Only']);
    const known = knownWorksheets();
    for (const name of ['missing1', 'missing2', 'missing3']) {
      const operations: AutomationOperation[] = [
        { op: 'getWorksheet', sheet: { name }, orNull: true },
      ];
      expect(judgeAnswer(operations, host.execute({ operations }), 0, known)).toBe('fits');
    }
    expect(known.nulls.size).toBe(3);
    const list: AutomationOperation[] = [{ op: 'listWorksheets' }];
    expect(judgeAnswer(list, host.execute({ operations: list }), 0, known)).toBe('fits');
    expect(known.nulls.size).toBe(0);
  });

  test('misses with no list stop at the cap: one list decides them, and later misses keep none', async () => {
    const { runtime, counts } = probeRuntime(buildXlsx({ sheets: [{ name: 'Only', rows: '' }] }));
    const seen = await runtime.run(async (context) => {
      let missing = 0;
      for (let at = 0; at < MAX_PENDING_NULLS + 10; at += 1) {
        const lookup = sheets(context).getItemOrNullObject(`missing${at}`);
        await context.sync();
        if (lookup.isNullObject) missing += 1;
      }
      return missing;
    });
    expect(seen).toBe(MAX_PENDING_NULLS + 10);
    // One list, at the cap; after it, the list decides each miss.
    const lists = counts.operations.filter((ops) => ops.join() === 'listWorksheets').length;
    expect(lists).toBe(1);
  });

  test('the list threshold counts a repeated name once in each set', async () => {
    const { runtime, counts } = probeRuntime(onlyWorkbook());
    await runtime.run(async (context) => {
      const lists = () => counts.operations.filter((ops) => ops.join() === 'listWorksheets').length;
      const miss = (id: number) => sheets(context).getItemOrNullObject(`missing${id}`);
      for (let at = 0; at < MAX_PENDING_NULLS; at += 1) miss(0);
      await context.sync();
      expect(lists()).toBe(0);
      for (let at = 0; at < MAX_PENDING_NULLS / 2; at += 1) miss(at);
      await context.sync();
      expect(lists()).toBe(0);
      for (let at = 0; at < MAX_PENDING_NULLS / 2; at += 1) miss(at);
      await context.sync();
      expect(lists()).toBe(1);
      miss(MAX_PENDING_NULLS);
      await context.sync();
      expect(lists()).toBe(1);
    });
  });

  test('the end of a run clears what its context knew', async () => {
    const { runtime } = probeRuntime(onlyWorkbook());
    const clear = spyOn(Map.prototype, 'clear');
    let atEnd = 0;
    try {
      const kept = await runtime.run(async (context) => {
        const list = sheets(context).load('items/name');
        sheets(context).getItemOrNullObject('Nope');
        await context.sync();
        atEnd = clear.mock.calls.length;
        return list.items[0]!;
      });
      // The names, ids, and folded names of the context: three maps cleared at the end.
      expect(clear.mock.calls.length - atEnd).toBeGreaterThanOrEqual(3);
      expect(kept.name).toBe('Only');
    } finally {
      clear.mockRestore();
    }
    const known = knownWorksheets();
    const host = hostOf(['Only']);
    const operations: AutomationOperation[] = [{ op: 'listWorksheets' }];
    judgeAnswer(operations, host.execute({ operations }), undefined, known);
    forgetWorksheets(known);
    expect([
      known.names.size,
      known.ids.size,
      known.keys.size,
      known.nulls.size,
      known.list,
    ]).toEqual([0, 0, 0, 0, undefined]);
  });
});

/** A workbook with the one worksheet `Only`. */
function onlyWorkbook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'Only', rows: '' }] });
}
