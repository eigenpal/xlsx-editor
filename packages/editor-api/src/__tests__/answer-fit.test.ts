/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The answer check of a sync (`runtime/response-check.ts`), against faulty transports between
// the real runtime and the real host. Each answer that does not fit its operations refuses with
// `GeneralException` (`sync.response-mismatch`) and fills no proxy, and a later write through a
// proxy of that sync goes to the right worksheet. Answers that fit still pass: a name in another
// letter case, a quoted name, two `x:sheet` entries of one worksheet part, and the active
// worksheet. An answer that fits but belongs to an earlier batch is not detectable here: the
// last case shows that limit, and the value check of `batch.order` finds it.

import { afterEach, describe, expect, test } from 'bun:test';
import type { AutomationBatchResponse } from '@xlsx-editor.dev/core/automation';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import {
  hostValues,
  loaded,
  MISMATCH,
  onRequest,
  outcomeOf,
  patchValue,
  sheets,
  swap,
} from './fault-support.ts';
import { disposeProbes, probeRuntime, type ProbeFault } from './probe-host.ts';
import { sampleWorkbook } from './support.ts';

afterEach(disposeProbes);

describe('worksheet identity', () => {
  test('swapped worksheet answers refuse, and a later write goes to its own worksheet', async () => {
    // Operations: getWorksheet and its name load for Data, then the same for My Sheet.
    const { runtime, host } = probeRuntime(sampleWorkbook(), { fault: onRequest(1, swap(0, 2)) });
    const seen = await runtime.run(async (context) => {
      const data = sheets(context).getItem('Data').load('name');
      const other = sheets(context).getItem('My Sheet').load('name');
      const first = await outcomeOf(context.sync());
      const filled = [loaded(() => data.name), loaded(() => other.name)];
      data.getRange('A1').values = [[72]];
      return [first, filled, await outcomeOf(context.sync())];
    });
    expect(seen).toEqual([MISMATCH, [false, false], 'ok']);
    expect(hostValues(host)).toEqual([72, 'x']);
  });

  test('swapped reads of two worksheets refuse by the worksheet of each address', async () => {
    // Operations: getWorksheet and readRange for Data, then the same for My Sheet.
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: onRequest(1, swap(1, 3)) });
    const seen = await runtime.run(async (context) => {
      const a = sheets(context).getItem('Data').getRange('A1').load('values');
      const b = sheets(context).getItem('My Sheet').getRange('A1').load('values');
      return [await outcomeOf(context.sync()), loaded(() => a.values), loaded(() => b.values)];
    });
    expect(seen).toEqual([MISMATCH, false, false]);
  });

  test('retained proxies refuse swapped reads and swapped worksheet answers by id', async () => {
    for (const load of ['values', 'name'] as const) {
      // The first request finds both worksheets. The second addresses them by id.
      const { runtime, host } = probeRuntime(sampleWorkbook(), {
        fault: onRequest(2, swap(0, 1)),
      });
      const seen = await runtime.run(async (context) => {
        const data = sheets(context).getItem('Data');
        const other = sheets(context).getItem('My Sheet');
        await context.sync();
        const targets =
          load === 'values'
            ? [data.getRange('A1').load('values'), other.getRange('A1').load('values')]
            : [data.load('name'), other.load('name')];
        const second = await outcomeOf(context.sync());
        data.getRange('A1').values = [[72]];
        return [second, await outcomeOf(context.sync()), targets.length];
      });
      expect(seen).toEqual([MISMATCH, 'ok', 2]);
      expect(hostValues(host)).toEqual([72, 'x']);
    }
  });

  test('listed proxies refuse swapped reads', async () => {
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: onRequest(2, swap(0, 1)) });
    const seen = await runtime.run(async (context) => {
      const list = sheets(context).load('items/name');
      await context.sync();
      list.items[0]!.getRange('A1').load('values');
      list.items[1]!.getRange('A1').load('values');
      return outcomeOf(context.sync());
    });
    expect(seen).toBe(MISMATCH);
  });

  test('a name in another letter case refuses when the context knows the exact name', async () => {
    const renamed = onRequest(2, patchValue(0, { name: 'DATA' }));
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: renamed });
    const seen = await runtime.run(async (context) => {
      sheets(context).load('items/name');
      await context.sync();
      sheets(context).getItem('Data').load('name');
      return outcomeOf(context.sync());
    });
    expect(seen).toBe(MISMATCH);
  });

  test('an active worksheet answer swapped with a named one refuses', async () => {
    // Operations: getWorksheet and its name load for the active one, then for My Sheet.
    const { runtime } = probeRuntime(sampleWorkbook(), { fault: onRequest(1, swap(0, 2)) });
    const seen = await runtime.run(async (context) => {
      sheets(context).getActiveWorksheet().load('name');
      sheets(context).getItem('My Sheet').load('name');
      return outcomeOf(context.sync());
    });
    expect(seen).toBe(MISMATCH);
  });

  test('answers that fit still pass: case, quotes, two entries of one part, active', async () => {
    const bytes = buildXlsx({
      sheets: [
        { name: "O'Brien", rows: row(1, [c('A1', 1)]) },
        { name: 'Two', rows: row(1, [c('A1', 2)]) },
      ],
      // A second `x:sheet` entry of the part of `Two`.
      extraSheets: '<sheet name="Alias" sheetId="9" r:id="rId2"/>',
      activeTab: 1,
    });
    const { runtime, counts } = probeRuntime(bytes);
    const seen = await runtime.run(async (context) => {
      const quoted = sheets(context).getItem("o'brien").getRange('A1').load('address,values');
      const alias = sheets(context).getItem('Alias').load('name');
      const active = sheets(context).getActiveWorksheet();
      const activeRange = active.getRange('A1').load('address,values');
      active.load('name');
      await context.sync();
      // By id: the read of the part of `Alias` names its first entry, `Two`.
      const byId = alias.getRange('A1').load('address,values');
      const list = sheets(context).load('items/name');
      await context.sync();
      return [
        quoted.address,
        quoted.values,
        alias.name,
        activeRange.address,
        active.name,
        byId.address,
        byId.values,
        list.items.map((sheet) => sheet.name),
      ];
    });
    expect(seen).toEqual([
      "'O''Brien'!A1",
      [[1]],
      'Alias',
      'Two!A1',
      'Two',
      'Two!A1',
      [[2]],
      ["O'Brien", 'Two', 'Alias'],
    ]);
    expect(counts.refusals).toBe(0);
  });
});

describe('malformed answers', () => {
  // Operations of each case: getWorksheet, then readRange of values and number formats.
  const cases: Record<string, (response: AutomationBatchResponse) => unknown> = {
    'a missing result': (response) => {
      const results = [...response.results];
      delete results[1];
      return { ...response, results };
    },
    'a short list': (response) => ({ ...response, results: response.results.slice(0, 1) }),
    'a row with a hole': patchValue(1, { values: Array.from({ length: 1 }, () => new Array(1)) }),
    'a missing row': patchValue(1, { values: new Array(1) }),
    'an object as a value': patchValue(1, { values: [[{ value: 1 }]] }),
    'a number that is not finite': patchValue(1, { values: [[Number.NaN]] }),
    'a number as a format code': patchValue(1, { numberFormat: [[0]] }),
    'an address with no worksheet': patchValue(1, { address: 'A1' }),
    'an address of other cells': patchValue(1, { address: 'Data!A2' }),
    'a revision that is not a number': (response) => ({ ...response, revision: Number.NaN }),
    'a negative revision': (response) => ({ ...response, revision: -1 }),
    'a fractional revision': (response) => ({ ...response, revision: 0.5 }),
    'a result list that is not an array': (response) => ({ ...response, results: {} }),
    'no answer': () => null,
    'a refusal with no error': (response) => ({
      ...response,
      ok: false,
      results: [{ status: 'error' }, { status: 'skipped' }],
    }),
    'a refusal of no operation': (response) => ({ ...response, ok: false }),
  };

  for (const [name, change] of Object.entries(cases))
    test(`${name} refuses and fills no proxy`, async () => {
      const { runtime } = probeRuntime(sampleWorkbook(), { fault: onRequest(1, change) });
      const seen = await runtime.run(async (context) => {
        const range = sheets(context).getItem('Data').getRange('A1').load('values,numberFormat');
        return [await outcomeOf(context.sync()), loaded(() => range.values)];
      });
      expect(seen).toEqual([MISMATCH, false]);
    });

  test('a refusal code that is a property name of an object maps to GeneralException', async () => {
    const fault = onRequest(1, (response) => ({
      ...response,
      ok: false,
      results: [
        { status: 'error', error: { code: '__proto__', message: 'm' } },
        { status: 'skipped' },
      ],
    }));
    const { runtime } = probeRuntime(sampleWorkbook(), { fault });
    const seen = await runtime.run(async (context) => {
      sheets(context).getItem('Data').getRange('A1').load('values');
      return outcomeOf(context.sync());
    });
    expect(seen).toBe('GeneralException -');
  });
});

describe('the limit of the check', () => {
  test('an earlier answer that fits is not detectable here; its value shows it', async () => {
    // Sync 1 reads A1 (42) before its own write of 72. Sync 2 reads A1 again, and the transport
    // gives back the answer of the first read at the revision of sync 1, which fits sync 2.
    let saved: AutomationBatchResponse | undefined;
    let count = 0;
    const replay: ProbeFault = (request, host) => {
      count += 1;
      const response = host.execute(request);
      if (count === 1) saved = response;
      if (count !== 2 || !saved) return response;
      return { ok: true, results: [saved.results[1]!], revision: saved.revision, changed: false };
    };
    for (const fault of [undefined, replay]) {
      count = 0;
      const { runtime, host } = probeRuntime(sampleWorkbook(), fault ? { fault } : {});
      const second = await runtime.run(async (context) => {
        const range = sheets(context).getItem('Data').getRange('A1').load('values');
        range.values = [[72]];
        await context.sync();
        range.load('values');
        await context.sync();
        return range.values;
      });
      expect(hostValues(host)[0]).toBe(72);
      // The runtime accepts the replay. A check of the value against the write finds it.
      expect(second).toEqual(fault ? [[42]] : [[72]]);
    }
  });
});
