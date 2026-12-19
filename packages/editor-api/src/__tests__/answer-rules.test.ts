/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The answer check of a sync, third set: one case for each rule of a match without letter case,
// of a null lookup over more than one sync, and of the answer envelope (`changed`, the revision,
// and a refusal). Each fault changes one answer of the real host; the clean answer of each case
// passes, so no rule refuses a supported success or null.

import { afterEach, describe, expect, test } from 'bun:test';
import type { AutomationBatchResponse } from '@xlsx-editor.dev/core/automation';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { hostValues, MISMATCH, onRequest, outcomeOf, sheets } from './fault-support.ts';
import { disposeProbes, probeRuntime } from './probe-host.ts';
import { sampleWorkbook } from './support.ts';

afterEach(disposeProbes);

/** `Data` (A1 = 1) and `DATA` (A1 = 2): two names that differ only by case. */
const twoCases = () =>
  buildXlsx({
    sheets: [
      { name: 'Data', rows: row(1, [c('A1', 1)]) },
      { name: 'DATA', rows: row(1, [c('A1', 2)]) },
    ],
  });

/** The answer with its last result set to `value`. */
const lastIs =
  (value: unknown) =>
  (response: AutomationBatchResponse): AutomationBatchResponse => {
    const results = [...response.results];
    results[results.length - 1] = { status: 'ok', value: value as never };
    return { ...response, results };
  };

const DATA_PAIR = { id: '/xl/worksheets/sheet1.xml', name: 'Data' };

describe('a match without letter case', () => {
  test('refuses when two worksheets of the answer have the folded name', async () => {
    for (const fault of [undefined, onRequest(1, lastIs(DATA_PAIR))]) {
      const { runtime, host } = probeRuntime(twoCases(), fault ? { fault } : {});
      const seen = await runtime.run(async (context) => {
        sheets(context).getItem('Data');
        sheets(context).getItem('DATA');
        const folded = sheets(context).getItemOrNullObject('data');
        const outcome = await outcomeOf(context.sync());
        if (outcome === 'ok' && !folded.isNullObject) folded.getRange('A1').values = [[72]];
        await context.sync();
        return outcome;
      });
      expect(seen).toBe(fault ? MISMATCH : 'ok');
      expect(hostValues(host, ['Data', 'DATA'])).toEqual([1, 2]);
    }
  });

  test('refuses when the list shows two entries of the folded name for one id', async () => {
    // `Two` and `TWO` name one part: one id, two entries, so the host finds none for `two`.
    const bytes = buildXlsx({
      sheets: [{ name: 'Two', rows: '' }],
      extraSheets: '<sheet name="TWO" sheetId="9" r:id="rId1"/>',
    });
    const pair = { id: '/xl/worksheets/sheet1.xml', name: 'Two' };
    for (const fault of [undefined, onRequest(2, lastIs(pair))]) {
      const { runtime } = probeRuntime(bytes, fault ? { fault } : {});
      const seen = await runtime.run(async (context) => {
        sheets(context).load('items/name');
        await context.sync();
        const folded = sheets(context).getItemOrNullObject('two');
        const outcome = await outcomeOf(context.sync());
        return [outcome, outcome === 'ok' && folded.isNullObject];
      });
      expect(seen).toEqual(fault ? [MISMATCH, false] : ['ok', true]);
    }
  });

  test('two worksheets of the folded name prove a null with no list request', async () => {
    const { runtime, counts } = probeRuntime(twoCases());
    const seen = await runtime.run(async (context) => {
      sheets(context).getItem('Data');
      sheets(context).getItem('DATA');
      const folded = sheets(context).getItemOrNullObject('data');
      await context.sync();
      return folded.isNullObject;
    });
    expect(seen).toBe(true);
    expect(counts.operations).toEqual([['getWorksheet', 'getWorksheet', 'getWorksheet']]);
  });
});

describe('a null lookup over more than one sync', () => {
  test('a name that found no worksheet finds none later', async () => {
    // The fault hides Data in the first sync; the clean second answer then contradicts it.
    const { runtime, host } = probeRuntime(twoCases(), { fault: onRequest(1, lastIs(null)) });
    const seen = await runtime.run(async (context) => {
      const first = sheets(context).getItemOrNullObject('Data');
      const before = await outcomeOf(context.sync());
      const again = sheets(context).getItemOrNullObject('Data');
      const after = await outcomeOf(context.sync());
      if (after === 'ok' && !again.isNullObject) again.getRange('A1').values = [[72]];
      await context.sync();
      return [before, first.isNullObject, after];
    });
    expect(seen).toEqual(['ok', true, MISMATCH]);
    expect(hostValues(host, ['Data', 'DATA'])).toEqual([1, 2]);
  });

  test('a new list checks each earlier null again', async () => {
    const { runtime } = probeRuntime(twoCases(), { fault: onRequest(1, lastIs(null)) });
    const seen = await runtime.run(async (context) => {
      sheets(context).getItemOrNullObject('Data');
      const before = await outcomeOf(context.sync());
      sheets(context).load('items/name');
      return [before, await outcomeOf(context.sync())];
    });
    expect(seen).toEqual(['ok', MISMATCH]);
  });

  test('a true null stays a null, and a later list agrees', async () => {
    const { runtime } = probeRuntime(twoCases());
    const seen = await runtime.run(async (context) => {
      const first = sheets(context).getItemOrNullObject('Nope');
      await context.sync();
      const again = sheets(context).getItemOrNullObject('Nope');
      const list = sheets(context).load('items/name');
      await context.sync();
      return [first.isNullObject, again.isNullObject, list.items.length];
    });
    expect(seen).toEqual([true, true, 2]);
  });
});

describe('the answer envelope', () => {
  /** Run a read sync, then a write of 72 to Data!A1, with the answer of request `n` changed. */
  async function readThenWrite(n: number, change: (response: AutomationBatchResponse) => unknown) {
    const { runtime, host } = probeRuntime(sampleWorkbook(), { fault: onRequest(n, change) });
    const seen = await runtime.run(async (context) => {
      const data = sheets(context).getItem('Data');
      data.getRange('A1').load('values');
      const first = await outcomeOf(context.sync());
      data.getRange('A1').values = [[72]];
      return [first, await outcomeOf(context.sync())];
    });
    return [...seen, hostValues(host)[0]];
  }

  test('a clean read and write pass', async () => {
    expect(await readThenWrite(3, (response) => response)).toEqual(['ok', 'ok', 72]);
  });

  test('changed that is not a boolean, or true for a read, refuses', async () => {
    const noFlag = (response: AutomationBatchResponse) => {
      const copy: Record<string, unknown> = { ...response };
      delete copy.changed;
      return copy;
    };
    expect(await readThenWrite(1, noFlag)).toEqual([MISMATCH, 'ok', 72]);
    expect(await readThenWrite(1, (response) => ({ ...response, changed: true }))).toEqual([
      MISMATCH,
      'ok',
      72,
    ]);
  });

  test('a change with no new revision refuses, and says that the write can have applied', async () => {
    // The read sync is at revision 0. The write answers changed at revision 0, not 1.
    expect(
      await readThenWrite(2, (response) => ({ ...response, revision: response.revision - 1 }))
    ).toEqual(['ok', MISMATCH, 72]);
  });

  test('a refusal with an older revision, or with no message, refuses as a mismatch', async () => {
    /** Write 71, then a write through a missing worksheet, with its refusal changed. */
    async function refused(change: (response: AutomationBatchResponse) => unknown) {
      const { runtime } = probeRuntime(sampleWorkbook(), { fault: onRequest(2, change) });
      return runtime.run(async (context) => {
        sheets(context).getItem('Data').getRange('A1').values = [[71]];
        await context.sync();
        sheets(context).getItem('Nope').getRange('A1').values = [[72]];
        return outcomeOf(context.sync());
      });
    }
    expect(await refused((response) => response)).toBe('ItemNotFound read.worksheet-not-found');
    expect(await refused((response) => ({ ...response, revision: 0 }))).toBe(MISMATCH);
    expect(
      await refused((response) => ({
        ...response,
        results: response.results.map((result) =>
          result.status === 'error'
            ? { status: 'error', error: { code: result.error.code } }
            : result
        ),
      }))
    ).toBe(MISMATCH);
  });
});
