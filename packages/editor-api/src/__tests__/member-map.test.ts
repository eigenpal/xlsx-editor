/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The map of the existing members: each member that `compat/manifest.json` selects, run through
// the real runtime and host, with the requests and the operations that it costs. Then the
// supported modes, the lifetime of a run, a proxy, and a runtime, and the absence of events.
// Every refusal here costs no request, and each count is exact.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { openAutomationHost } from '@xlsx-editor.dev/core/automation';
import {
  ClientObject,
  Range,
  RequestContext,
  Workbook,
  Worksheet,
  WorksheetCollection,
  XlsxEditor,
  type XlsxEditorServerRuntime,
} from '../index.ts';
import { disposeProbes, probeRuntime } from './probe-host.ts';
import { expectRefusal, expectThrows, sampleWorkbook } from './support.ts';

afterEach(disposeProbes);

/** What one member gives, and the operation kinds of each request that it costs. */
interface MemberCase {
  readonly ops: readonly (readonly string[])[];
  readonly gives: unknown;
  readonly exercise: (runtime: XlsxEditorServerRuntime) => Promise<unknown>;
}

/** Run `body` in one run of `runtime`. */
const inRun =
  (body: (context: RequestContext) => Promise<unknown>) => (runtime: XlsxEditorServerRuntime) =>
    runtime.run(body);

const data = (context: RequestContext) => context.workbook.worksheets.getItem('Data');

/** Each selected member, by its manifest id. */
const MEMBERS: Readonly<Record<string, MemberCase>> = {
  run: { ops: [], gives: 1, exercise: (runtime) => runtime.run(async () => 1) },
  'RequestContext#workbook': {
    ops: [],
    gives: true,
    exercise: inRun(async (context) => {
      const workbook = context.workbook;
      await context.sync();
      return workbook === context.workbook && workbook instanceof Workbook;
    }),
  },
  'OfficeExtension.ClientRequestContext#load': {
    ops: [['getWorksheet', 'getWorksheet']],
    gives: 'Data',
    exercise: inRun(async (context) => {
      const sheet = data(context);
      context.load(sheet, 'name');
      await context.sync();
      return sheet.name;
    }),
  },
  'OfficeExtension.ClientRequestContext#sync': {
    ops: [['getWorksheet', 'writeValues']],
    gives: 'kept',
    exercise: inRun(async (context) => {
      data(context).getRange('G1').values = [[1]];
      return context.sync('kept');
    }),
  },
  'OfficeExtension.ClientObject#context': {
    ops: [],
    gives: true,
    exercise: inRun(async (context) => data(context).getRange('A1').context === context),
  },
  'OfficeExtension.ClientObject#isNullObject': {
    ops: [['getWorksheet', 'getWorksheet']],
    gives: [false, true],
    exercise: inRun(async (context) => {
      const found = context.workbook.worksheets.getItemOrNullObject('data');
      const missing = context.workbook.worksheets.getItemOrNullObject('Nope');
      await context.sync();
      return [found.isNullObject, missing.isNullObject];
    }),
  },
  'Workbook#worksheets': {
    ops: [],
    gives: true,
    exercise: inRun(async (context) => context.workbook.worksheets instanceof WorksheetCollection),
  },
  'WorksheetCollection#items': {
    ops: [['listWorksheets']],
    gives: ['Data', 'My Sheet', 'Hidden'],
    exercise: inRun(async (context) => {
      const sheets = context.workbook.worksheets.load('items/name');
      await context.sync();
      return sheets.items.map((sheet) => sheet.name);
    }),
  },
  'WorksheetCollection#getItem': {
    ops: [['getWorksheet', 'getWorksheet']],
    gives: 'Data',
    exercise: inRun(async (context) => {
      const sheet = context.workbook.worksheets.getItem('DATA').load('name');
      await context.sync();
      return sheet.name;
    }),
  },
  'WorksheetCollection#getItemOrNullObject': {
    ops: [['getWorksheet']],
    gives: true,
    exercise: inRun(async (context) => {
      const sheet = context.workbook.worksheets.getItemOrNullObject('Nope');
      await context.sync();
      return sheet.isNullObject;
    }),
  },
  'WorksheetCollection#getActiveWorksheet': {
    ops: [['getWorksheet', 'getWorksheet']],
    gives: 'Data',
    exercise: inRun(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet().load('name');
      await context.sync();
      return sheet.name;
    }),
  },
  'Worksheet#name': {
    ops: [['getWorksheet', 'getWorksheet']],
    gives: 'My Sheet',
    exercise: inRun(async (context) => {
      const sheet = context.workbook.worksheets.getItem('my sheet').load('name');
      await context.sync();
      return sheet.name;
    }),
  },
  'Worksheet#getRange': {
    ops: [['getWorksheet']],
    gives: true,
    exercise: inRun(async (context) => {
      const range = data(context).getRange('a1:$B$2');
      await context.sync();
      return range instanceof Range;
    }),
  },
  'Range#address': {
    ops: [['getWorksheet', 'readRange']],
    gives: "'My Sheet'!A1:B2",
    exercise: inRun(async (context) => {
      const range = context.workbook.worksheets
        .getItem('My Sheet')
        .getRange('b2:a1')
        .load('address');
      await context.sync();
      return range.address;
    }),
  },
  'Range#values': {
    ops: [['getWorksheet', 'readRange'], ['writeValues'], ['readRange']],
    gives: [[[42, 'shared text']], [[1, 'shared text']]],
    exercise: inRun(async (context) => {
      const range = data(context).getRange('A1:B1').load('values');
      await context.sync();
      const before = range.values;
      range.values = [[1, null]];
      await context.sync();
      range.load('values');
      await context.sync();
      return [before, range.values];
    }),
  },
  'Range#numberFormat': {
    ops: [['getWorksheet', 'readRange']],
    gives: [['0.00%'], ['mm-dd-yy']],
    exercise: inRun(async (context) => {
      const range = data(context).getRange('A2:A3').load('numberFormat');
      await context.sync();
      return range.numberFormat;
    }),
  },
};

/** The member ids that the manifest selects, as the conformance generator names them. */
function manifestMembers(): string[] {
  const manifest = JSON.parse(
    readFileSync(join(import.meta.dir, '../../compat/manifest.json'), 'utf8')
  ) as {
    symbols: Record<string, { namespace?: string; isFunction?: boolean; members: string[] }>;
  };
  return Object.entries(manifest.symbols).flatMap(([name, symbol]) => {
    const owner = symbol.namespace ? `${symbol.namespace}.${name}` : name;
    return symbol.isFunction ? [owner] : symbol.members.map((member) => `${owner}#${member}`);
  });
}

describe('the member map', () => {
  test('maps each member that the manifest selects, and no other', () => {
    expect(Object.keys(MEMBERS).sort()).toEqual(manifestMembers().sort());
  });

  for (const [id, member] of Object.entries(MEMBERS))
    test(`${id} gives its value with the requests that it costs`, async () => {
      const { runtime, counts } = probeRuntime(sampleWorkbook());
      expect(await member.exercise(runtime)).toEqual(member.gives);
      expect(counts.operations).toEqual(member.ops.map((ops) => [...ops]));
      expect(counts.refusals).toBe(0);
    });
});

describe('modes', () => {
  test('the entry offers a server runtime only, and a runtime states its capabilities', async () => {
    expect(Object.isFrozen(XlsxEditor)).toBe(true);
    expect(Object.keys(XlsxEditor)).toEqual(['createServer']);
    // A runtime over an editor in a page is outside the subset, so the types refuse it.
    // @ts-expect-error -- not offered
    expect(XlsxEditor.createBrowser).toBeUndefined();
    const runtime = await XlsxEditor.createServer(sampleWorkbook());
    expect(runtime.capabilities).toEqual({ document: true, save: true });
    expect(Object.isFrozen(runtime.capabilities)).toBe(true);
    runtime.dispose();
  });

  test('a host with no save refuses save with NotSupported, and never asks the host', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook(), { save: false });
    expect(runtime.capabilities.save).toBe(false);
    await expectRefusal(runtime.save(), 'NotSupported');
    expect(counts.saves).toBe(0);
  });
});

describe('lifetime', () => {
  test('a dispose during a run refuses the next sync before any request, and is final', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    await expectRefusal(
      runtime.run(async (context) => {
        data(context).getRange('G1').values = [[1]];
        runtime.dispose();
        await context.sync();
      }),
      'RuntimeDisposed'
    );
    runtime.dispose();
    await expectRefusal(
      runtime.run(async () => 1),
      'RuntimeDisposed'
    );
    await expectRefusal(runtime.save(), 'RuntimeDisposed');
    expect([counts.requests, counts.disposals, counts.saves]).toEqual([0, 1, 0]);
  });

  test('a context and a proxy outlive their run: what they hold stays, work refuses', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    const [context, range, sheet, missing] = await runtime.run(async (current) => {
      const found = data(current);
      const loaded = found.getRange('A1').load('values');
      const none = current.workbook.worksheets.getItemOrNullObject('Nope');
      await current.sync();
      return [current, loaded, found, none] as const;
    });
    expect(counts.requests).toBe(1);
    // Readable after the run: loaded values, `toJSON()`, `context`, and `isNullObject`.
    expect(range.values).toEqual([[42]]);
    expect(range.toJSON()).toEqual({ values: [[42]] });
    expect([range.context, sheet.context]).toEqual([context, context]);
    expect([range.isNullObject, sheet.isNullObject, missing.isNullObject]).toEqual([
      false,
      false,
      true,
    ]);
    expectThrows(() => sheet.getRange('A1'), 'InvalidObjectPath');
    expectThrows(() => range.address, 'InvalidObjectPath');
    expectThrows(() => range.load('values'), 'InvalidObjectPath');
    expectThrows(() => {
      range.values = [[1]];
    }, 'InvalidObjectPath');
    expectThrows(() => context.workbook, 'InvalidRequestContext');
    await expectRefusal(context.sync(), 'InvalidRequestContext');
    expect(counts.requests).toBe(1);
  });

  test('a callback that throws drops its queue: no request, and the workbook is unchanged', async () => {
    const { runtime, counts } = probeRuntime(sampleWorkbook());
    const failure = new Error('caller failure');
    let caught: unknown;
    try {
      await runtime.run(async (context) => {
        data(context).getRange('A1').values = [[1]];
        throw failure;
      });
    } catch (error) {
      caught = error;
    }
    expect(caught).toBe(failure);
    expect(counts.requests).toBe(0);
    const values = await runtime.run(async (context) => {
      const range = data(context).getRange('A1').load('values');
      await context.sync();
      return range.values;
    });
    expect(values).toEqual([[42]]);
  });
});

describe('events', () => {
  test('the subset has no event member, and the host has no listener to register', () => {
    // Events are outside the subset: no proxy offers an `on...` member, so no listener can
    // outlive a failed batch or a disposal. The host protocol has no subscription either.
    // `onLoad` is the internal hook of `load`, not an event.
    const types = [RequestContext, ClientObject, Workbook, WorksheetCollection, Worksheet, Range];
    const events = types.flatMap((type) =>
      Object.getOwnPropertyNames(type.prototype).filter(
        (name) => /^on[A-Z]/.test(name) && name !== 'onLoad'
      )
    );
    expect(events).toEqual([]);
    const opened = openAutomationHost(sampleWorkbook());
    if (!opened.ok) throw new Error('the workbook did not open');
    expect(Object.keys(opened.host).sort()).toEqual([
      'capabilities',
      'dispose',
      'execute',
      'revision',
      'save',
    ]);
    opened.host.dispose();
    expect(opened.host.execute({ operations: [{ op: 'listWorksheets' }] }).ok).toBe(false);
  });
});
