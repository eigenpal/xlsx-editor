/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The binding's own rules against a trusted fake facade: the checked publication of a delivered
// calculation, bounded retries on the host timer, cancellation, the failure map, and the checks
// of the caller's generation, sheet map and calculation mode.
import { describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { scanImports } from '../../../../core/src/__tests__/import-scan.ts';
import type { CalculationAccessResult } from '../../workbook-access/types';
import {
  bindWorkbookConnection,
  type BindingFacade,
  type DeliveredPublication,
  type WorkbookConnectionOptions,
} from '../binding/binding';
import type { BridgeHostMessage } from '../contract';
import { FakeAccess, GEN, HANDLE, ManualScheduler, TOKEN } from './harness';

const delivered = (over: Partial<DeliveredPublication> = {}): DeliveredPublication => ({
  revision: 1,
  resultSequence: 3,
  generation: GEN,
  run: 'incremental' as DeliveredPublication['run'],
  counts: {} as DeliveredPublication['counts'],
  diagnostic: null,
  joined: false,
  writerToken: 9,
  ...over,
});

function bound(
  answers: (CalculationAccessResult | ((input: unknown) => Promise<CalculationAccessResult>))[],
  over: Partial<WorkbookConnectionOptions> = {}
) {
  const access = new FakeAccess();
  const inputs: Record<string, unknown>[] = [];
  const facade: BindingFacade = {
    read: (h, t, q) => access.read(h as typeof HANDLE, t, q as never) as never,
    write: (h, t, b) => access.write(h as typeof HANDLE, t, b as Uint8Array) as never,
    calculate: async (_h, _t, input) => {
      inputs.push(input as Record<string, unknown>);
      const next = answers.shift() ?? { ok: false, failure: 'busy', stage: 'execution' };
      return typeof next === 'function' ? next(input) : next;
    },
  };
  const scheduler = new ManualScheduler();
  const sent: BridgeHostMessage[] = [];
  const c = bindWorkbookConnection({
    edits: facade,
    handle: HANDLE,
    generation: GEN,
    revision: 1,
    sheets: ['Items', 'Other'],
    mode: 'manual',
    grant: () => TOKEN,
    send: (m) => sent.push(m),
    scheduler,
    ...over,
  });
  const calculate = async (scope: object = { kind: 'workbook' }) => {
    c.bridge.receive({ kind: 'calculate', generation: GEN, revision: 1, scope });
    await c.bridge.settled();
  };
  const states = () =>
    sent.flatMap((m) =>
      m.kind === 'calculation' ? [[m.state, ...(m.reason ? [m.reason] : [])].join(':')] : []
    );
  return { access, inputs, scheduler, sent, c, calculate, states };
}

const fail = (failure: string): CalculationAccessResult =>
  ({ ok: false, failure, stage: 'execution' }) as CalculationAccessResult;

describe('the explicit calculation of the binding', () => {
  test('a checked publication becomes the current result; reads then name it', async () => {
    const b = bound([{ ok: true, value: delivered() }]);
    await b.calculate({ kind: 'sheet', sheet: 'Other' });
    expect(b.inputs).toEqual([
      {
        revision: 1,
        job: 'explicit',
        mode: 'manual',
        scope: { kind: 'sheet', sheet: 1, allFormulas: false },
        signal: expect.any(AbortSignal),
      },
    ]);
    expect(b.states()).toEqual(['queued', 'calculating', 'current']);
    b.access.served.set(1, { generation: 3, writerToken: 9 });
    b.c.bridge.receive({
      kind: 'view',
      generation: GEN,
      revision: 1,
      viewId: 1,
      sheet: 'Items',
      range: { top: 0, left: 0, bottom: 3, right: 3 },
      credit: 4,
    });
    await b.c.bridge.settled();
    expect(b.access.reads.map((q) => [q.generation, q.writerToken])).toEqual([[3, 9]]);
    expect(b.sent.at(-1)).toMatchObject({ kind: 'page', last: true });
  });

  test('a publication that does not serve the request is refused, never guessed', async () => {
    for (const bad of [
      delivered({ writerToken: undefined }),
      delivered({ writerToken: 0 }),
      delivered({ revision: 2 }),
      delivered({ generation: 'f'.repeat(32) }),
      delivered({ resultSequence: 0 }),
    ]) {
      const b = bound([{ ok: true, value: bad }]);
      await b.calculate();
      expect(b.states().at(-1)).toMatch(/^(unsupported|failed):unavailable$/);
    }
    const missing = bound([{ ok: true, value: delivered({ writerToken: undefined }) }]);
    await missing.calculate();
    expect(missing.c.counters()).toMatchObject({ unpublished: 1, calculationRefusals: 1 });
  });

  test('a transient refusal is retried on the host timer, a bounded number of times', async () => {
    const b = bound([fail('busy'), fail('document-busy'), { ok: true, value: delivered() }]);
    await b.calculate();
    expect(b.inputs.length).toBe(1);
    b.scheduler.advance(250);
    await b.c.bridge.settled();
    expect(b.inputs.length).toBe(2);
    b.scheduler.advance(500);
    await b.c.bridge.settled();
    expect(b.inputs.length).toBe(3);
    expect(b.states()).toEqual(['queued', 'calculating', 'current']);
    expect(b.c.counters().calculationRetries).toBe(2);
    const k = bound([fail('busy'), fail('busy'), fail('busy')]);
    await k.calculate();
    k.scheduler.advance(250);
    await k.c.bridge.settled();
    k.scheduler.advance(500);
    await k.c.bridge.settled();
    expect(k.inputs.length).toBe(3);
    expect(k.states().at(-1)).toBe('failed:busy');
  });

  test('the failure map: stale, cancelled, unsupported and forbidden', async () => {
    const cases: [string, string][] = [
      ['stale-revision', 'stale'],
      ['preempted', 'stale'],
      ['cancelled', 'cancelled'],
      ['calculation-refused', 'unsupported:unavailable'],
      ['calculation-unavailable', 'unsupported:unavailable'],
      ['calculation-failed', 'failed:unavailable'],
      ['operation-not-granted', 'failed:forbidden'],
      ['cpu-budget', 'failed:limits'],
    ];
    for (const [failure, state] of cases) {
      const b = bound([fail(failure)]);
      await b.calculate();
      // A stale or cancelled run of the current revision still reports its state.
      expect([failure, b.states().at(-1)]).toEqual([failure, state]);
    }
  });

  test('a work limit has its own reason, on a stopped run and on a partial result', async () => {
    const stopped = bound([
      { ...fail('calculation-failed'), calculation: 'work-limit' } as CalculationAccessResult,
    ]);
    await stopped.calculate();
    expect(stopped.states().at(-1)).toBe('failed:limits');
    const other = bound([
      { ...fail('calculation-failed'), calculation: 'invalid-source' } as CalculationAccessResult,
    ]);
    await other.calculate();
    expect(other.states().at(-1)).toBe('failed:unavailable');
    const partial = bound([{ ok: true, value: delivered({ diagnostic: 'work-limit' }) }]);
    await partial.calculate();
    expect(partial.states().at(-1)).toBe('current:limits');
    const text = bound([{ ok: true, value: delivered({ diagnostic: 'text-conversion' }) }]);
    const hello = { kind: 'hello', generation: GEN, lastRequestId: 0 };
    text.c.bridge.receive({ ...hello, textConversion: true });
    await text.calculate();
    expect(text.states().at(-1)).toBe('current:text-conversion');
    text.c.bridge.channelDown();
    text.c.bridge.channelUp();
    text.c.bridge.receive(hello);
    await text.c.bridge.settled();
    expect(text.sent.at(-1)).toMatchObject({ kind: 'opened', calculation: 'current' });
    expect(text.sent.at(-1)).not.toHaveProperty('calculationReason');
    text.c.bridge.receive({ ...hello, textConversion: true });
    await text.c.bridge.settled();
    expect(text.sent.at(-1)).toMatchObject({
      kind: 'opened',
      calculationReason: 'text-conversion',
    });
    const older = bound([{ ok: true, value: delivered({ diagnostic: 'text-conversion' }) }]);
    older.c.bridge.receive(hello);
    await older.calculate();
    expect(older.states().at(-1)).toBe('current');
    // Another diagnostic, also an unknown one, adds no reason and never hides the result.
    for (const diagnostic of [
      'unsupported-formula',
      '<b>work-limit</b>',
      'text-conversion: A2',
      7,
      null,
    ]) {
      const b = bound([{ ok: true, value: delivered({ diagnostic: diagnostic as never }) }]);
      await b.calculate();
      expect(b.states().at(-1)).toBe('current');
    }
  });

  test('an edit cancels the run: the abort reaches the facade call and ends a retry wait', async () => {
    let signal: AbortSignal | undefined;
    const b = bound([
      (input) => {
        signal = (input as { signal: AbortSignal }).signal;
        return Promise.resolve(fail('busy'));
      },
    ]);
    await b.calculate();
    expect(b.scheduler.pending).toBe(1);
    b.c.bridge.receive({
      kind: 'command',
      generation: GEN,
      requestId: 1,
      baseRevision: 1,
      command: { kind: 'undo' },
    });
    await b.c.bridge.settled();
    expect(signal?.aborted).toBe(true);
    expect(b.scheduler.pending).toBe(0);
    expect(b.inputs.length).toBe(1);
  });

  test('dispose ends every wait and the bridge', async () => {
    const b = bound([fail('busy')]);
    await b.calculate();
    expect(b.scheduler.pending).toBe(1);
    b.c.dispose();
    expect(b.scheduler.pending).toBe(0);
    await b.calculate();
    expect(b.inputs.length).toBe(1);
  });

  test('a lost grant during a calculation reports a refusal and reaches no facade', async () => {
    let grant: string | null = TOKEN;
    const b = bound([fail('busy')], { grant: () => grant });
    await b.calculate();
    grant = null;
    b.scheduler.advance(250);
    await b.c.bridge.settled();
    expect(b.inputs.length).toBe(1);
    expect(b.sent.at(-1)).toEqual({ kind: 'denied', code: 'unauthorized' });
    await b.calculate();
    expect(b.inputs).toHaveLength(1);
  });

  test('a grant that ends during calculation stops later requests on that connection', async () => {
    for (const code of ['expired', 'revoked'] as const) {
      const b = bound([fail(code)]);
      await b.calculate();
      expect(b.sent.at(-1)).toEqual({ kind: 'denied', code });
      const count = b.sent.length;
      await b.calculate();
      expect(b.inputs).toHaveLength(1);
      expect(b.sent).toHaveLength(count);
      expect(b.scheduler.pending).toBe(0);
    }
  });
});

describe('the caller options', () => {
  const base = (over: Partial<WorkbookConnectionOptions>) => () =>
    bound([], over as Partial<WorkbookConnectionOptions>);

  test('the generation must be the handle generation, a 32-digit writer generation', () => {
    expect(base({ generation: 'f'.repeat(32) })).toThrow('connection generation');
    expect(base({ handle: { ...HANDLE, generation: 'short' }, generation: 'short' })).toThrow(
      'connection generation'
    );
  });

  test('the sheet map names each sheet once and matches the summary', () => {
    expect(base({ sheets: [] })).toThrow('connection sheets');
    expect(base({ sheets: ['Items', 'items'] })).toThrow('connection sheets');
    expect(base({ sheets: ['Items', ''] })).toThrow('connection sheets');
    expect(base({ sheets: ['Items'], summary: { sheets: 2 } })).toThrow('connection sheets');
    expect(base({ sheets: ['Items', 'Other'], summary: { sheets: 2 } })).not.toThrow();
  });

  test('the mode is an ST_CalcMode; limits only go down', () => {
    expect(base({ mode: 'automatic' as never })).toThrow('connection mode');
    expect(base({ bindingLimits: { calculationRetries: 3 } })).toThrow('binding limits');
    expect(base({ bindingLimits: { unknown: 1 } as never })).toThrow('binding limits');
    expect(base({ bindingLimits: { calculationRetries: 0 } })).not.toThrow();
  });
});

describe('the module graph of the binding', () => {
  test('its runtime imports stay in the connection modules: no facade, evaluator or core code', () => {
    const SRC = join(import.meta.dir, '../..');
    const seen = new Set<string>();
    const external = new Set<string>();
    const visit = (file: string) => {
      const name = relative(SRC, file);
      if (seen.has(name)) return;
      seen.add(name);
      for (const found of scanImports(file, readFileSync(file, 'utf8'))) {
        if (found.typeOnly || !found.specifier) continue;
        if (!found.specifier.startsWith('.')) {
          external.add(found.specifier);
          continue;
        }
        const target = resolve(dirname(file), found.specifier);
        const path = target.endsWith('.ts') ? target : `${target}.ts`;
        visit(existsSync(path) ? path : join(target, 'index.ts'));
      }
    };
    visit(join(SRC, 'workbook-connection/binding/binding.ts'));
    expect([...external]).toEqual([]);
    expect([...seen].sort()).toEqual([
      'workbook-connection/binding/binding.ts',
      'workbook-connection/bridge-view.ts',
      'workbook-connection/bridge.ts',
      'workbook-connection/cells.ts',
      'workbook-connection/codes.ts',
      'workbook-connection/command-bytes.ts',
      'workbook-connection/contract.ts',
      'workbook-connection/observations.ts',
      'workbook-connection/ports.ts',
      'workbook-connection/wakeup.ts',
      'workbook-connection/watches/attach.ts',
      'workbook-connection/watches/hub.ts',
      'workbook-connection/watches/invalidation.ts',
      'workbook-connection/watches/requests.ts',
      'workbook-connection/watches/types.ts',
    ]);
  });
});
