/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The structural contract of the bridge: equal to the core connection types at compile time,
// with no runtime import in either direction; the checked copy of a client message; the raw
// command bytes against the writer's own decoder; the shown cells; and the module graph.
import { describe, expect, test } from 'bun:test';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import type * as Core from '../../../../core/src/editor/connection/types.ts';
import { scanImports } from '../../../../core/src/__tests__/import-scan.ts';
import type { WorkbookEdits } from '../../workbook-access/supervised-edits';
import { decodeCommand } from '../../workbook-command/decode';
import type { ViewCell } from '../../workbook/protocol';
import { connectionCell, plainText, utf8Bytes } from '../cells';
import { commandBytes } from '../command-bytes';
import {
  readClientMessage,
  type BridgeCell,
  type BridgeClientMessage,
  type BridgeCommand,
  type BridgeHostMessage,
  type ViewRefusedMessage,
} from '../contract';
import type { BridgeAccess } from '../ports';
import { GEN } from './harness';

type Mutual<A, B> = [A] extends [B] ? ([B] extends [A] ? true : false) : false;
const yes = <T extends true>(): T => true as T;

// Compile-time checks: `bun check` refuses this file when the two contracts drift.
yes<Mutual<BridgeClientMessage, Core.ClientMessage>>();
yes<Mutual<BridgeCommand, Core.ConnectionCommand>>();
yes<Mutual<BridgeCell, Core.ConnectionCell>>();
yes<[Core.HostMessage] extends [BridgeHostMessage] ? true : false>();
// Every message that the core contract knows reaches the client unchanged; `view-refused` and a
// calculation `reason` are the proposed additions.
yes<[Exclude<BridgeHostMessage, ViewRefusedMessage>] extends [Core.HostMessage] ? true : false>();
// The supervised edit facade fits the bridge's port with no adapter.
export const facadeFits = (edits: WorkbookEdits): BridgeAccess => edits;

const BUDGET = 256 * 1024;

describe('a client message', () => {
  test('each kind reads back as a frozen copy of its own fields', () => {
    const messages: BridgeClientMessage[] = [
      { kind: 'hello', generation: null, lastRequestId: 0 },
      { kind: 'hello', generation: GEN, lastRequestId: 0, textConversion: true },
      {
        kind: 'command',
        generation: GEN,
        requestId: 1,
        baseRevision: 1,
        command: { kind: 'undo' },
      },
      {
        kind: 'view',
        generation: GEN,
        revision: 1,
        viewId: 1,
        sheet: 'Items',
        range: { top: 0, left: 0, bottom: 3, right: 3 },
        credit: 4,
      },
      { kind: 'page-ack', generation: GEN, viewId: 1, runId: 0, sequence: 0 },
      { kind: 'calculate', generation: GEN, revision: 2, scope: { kind: 'sheet', sheet: 'Items' } },
      { kind: 'release-view', generation: GEN, viewId: 1 },
    ];
    for (const m of messages) {
      const read = readClientMessage({ ...m, extra: 'ignored' }, BUDGET);
      expect(read).toEqual({ ok: true, message: m });
      expect(read.ok && Object.isFrozen(read.message)).toBe(true);
    }
  });

  test('a field out of its type or bound refuses the whole message', () => {
    const bad: unknown[] = [
      [],
      { kind: 'unknown', generation: GEN },
      { kind: 'hello', generation: '', lastRequestId: 0 },
      { kind: 'hello', generation: null, lastRequestId: 0, textConversion: 'true' },
      { kind: 'hello', generation: 'x'.repeat(65), lastRequestId: 0 },
      { kind: 'hello', generation: 'é', lastRequestId: 0 },
      { kind: 'hello', generation: GEN, lastRequestId: -1 },
      { kind: 'hello', generation: GEN, lastRequestId: 1.5 },
      { kind: 'page-ack', generation: GEN, viewId: 0, runId: 0, sequence: 0 },
      { kind: 'page-ack', generation: GEN, viewId: 1, sequence: 0 },
      { kind: 'page-ack', generation: GEN, viewId: 1, runId: -1, sequence: 0 },
      {
        kind: 'view',
        generation: GEN,
        revision: 1,
        viewId: 1,
        sheet: 'S',
        range: { top: 2, left: 0, bottom: 1, right: 0 },
        credit: 1,
      },
      {
        kind: 'view',
        generation: GEN,
        revision: 1,
        viewId: 1,
        sheet: 'S',
        range: { top: 0, left: 0, bottom: 0, right: 16_384 },
        credit: 1,
      },
      {
        kind: 'view',
        generation: GEN,
        revision: 1,
        viewId: 1,
        sheet: 'S',
        range: { top: 0, left: 0, bottom: 0, right: 0 },
        credit: 0,
      },
      { kind: 'calculate', generation: GEN, revision: 1, scope: { kind: 'sheet' } },
    ];
    for (const raw of bad)
      expect(readClientMessage(raw, BUDGET)).toEqual({ ok: false, code: 'malformed' });
  });

  test('a prototype or a getter never supplies a field', () => {
    const inherited = Object.create({ generation: GEN, lastRequestId: 0 });
    inherited.kind = 'hello';
    expect(readClientMessage(inherited, BUDGET).ok).toBe(false);
    let calls = 0;
    const getter = { kind: 'release-view', generation: GEN };
    Object.defineProperty(getter, 'viewId', {
      enumerable: true,
      get: () => {
        calls += 1;
        return 1;
      },
    });
    expect(readClientMessage(getter, BUDGET).ok).toBe(false);
    expect(calls).toBe(0);
    // A `__proto__` key of parsed JSON is an own key here, and never a prototype.
    const parsed = JSON.parse(
      `{"kind":"command","generation":"${GEN}","requestId":1,"baseRevision":1,"command":{"__proto__":{"kind":"undo"}}}`
    );
    expect(readClientMessage(parsed, BUDGET)).toEqual({
      ok: false,
      code: 'malformed',
      command: { generation: GEN, requestId: 1 },
    });
  });

  test('a command body is bounded before any copy is complete', () => {
    const op = {
      op: 'setCellValue',
      sheet: 'S',
      ref: 'A1',
      value: { type: 'string', value: 'z'.repeat(32_767) },
    };
    const big = {
      kind: 'command',
      generation: GEN,
      requestId: 9,
      baseRevision: 1,
      command: {
        kind: 'edit',
        ops: Array(16).fill(op),
        selectionBefore: null,
        selectionAfter: null,
      },
    };
    expect(readClientMessage(big, BUDGET)).toEqual({
      ok: false,
      code: 'too-large',
      command: { generation: GEN, requestId: 9 },
    });
    const long = { ...op, value: { type: 'string', value: 'z'.repeat(32_768) } };
    expect(
      readClientMessage({ ...big, command: { ...big.command, ops: [long] } }, BUDGET)
    ).toMatchObject({
      ok: false,
      code: 'malformed',
    });
    const internal = { ...op, op: 'setFullCalcOnLoad' };
    expect(
      readClientMessage({ ...big, command: { ...big.command, ops: [internal] } }, BUDGET)
    ).toMatchObject({
      ok: false,
      code: 'malformed',
    });
  });
});

describe('the raw command bytes', () => {
  const selection = {
    sheet: 'Items',
    range: [1, 1, 1, 2] as const,
    active: { row: 1, col: 1 },
    anchor: { row: 1, col: 1 },
    focus: { row: 1, col: 2 },
  };
  const command: BridgeCommand = {
    kind: 'edit',
    ops: [
      { op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: -0 } },
      { op: 'setCellValue', sheet: 'Items', ref: 'C2', value: { type: 'formula', text: 'B2*2' } },
      { op: 'setCellValue', sheet: 'Items', ref: 'D2', value: { type: 'date', iso: '2026-12-20' } },
      { op: 'setCellValue', sheet: 'Items', ref: 'E2', value: { type: 'empty' } },
    ],
    selectionBefore: null,
    selectionAfter: selection,
  };

  test('the writer decodes them to the same command; a retry has the same bytes', () => {
    const bytes = commandBytes(GEN, 3, 2, command, BUDGET)!;
    const decoded = decodeCommand(bytes);
    expect(decoded).toMatchObject({
      ok: true,
      envelope: {
        generation: GEN,
        requestId: 3,
        command: {
          kind: 'edit',
          baseRevision: 2,
          // `-0` is written as `0`, as the canonical form writes it.
          ops: [
            { ...command.ops[0], value: { type: 'number', value: 0 } },
            ...command.ops.slice(1),
          ],
          selectionBefore: null,
          selectionAfter: selection,
        },
      },
    });
    expect(commandBytes(GEN, 3, 2, structuredClone(command), BUDGET)).toEqual(bytes);
    // A missing selection is an absent key, as the decoder takes it.
    expect(new TextDecoder().decode(bytes)).not.toContain('selectionBefore');
    const undo = decodeCommand(commandBytes(GEN, 4, 3, { kind: 'undo' }, BUDGET)!);
    expect(undo).toMatchObject({
      ok: true,
      envelope: { command: { kind: 'undo', baseRevision: 3 } },
    });
  });

  test('a command past the byte bound gives no bytes', () => {
    expect(commandBytes(GEN, 1, 1, command, 64)).toBeNull();
  });
});

describe('shown cells', () => {
  const cell = (value: ViewCell['value'], extra: Partial<ViewCell> = {}): ViewCell => ({
    row: 1,
    col: 2,
    value,
    formula: false,
    stale: false,
    origin: 'stored',
    ...extra,
  });

  test('plain text of each kind; unshowable values have none', () => {
    expect(
      [
        cell({ kind: 'number', value: 0.1 + 0.2 }),
        cell({ kind: 'number', value: -0 }),
        cell({ kind: 'boolean', value: true }),
        cell({ kind: 'error', value: '#N/A' }),
        cell({ kind: 'date', value: '2026-12-20' }),
        cell({ kind: 'string', value: '=1+1' }),
        cell({ kind: 'none' }, { formula: true, stale: true }),
        cell({ kind: 'unknown' }),
        cell({ kind: 'too-large', codeUnits: 70_000 }),
      ].map(plainText)
    ).toEqual(['0.30000000000000004', '0', 'TRUE', '#N/A', '2026-12-20', '=1+1', '', null, null]);
  });

  test('a host formatter may change the text, never the state; a broken one gives an error cell', () => {
    const proven = cell({ kind: 'number', value: 20 }, { formula: true, origin: 'proven' });
    expect(connectionCell(proven, () => '20.00')).toEqual({
      row: 1,
      col: 2,
      text: '20.00',
      state: 'current',
    });
    expect(
      connectionCell(proven, () => {
        throw new Error('formatter');
      })
    ).toEqual({ row: 1, col: 2, text: '', state: 'error' });
    expect(connectionCell(proven, () => 'w'.repeat(32_768))).toMatchObject({
      state: 'error',
      text: '',
    });
    expect(connectionCell(proven, () => 7 as unknown as string)).toMatchObject({ state: 'error' });
    expect(connectionCell(cell({ kind: 'error', value: '#DIV/0!' }, { stale: true }))).toEqual({
      row: 1,
      col: 2,
      text: '#DIV/0!',
      state: 'stale',
    });
  });

  test('UTF-8 sizes bound the page bytes', () => {
    expect([
      utf8Bytes('a'),
      utf8Bytes('é'),
      utf8Bytes('€'),
      utf8Bytes('😀'),
      utf8Bytes('\uD800'),
    ]).toEqual([1, 2, 3, 4, 3]);
  });
});

describe('the module graph', () => {
  const SRC = join(import.meta.dir, '../..');
  const DIR = join(SRC, 'workbook-connection');

  /** The value imports of every bridge module, transitively inside `src`. */
  function closure(): { local: Set<string>; external: Set<string> } {
    const local = new Set<string>();
    const external = new Set<string>();
    const visit = (file: string) => {
      const name = relative(SRC, file);
      if (local.has(name)) return;
      local.add(name);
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
    for (const f of readdirSync(DIR)) if (f.endsWith('.ts')) visit(join(DIR, f));
    return { local, external };
  }

  test('no runtime import of core, a browser module, the evaluator or a calculation', () => {
    const { local, external } = closure();
    expect([...external]).toEqual([]);
    expect([...local].filter((f) => !f.startsWith('workbook-connection/'))).toEqual([]);
    expect([...local].sort()).toEqual([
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

  test('no module of the bridge reads a clock, a timer, a random source or the network', () => {
    const files = [DIR, join(DIR, 'watches')].flatMap((dir) =>
      readdirSync(dir)
        .filter((n) => n.endsWith('.ts'))
        .map((n) => join(dir, n))
    );
    expect(files.some((f) => f.endsWith('watches/hub.ts'))).toBe(true);
    for (const f of files) {
      const text = readFileSync(f, 'utf8');
      expect(
        /\b(Date\.now|performance\.now|setTimeout\(|setInterval|Math\.random|fetch\(|WebSocket|console\.)/.test(
          text.replace(/scheduler\.setTimeout\(|setTimeout\(run: \(\) => void/g, '')
        )
      ).toBe(false);
    }
  });
});
