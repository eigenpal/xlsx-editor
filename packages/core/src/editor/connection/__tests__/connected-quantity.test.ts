// The connected quantity case (workbook-pro-modules acceptance, section 2) as the client sees it,
// against a scripted host: B2 changes from 2 to 4 in manual mode, D2 and D4 stay stale until an
// explicit calculation, then show 20 and 41. A held result of the old revision arrives late and
// never paints. A second edit during the calculation leaves the run stale. The trace links each
// delivery to its input by ordinals only (server task 8.4).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { ConnectionTrace, MAX_TRACE_RECORDS } from '../trace.ts';
import { cell, edit, GEN, opened, page, receipt, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 3, right: 3 };
const D = (row: number, text: string, state: 'stored' | 'stale' | 'current') =>
  cell(row, 3, text, state);

describe('the manual quantity case', () => {
  test('pending input, stale totals, one explicit calculation, then 20, 21 and 41', () => {
    const h = setup();
    h.c.setView('Items', VIEW);
    h.c.connect();
    h.c.receive(opened(1));
    h.c.receive(
      page(1, 1, 0, 0, true, [D(1, '10', 'stored'), D(2, '21', 'stored'), D(3, '31', 'stored')])
    );
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['10', '21', '31']);

    // The accepted quantity is pending until its receipt; the confirmed view keeps 31.
    h.c.submit(edit('B2', 4));
    expect(h.c.pending()).toMatchObject([{ inputId: 1, state: 'in-flight' }]);
    h.c.receive(receipt(1, 1));
    expect(h.c.status()).toMatchObject({ revision: 2, calculation: 'stale', view: 'stale' });
    // The writer sends the stored totals of revision 2, marked stale: no evaluation on edit.
    h.c.receive(
      page(2, 2, 0, 0, true, [D(1, '10', 'stale'), D(2, '21', 'stored'), D(3, '31', 'stale')])
    );
    expect(h.c.view()?.cells.map((c) => c.state)).toEqual(['stale', 'stored', 'stale']);
    expect(h.of('calculate').length).toBe(0);

    // One explicit calculation of revision 2.
    h.c.calculate();
    expect(h.of('calculate')).toEqual([
      { kind: 'calculate', generation: GEN, revision: 2, scope: { kind: 'workbook' } },
    ]);
    h.c.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 2,
      runId: 1,
      state: 'calculating',
    });
    expect(h.c.status().calculation).toBe('calculating');
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'current' });
    h.c.receive(
      page(3, 2, 1, 0, true, [D(1, '20', 'current'), D(2, '21', 'current'), D(3, '41', 'current')])
    );
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['20', '21', '41']);
    expect(h.c.status()).toMatchObject({ calculation: 'current', view: 'current', pending: 0 });
  });

  test('a held page of the old revision arrives after the new result and never paints', () => {
    const h = setup();
    h.c.setView('Items', VIEW);
    h.c.connect();
    h.c.receive(opened(1));
    h.c.submit(edit('B2', 4));
    h.c.receive(receipt(1, 1));
    h.c.calculate();
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'current' });
    h.c.receive(page(3, 2, 1, 0, true, [D(3, '41', 'current')]));
    // The page of view 1 at revision 1, held by the network, lands now.
    h.c.receive(page(1, 1, 0, 0, true, [D(3, '31', 'stored')]));
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['41']);
    const late = h.c.trace().records.filter((r) => r.event === 'late');
    expect(late).toEqual([expect.objectContaining({ view: 1, revision: 1, run: 0 })]);
  });

  test('a second edit during the calculation: the run of the old revision is late, results stay stale', () => {
    const h = setup();
    h.c.setView('Items', VIEW);
    h.c.connect();
    h.c.receive(opened(1));
    h.c.submit(edit('B2', 4));
    h.c.receive(receipt(1, 1));
    h.c.calculate();
    h.c.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 2,
      runId: 1,
      state: 'calculating',
    });
    h.c.submit(edit('B3', 5));
    h.c.receive(receipt(2, 2));
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 2, runId: 1, state: 'current' });
    h.c.receive(page(3, 2, 1, 0, true, [D(3, '41', 'current')]));
    expect(h.c.status()).toMatchObject({ revision: 3, calculation: 'stale', view: 'loading' });
    expect(h.c.view()).toBeNull();
    // Each input links to its own send and receipt; the obsolete run and page are attributed late.
    const t = h.c.trace().records;
    for (const input of [1, 2]) {
      expect(t.filter((r) => r.input === input).map((r) => r.event)).toEqual([
        'input',
        'send',
        'receipt',
      ]);
    }
    expect(t.filter((r) => r.event === 'late').map((r) => [r.revision, r.run])).toEqual([
      [2, 1],
      [2, 1],
    ]);
  });
});

describe('the client trace', () => {
  test('is bounded, counts what it dropped and reports incomplete evidence', () => {
    const t = new ConnectionTrace();
    for (let i = 0; i < MAX_TRACE_RECORDS + 88; i += 1) t.note('page', { view: 1 });
    const r = t.report();
    expect(r.records.length).toBe(MAX_TRACE_RECORDS);
    expect(r).toMatchObject({ dropped: 88, incomplete: true });
  });

  test('holds no value, sheet name, generation or digest', () => {
    const h = setup();
    h.c.setView('Secret-sheet', VIEW);
    h.c.connect();
    h.c.receive(opened(1));
    h.c.submit({
      kind: 'edit',
      ops: [
        {
          op: 'setCellValue',
          sheet: 'Secret-sheet',
          ref: 'B2',
          value: { type: 'string', value: 'marker-7731' },
        },
      ],
      selectionBefore: null,
      selectionAfter: null,
    });
    h.c.receive(receipt(1, 1));
    const text = JSON.stringify(h.c.trace());
    for (const secret of ['Secret-sheet', 'marker-7731', 'B2', GEN, 'ddd'])
      expect(text).not.toContain(secret);
  });
});

describe('browser safety', () => {
  test('the module imports only its own files and core store types', () => {
    const dir = join(import.meta.dir, '..');
    for (const file of [
      'types.ts',
      'validate.ts',
      'views.ts',
      'trace.ts',
      'inputs.ts',
      'controller.ts',
    ]) {
      // Code only: the comments name the receipt window of the writer.
      const source = readFileSync(join(dir, file), 'utf8')
        .replace(/\/\*[\s\S]*?\*\//g, '')
        .replace(/\/\/.*$/gm, '');
      const specifiers = [...source.matchAll(/from '([^']+)'/g)].map((m) => m[1]!);
      for (const s of specifiers)
        expect(s.startsWith('./') || s === '../../store/index.ts').toBe(true);
      // The store is a type import only; no DOM, timer or global of the realm is read directly.
      expect(source).not.toMatch(/^import \{[^}]*\} from '\.\.\/\.\.\/store/m);
      expect(source).not.toMatch(/\b(window|document|globalThis|fetch|WebSocket|localStorage)\b/);
      // A timer runs only through the injected scheduler.
      expect(source).not.toMatch(/(?<![.\w])(set|clear)Timeout\((?!\s*\w+\s*:)/);
    }
  });
});
