// The checks of watch messages from the host (`validate.ts`): each kind reads, and a field out of
// its type or bound refuses the message whole. The cell, page size, sheet and range rules are the
// connection's own (`../../validate.ts`).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { MAX_CELL_TEXT, MAX_PAGE_BYTES, MAX_PAGE_CELLS } from '../../validate.ts';
import { checkedTarget, watchHostMessage } from '../validate.ts';

const GEN = 'a1b2c3d4e5f60718293a4b5c6d7e8f90';
const read = (v: unknown) => watchHostMessage(v, GEN);

const READY = {
  kind: 'watch-ready',
  channel: 1,
  maxWatches: 16,
  maxWatchCells: 4096,
  maxTotalCells: 16384,
  maxCredit: 4,
} as const;
const PAGE = {
  kind: 'watch-page',
  channel: 1,
  watchId: 1,
  version: 1,
  revision: 3,
  runId: 2,
  sequence: 0,
  last: true,
  bytes: 64,
  cells: [{ row: 3, col: 3, text: '41', valueKind: 'number', state: 'current' }],
} as const;

describe('each kind reads', () => {
  test('ready, page, stale, refused, removed, denied and closed', () => {
    expect(read(READY)).toEqual(READY);
    expect(read(PAGE)).toEqual(PAGE);
    const others = [
      { kind: 'watch-stale', channel: 1, watchId: 1, version: 1, revision: 4 },
      { kind: 'watch-refused', channel: 1, watchId: 2, code: 'too-large' },
      { kind: 'watch-removed', channel: 1, watchId: 2 },
      { kind: 'watch-denied', channel: 1, code: 'revoked' },
      { kind: 'watch-closed', channel: 1, code: 'epoch' },
    ];
    for (const m of others) expect(read(m)).toEqual(m as never);
  });

  test('a page of no cells, a stored error value and a cell the host cannot show', () => {
    expect(read({ ...PAGE, cells: [] })).not.toBeNull();
    const cells = [
      { row: 3, col: 3, text: '#N/A', state: 'stored' },
      { row: 3, col: 4, text: '', state: 'error' },
    ];
    expect(read({ ...PAGE, cells })).toMatchObject({ cells });
  });
});

describe('a field out of its type or bound refuses the message', () => {
  const cases: [string, unknown][] = [
    ['not an object', 'watch-ready'],
    ['an array', [READY]],
    ['an unknown kind', { ...READY, kind: 'watch-view' }],
    ['channel 0', { ...READY, channel: 0 }],
    ['a fractional channel', { ...READY, channel: 1.5 }],
    ['a channel past 32 bits', { ...READY, channel: 2 ** 32 }],
    ['no credit', { ...READY, maxCredit: 0 }],
    ['watch id 0', { ...PAGE, watchId: 0 }],
    ['version 0', { ...PAGE, version: 0 }],
    ['a negative revision', { ...PAGE, revision: -1 }],
    ['a text sequence', { ...PAGE, sequence: '0' }],
    ['a page of no bytes', { ...PAGE, bytes: 0 }],
    ['a page over the page bound', { ...PAGE, bytes: MAX_PAGE_BYTES + 1 }],
    ['a last flag that is not boolean', { ...PAGE, last: 1 }],
    ['too many cells', { ...PAGE, cells: Array(MAX_PAGE_CELLS + 1).fill(PAGE.cells[0]) }],
    [
      'a text over the cell bound',
      {
        ...PAGE,
        cells: [{ row: 0, col: 0, text: 'x'.repeat(MAX_CELL_TEXT + 1), state: 'stored' }],
      },
    ],
    [
      'a result kind on a stored cell',
      { ...PAGE, cells: [{ row: 0, col: 0, text: '1', valueKind: 'number', state: 'stored' }] },
    ],
    [
      'a number that is not one',
      { ...PAGE, cells: [{ row: 0, col: 0, text: '1e', valueKind: 'number', state: 'current' }] },
    ],
    [
      'a cell past the last column',
      { ...PAGE, cells: [{ row: 0, col: 16384, text: '', state: 'stored' }] },
    ],
    ['an unknown refusal', { kind: 'watch-refused', channel: 1, watchId: 1, code: 'gone' }],
    ['an unknown denial', { kind: 'watch-denied', channel: 1, code: 'nope' }],
    ['an unknown close', { kind: 'watch-closed', channel: 1, code: 'later' }],
    [
      'a stale message with no revision',
      { kind: 'watch-stale', channel: 1, watchId: 1, version: 1 },
    ],
  ];
  for (const [name, message] of cases)
    test(name, () => {
      expect(read(message)).toBeNull();
    });

  test('an inherited field never supplies a value', () => {
    const { channel, ...rest } = READY;
    const inherited = Object.assign(Object.create({ channel }) as object, rest);
    expect(read(inherited)).toBeNull();
  });
});

describe('targets', () => {
  test('a bounded range of a named sheet reads as a frozen copy', () => {
    const t = checkedTarget(
      { sheet: 'Items', range: { top: 3, left: 3, bottom: 3, right: 3 } },
      GEN
    );
    expect(t).toEqual({ sheet: 'Items', range: { top: 3, left: 3, bottom: 3, right: 3 } });
    expect(Object.isFrozen(t) && Object.isFrozen(t!.range)).toBe(true);
  });

  test('a sheet name or range out of the connection bounds is refused', () => {
    const range = { top: 0, left: 0, bottom: 0, right: 0 };
    for (const t of [
      { sheet: '', range },
      { sheet: 'x'.repeat(32), range },
      { sheet: 'Items', range: { top: 2, left: 0, bottom: 1, right: 0 } },
      { sheet: 'Items', range: { top: 0, left: 0, bottom: 1_048_576, right: 0 } },
      { sheet: 'Items', range: { top: 0, left: 0, bottom: 0 } },
      null,
    ])
      expect(checkedTarget(t, GEN)).toBeNull();
  });
});

describe('browser safety', () => {
  test('the watch module imports only connection files and reads no realm global', () => {
    const dir = join(import.meta.dir, '..');
    for (const file of ['types.ts', 'validate.ts', 'client.ts', 'index.ts']) {
      const source = readFileSync(join(dir, file), 'utf8')
        .replace(/\/\*[\s\S]*?\*\//g, '')
        .replace(/\/\/.*$/gm, '');
      const specifiers = [...source.matchAll(/from '([^']+)'/g)].map((m) => m[1]!);
      for (const s of specifiers)
        expect(
          ['./', '../types.ts', '../validate.ts', '../views.ts'].some((p) => s.startsWith(p))
        ).toBe(true);
      expect(source).not.toMatch(/\b(window|document|globalThis|fetch|WebSocket|localStorage)\b/);
      expect(source).not.toMatch(/(?<![.\w])(set|clear)Timeout\(/);
      expect(source).not.toMatch(/server/);
    }
  });
});
