/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The selection segment of a prepared write reply. Synthetic selections only.
import { describe, expect, test } from 'bun:test';
import type { HistorySelection } from '@xlsx-editor.dev/core/store';
import { MAX_COLS, MAX_ROWS, MAX_STORED_SHEET_NAME } from '@xlsx-editor.dev/core/store';
import { MAX_SELECTION_RANGES } from '../../workbook-command/decode';
import {
  WRITE_SELECTION_MAX_BYTES,
  decodeWriteSelection,
  encodeWriteSelection,
  isWireSelection,
} from '../write-selection';

const ONE: HistorySelection = {
  sheet: 'Data',
  active: { row: 4, col: 2 },
  anchor: { row: 3, col: 1 },
  focus: { row: 5, col: 2 },
  range: [3, 1, 5, 2],
};
const MANY: HistorySelection = {
  ...ONE,
  ranges: [
    [0, 0, 0, 0],
    [3, 1, 5, 2],
    [MAX_ROWS - 1, MAX_COLS - 1, MAX_ROWS - 1, MAX_COLS - 1],
  ],
  activeRange: 1,
};
const round = (s: HistorySelection) => decodeWriteSelection(encodeWriteSelection(s)!);
const edited = (bytes: Uint8Array, edit: (v: DataView, b: Uint8Array) => void) => {
  const copy = bytes.slice();
  edit(new DataView(copy.buffer), copy);
  return copy;
};

describe('the selection segment', () => {
  test('round-trips one range, several ranges and the largest selection, as frozen copies', () => {
    expect(round(ONE)).toEqual(ONE);
    expect(round(MANY)).toEqual(MANY);
    const corner = {
      ...ONE,
      active: { row: MAX_ROWS - 1, col: MAX_COLS - 1 },
      range: [0, 0, MAX_ROWS - 1, MAX_COLS - 1] as const,
    };
    expect(round(corner)).toEqual(corner);
    // Astral and three-byte characters; a sheet name of the stored maximum.
    for (const sheet of ['\u{1F600}x', '\u4e00'.repeat(MAX_STORED_SHEET_NAME)])
      expect(round({ ...ONE, sheet })?.sheet).toBe(sheet);
    const ranges = Array.from({ length: MAX_SELECTION_RANGES }, (_, i) => [i, 0, i, 0] as const);
    const largest = {
      ...ONE,
      sheet: '\u4e00'.repeat(MAX_STORED_SHEET_NAME),
      active: { row: 0, col: 0 },
      range: ranges[0]!,
      ranges,
      activeRange: 0,
    };
    const bytes = encodeWriteSelection(largest)!;
    expect(bytes.length).toBe(WRITE_SELECTION_MAX_BYTES);
    expect(decodeWriteSelection(bytes)).toEqual(largest);
    const copy = decodeWriteSelection(bytes)!;
    bytes.fill(0);
    expect(copy.sheet.length).toBe(MAX_STORED_SHEET_NAME);
    expect(
      Object.isFrozen(copy) && Object.isFrozen(copy.active) && Object.isFrozen(copy.ranges)
    ).toBe(true);
  });

  test('takes only a selection that the history keeps', () => {
    const rows: [string, unknown][] = [
      ['empty name', { ...ONE, sheet: '' }],
      ['name too long', { ...ONE, sheet: 'x'.repeat(MAX_STORED_SHEET_NAME + 1) }],
      ['lone surrogate', { ...ONE, sheet: 'a\ud800' }],
      ['active outside the range', { ...ONE, active: { row: 9, col: 2 } }],
      ['row past the grid', { ...ONE, range: [3, 1, MAX_ROWS, 2] }],
      ['column past the grid', { ...ONE, focus: { row: 0, col: MAX_COLS } }],
      ['negative cell', { ...ONE, anchor: { row: -1, col: 0 } }],
      ['fractional cell', { ...ONE, anchor: { row: 1.5, col: 0 } }],
      ['reversed range', { ...ONE, range: [5, 1, 3, 2] }],
      ['short box', { ...ONE, range: [3, 1, 5] }],
      ['long box', { ...ONE, range: [3, 1, 5, 2, 9] }],
      ['null cell', { ...ONE, active: null }],
      ['a bad range in the list', { ...MANY, ranges: [[5, 0, 0, 0], ...MANY.ranges!.slice(1)] }],
      ['ranges without the active one', { ...MANY, activeRange: undefined }],
      ['active range without ranges', { ...ONE, activeRange: 0 }],
      ['one range in the list', { ...ONE, ranges: [[3, 1, 5, 2]], activeRange: 0 }],
      [
        'too many ranges',
        {
          ...ONE,
          ranges: Array.from({ length: MAX_SELECTION_RANGES + 1 }, () => [3, 1, 5, 2]),
          activeRange: 0,
        },
      ],
      ['active range not the range', { ...MANY, activeRange: 0 }],
      ['active range past the list', { ...MANY, activeRange: 3 }],
      ['not an object', 'Data!B5'],
      ['null', null],
    ];
    for (const [name, s] of rows) {
      expect({ name, ok: isWireSelection(s) }).toEqual({ name, ok: false });
      expect({ name, bytes: encodeWriteSelection(s as HistorySelection) }).toEqual({
        name,
        bytes: null,
      });
    }
  });

  test('decodes exactly one valid segment and refuses any other bytes', () => {
    const one = encodeWriteSelection(ONE)!;
    const many = encodeWriteSelection(MANY)!;
    const NAME = 4 + 4;
    const rows: [string, unknown][] = [
      ['not bytes', [1, 2, 3]],
      ['a long array of numbers', Array.from({ length: 100 }, () => 1)],
      ['three bytes', new Uint8Array(3)],
      ['short', one.slice(0, 20)],
      ['trailing byte', Uint8Array.from([...one, 0])],
      ['missing byte', many.slice(0, -1)],
      ['name length 0', edited(one, (v) => v.setUint32(0, 0))],
      ['name length past the bytes', edited(one, (v) => v.setUint32(0, 1000))],
      ['name length past its limit', edited(one, (v) => v.setUint32(0, 0xffff_ffff))],
      ['bad UTF-8', edited(one, (_, b) => (b[4] = 0xff))],
      ['active outside the range', edited(one, (v) => v.setUint32(NAME, 100))],
      ['row past the grid', edited(one, (v) => v.setUint32(NAME + 24, MAX_ROWS))],
      ['reserved', edited(one, (v) => v.setUint16(NAME + 40 + 2, 1))],
      ['active range with no list', edited(one, (v) => v.setUint8(NAME + 40 + 1, 1))],
      ['count 1', edited(one, (v) => v.setUint8(NAME + 40, 1))],
      ['count without its ranges', edited(one, (v) => v.setUint8(NAME + 40, 2))],
      ['active range not the range', edited(many, (v) => v.setUint8(NAME + 40 + 1, 0))],
      ['over the segment limit', new Uint8Array(WRITE_SELECTION_MAX_BYTES + 1)],
    ];
    for (const [name, bytes] of rows)
      expect({ name, s: decodeWriteSelection(bytes as Uint8Array) }).toEqual({ name, s: null });
    // Every single-byte change answers a selection or null, never an error.
    for (let i = 0; i < many.length; i += 1)
      for (const value of [0, 0x7f, 0xff]) {
        const s = decodeWriteSelection(edited(many, (_, b) => (b[i] = value)));
        if (s !== null) expect(isWireSelection(s)).toBe(true);
      }
  });
});
