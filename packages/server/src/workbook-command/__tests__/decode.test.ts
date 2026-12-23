/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { decodeCommand, isSessionGeneration, MAX_CELL_TEXT } from '../decode';
import { commandLimits, DEFAULT_COMMAND_LIMITS } from '../limits';
import { classedOperations, operationClass } from '../operations';
import { bytes, edit, envelope, GEN, history, number, oneCell, setValue, text } from './support';

function refused(input: unknown, limits = DEFAULT_COMMAND_LIMITS) {
  const out = decodeCommand(input instanceof Uint8Array ? input : bytes(input), limits);
  if (out.ok) throw new Error('expected a refusal');
  return { code: out.code, field: out.field };
}

describe('decodeCommand: the accepted subset', () => {
  test('clears only a bounded A1 rectangle, without any value', () => {
    const clear = { op: 'clearValues', sheet: 'Sheet1' };
    for (const ref of ['B2', 'B2:B2', 'B2:D4', 'XFD1048576:XFD1048576']) {
      const ops = [{ ...clear, ref }, setValue('C2', number(7))];
      expect(envelope(edit(1, 1, ops)).command).toMatchObject({ kind: 'edit', ops });
    }
    for (const ref of [
      'A1:',
      'A1:B2:C3',
      'XFE1',
      'A0',
      'a1',
      'B02',
      'A1:XFD1048577',
      'A'.repeat(22),
      {},
    ]) {
      expect(refused(edit(1, 1, [{ ...clear, ref }]))).toEqual({ code: 'malformed', field: 'ref' });
    }
    expect(refused(edit(1, 1, [{ ...clear, ref: 'A1', value: { type: 'empty' } }]))).toEqual({
      code: 'malformed',
      field: 'op',
    });
  });
  test('reads every cell value type and keeps the type', () => {
    const values = [
      number(41),
      { type: 'string', value: '41' },
      { type: 'boolean', value: false },
      { type: 'formula', text: 'SUM(A1:A3)' },
      { type: 'date', iso: '2024-02-29T12:30:00.125' },
      { type: 'empty' },
    ];
    const env = envelope(
      edit(
        1,
        1,
        values.map((v, i) => setValue(`B${i + 2}`, v))
      )
    );
    expect(env.generation).toBe(GEN);
    expect(env.requestId).toBe(1 as never);
    expect(env.command as unknown).toEqual({
      kind: 'edit',
      baseRevision: 1 as never,
      ops: values.map((value, i) => ({
        op: 'setCellValue',
        sheet: 'Sheet1',
        ref: `B${i + 2}`,
        value,
      })),
      selectionBefore: null,
      selectionAfter: null,
    });
    expect(Object.isFrozen(env.command)).toBe(true);
  });

  test('keeps a byte order mark, controls and a leading = inside text', () => {
    const raw = '\uFEFF=1+1\u0000\t\r\n\u001F\u00A0\u{1F600}';
    // The byte order mark goes as raw UTF-8 bytes, not as an escape.
    const json = JSON.stringify(edit(1, 1, [setValue('A1', { type: 'string', value: raw })]));
    expect(json.includes('\uFEFF')).toBe(true);
    const env = envelope(json);
    const op = (env.command as unknown as { ops: { value: { value: string } }[] }).ops[0]!;
    expect(op.value.value).toBe(raw);
    expect(
      text(env.canonical).includes('"value":"\uFEFF=1+1\\u0000\\t\\r\\n\\u001f\u00A0\u{1F600}"')
    ).toBe(true);
  });

  test('keeps the date text and the formula text exactly', () => {
    const env = envelope(
      edit(1, 1, [
        setValue('A1', { type: 'date', iso: '2024-03-01' }),
        setValue('A2', { type: 'formula', text: 'a1 +  1' }),
      ])
    );
    const ops = (env.command as unknown as { ops: { value: unknown }[] }).ops;
    expect(ops[0]!.value).toEqual({ type: 'date', iso: '2024-03-01' });
    expect(ops[1]!.value).toEqual({ type: 'formula', text: 'a1 +  1' });
  });

  test('reads -0 as 0 and keeps the shortest number text', () => {
    const env = envelope(
      edit(1, 1, [setValue('A1', number(-0)), setValue('A2', { type: 'number', value: 1e21 })])
    );
    const ops = (env.command as unknown as { ops: { value: { value: number } }[] }).ops;
    expect(Object.is(ops[0]!.value.value, 0)).toBe(true);
    expect(text(env.canonical).includes('"value":1e+21')).toBe(true);
    // A -0 written in the input text is also 0.
    const raw = envelope(
      '{"protocol":1,"generation":"g","requestId":1,"baseRevision":1,"kind":"edit","ops":[{"op":"setCellValue","sheet":"S","ref":"A1","value":{"type":"number","value":-0}}]}'
    );
    expect(
      Object.is(
        (raw.command as unknown as { ops: { value: { value: number } }[] }).ops[0]!.value.value,
        0
      )
    ).toBe(true);
  });

  test('reads undo and redo with no operations', () => {
    expect(envelope(history('undo', 3, 4)).command).toEqual({
      kind: 'undo',
      baseRevision: 4 as never,
    });
    expect(envelope(history('redo', 3, 4)).command).toEqual({
      kind: 'redo',
      baseRevision: 4 as never,
    });
  });

  test('reads selections, with and without several ranges', () => {
    const many = {
      ...oneCell(2, 2),
      range: [2, 2, 3, 3],
      ranges: [
        [0, 0, 0, 0],
        [2, 2, 3, 3],
      ],
      activeRange: 1,
    };
    const env = envelope(
      edit(1, 1, [setValue('C3', number(1))], {
        selectionBefore: oneCell(0, 0),
        selectionAfter: many,
      })
    );
    const cmd = env.command as { selectionBefore: unknown; selectionAfter: unknown };
    expect(cmd.selectionBefore).toEqual(oneCell(0, 0));
    expect(cmd.selectionAfter).toEqual(many);
  });

  test('the cell text limit is the store limit', () => {
    expect(MAX_CELL_TEXT).toBe(32_767);
    const env = envelope(
      edit(1, 1, [setValue('A1', { type: 'string', value: 'x'.repeat(MAX_CELL_TEXT) })])
    );
    expect(env.requestId).toBe(1 as never);
  });
});

describe('decodeCommand: refusals', () => {
  test('bytes: size, UTF-8, byte order mark, JSON', () => {
    const ok = bytes(edit(1, 1, [setValue('A1', number(1))]));
    const limits = commandLimits({ maxInputBytes: ok.length - 1 })!;
    expect(refused(ok, limits)).toEqual({ code: 'too-large', field: 'body' });
    expect(decodeCommand(ok, commandLimits({ maxInputBytes: ok.length })!).ok).toBe(true);
    const bad = new Uint8Array([...ok]);
    bad[bad.length - 5] = 0xff;
    expect(refused(bad).code).toBe('malformed');
    expect(refused(new Uint8Array([0xef, 0xbb, 0xbf, ...ok]))).toEqual({
      code: 'malformed',
      field: 'body',
    });
    // An invalid byte inside a string is refused, never replaced.
    const inner = bytes(edit(1, 1, [setValue('A1', { type: 'string', value: 'a#b' })]));
    inner[inner.indexOf(0x23)] = 0xff;
    expect(refused(inner)).toEqual({ code: 'malformed', field: 'body' });
    expect(refused('{"protocol":1,')).toEqual({ code: 'malformed', field: 'body' });
    expect(refused('[1]')).toEqual({ code: 'malformed', field: 'body' });
    expect(refused('null')).toEqual({ code: 'malformed', field: 'body' });
    expect(refused('"text"')).toEqual({ code: 'malformed', field: 'body' });
    expect(decodeCommand('text' as unknown as Uint8Array).ok).toBe(false);
  });

  test('a lone surrogate in text is refused', () => {
    const json = JSON.stringify(
      edit(1, 1, [setValue('A1', { type: 'string', value: 'a\uD800b' })])
    );
    expect(json.includes('\\ud800')).toBe(true);
    expect(refused(json)).toEqual({ code: 'malformed', field: 'value' });
    const low = JSON.stringify(edit(1, 1, [setValue('A1', { type: 'string', value: '\uDC00' })]));
    expect(refused(low)).toEqual({ code: 'malformed', field: 'value' });
    const lows = JSON.stringify(
      edit(1, 1, [setValue('A1', { type: 'string', value: '\uDC00\uDC01' })])
    );
    expect(refused(lows)).toEqual({ code: 'malformed', field: 'value' });
    const end = JSON.stringify(edit(1, 1, [setValue('A1', { type: 'formula', text: 'A1\uD83D' })]));
    expect(refused(end)).toEqual({ code: 'malformed', field: 'value' });
    const sheet = JSON.stringify(edit(1, 1, [setValue('A1', number(1), 'S\uD800')]));
    expect(refused(sheet)).toEqual({ code: 'malformed', field: 'sheet' });
  });

  test('envelope fields', () => {
    const base = edit(1, 1, [setValue('A1', number(1))]);
    expect(refused({ ...base, protocol: 2 })).toEqual({ code: 'malformed', field: 'protocol' });
    expect(refused({ ...base, protocol: '1' })).toEqual({ code: 'malformed', field: 'protocol' });
    for (const requestId of [0, -1, 1.5, 2 ** 53, '1', null])
      expect(refused({ ...base, requestId })).toEqual({ code: 'malformed', field: 'requestId' });
    for (const baseRevision of [0, 1.5, 2 ** 53, '1'])
      expect(refused({ ...base, baseRevision })).toEqual({
        code: 'malformed',
        field: 'baseRevision',
      });
    for (const generation of ['', 'a b', 'é', 'x'.repeat(65), 7])
      expect(refused({ ...base, generation })).toEqual({ code: 'malformed', field: 'generation' });
    expect(decodeCommand(bytes({ ...base, generation: 'x'.repeat(64) })).ok).toBe(true);
    expect(refused({ ...base, kind: 'transact' })).toEqual({ code: 'malformed', field: 'kind' });
    expect(refused({ ...base, label: 'Typing' })).toEqual({ code: 'malformed', field: 'body' });
    const { generation: _, ...missing } = base;
    expect(refused(missing)).toEqual({ code: 'malformed', field: 'body' });
  });

  test('a __proto__ or constructor key is an unknown key', () => {
    const json = JSON.stringify(edit(1, 1, [setValue('A1', number(1))]));
    expect(refused(json.replace('{"protocol":1,', '{"__proto__":{"x":1},"protocol":1,')).code).toBe(
      'malformed'
    );
    expect(refused(json.replace('"ref":"A1"', '"ref":"A1","__proto__":null')).code).toBe(
      'malformed'
    );
    expect(refused(json.replace('{"type":"number"', '{"constructor":1,"type":"number"')).code).toBe(
      'malformed'
    );
    expect(({} as Record<string, unknown>).x).toBeUndefined();
  });

  test('undo and redo carry no operations or selections', () => {
    expect(refused({ ...history('undo', 1, 1), ops: [] })).toEqual({
      code: 'malformed',
      field: 'body',
    });
    expect(refused(history('undo', 1, 0))).toEqual({ code: 'malformed', field: 'baseRevision' });
    expect(refused(history('redo', 1, 1.5))).toEqual({ code: 'malformed', field: 'baseRevision' });
    expect(refused({ ...history('redo', 1, 1), selectionAfter: oneCell(0, 0) })).toEqual({
      code: 'malformed',
      field: 'body',
    });
  });

  test('operations: count, classes and shape', () => {
    expect(refused(edit(1, 1, []))).toEqual({ code: 'malformed', field: 'ops' });
    expect(refused({ ...edit(1, 1, []), ops: {} })).toEqual({ code: 'malformed', field: 'ops' });
    const limits = commandLimits({ maxOps: 2 })!;
    const three = edit(
      1,
      1,
      ['A1', 'A2', 'A3'].map((r) => setValue(r, number(1)))
    );
    expect(refused(three, limits)).toEqual({ code: 'too-large', field: 'ops' });
    expect(
      decodeCommand(
        bytes(
          edit(
            1,
            1,
            ['A1', 'A2'].map((r) => setValue(r, number(1)))
          )
        ),
        limits
      ).ok
    ).toBe(true);
    expect(refused(edit(1, 1, [{ op: 'clearFormats', sheet: 'Sheet1', ref: 'A1:B2' }]))).toEqual({
      code: 'unsupported-operation',
      field: 'op',
    });
    for (const op of [
      'restoreRow',
      'restoreParts',
      'restoreStyles',
      'setFullCalcOnLoad',
      'dropCalcChain',
      'setDimension',
      'setCellFormatIndex',
      'setFittedRowHeights',
    ])
      expect(refused(edit(1, 1, [setValue('A1', number(1)), { op }]))).toEqual({
        code: 'internal-operation',
        field: 'op',
      });
    expect(refused(edit(1, 1, [{ op: 'toString' }]))).toEqual({ code: 'malformed', field: 'op' });
    // A name that is no store operation never becomes setCellValue, even with its shape.
    expect(refused(edit(1, 1, [{ ...setValue('A1', number(1)), op: 'setCellValues' }]))).toEqual({
      code: 'malformed',
      field: 'op',
    });
    expect(refused(edit(1, 1, [{ op: '__proto__' }]))).toEqual({ code: 'malformed', field: 'op' });
    expect(refused(edit(1, 1, [7]))).toEqual({ code: 'malformed', field: 'op' });
    expect(refused(edit(1, 1, [{ op: 1 }]))).toEqual({ code: 'malformed', field: 'op' });
    expect(refused(edit(1, 1, [{ ...setValue('A1', number(1)), extra: 1 }]))).toEqual({
      code: 'malformed',
      field: 'op',
    });
    expect(
      refused(edit(1, 1, [setValue('A1', number(1)), setValue('A2', number(1), 'Sheet2')]))
    ).toEqual({
      code: 'mixed-sheets',
      field: 'sheet',
    });
    expect(
      refused(edit(1, 1, [setValue('A1', number(1), 'sheet1'), setValue('A2', number(1))])).code
    ).toBe('mixed-sheets');
    expect(refused(edit(1, 1, [setValue('A1', number(1), '')]))).toEqual({
      code: 'malformed',
      field: 'sheet',
    });
  });

  test('only cell writes and clears are accepted', () => {
    const names = classedOperations();
    expect(names.filter((n) => operationClass(n) === 'accept')).toEqual([
      'setCellValue',
      'clearValues',
    ]);
    expect(names.length).toBe(43);
    for (const name of [
      'createTable',
      'resizeTable',
      'appendTableRows',
      'renameTable',
      'renameTableColumn',
      'convertTableToRange',
      'deleteTable',
      'sortTable',
      'setTableFilter',
      'clearTableFilter',
      'reapplyTableFilter',
      'showTableRows',
      'setWorksheetFilter',
      'clearWorksheetFilter',
      'reapplyWorksheetFilter',
      'showWorksheetFilterRows',
      'sortWorksheetFilter',
    ]) {
      expect(operationClass(name)).toBe('unsupported');
    }
    for (const name of names) {
      if (name === 'setCellValue' || name === 'clearValues') continue;
      const out = refused(edit(1, 1, [{ op: name, sheet: 'Sheet1', ref: 'A1' }]));
      expect(out.code).toBe(
        operationClass(name) === 'internal' ? 'internal-operation' : 'unsupported-operation'
      );
    }
    expect(operationClass('hasOwnProperty')).toBeUndefined();
  });

  test('references are canonical cells in the grid', () => {
    for (const ref of [
      'a1',
      '$A$1',
      'A01',
      'A0',
      'XFE1',
      'A1048577',
      'A1:B2',
      'Sheet1!A1',
      '',
      'A',
      '1',
      ' A1',
      'XFD10485760',
    ])
      expect(refused(edit(1, 1, [setValue(ref, number(1))]))).toEqual({
        code: 'malformed',
        field: 'ref',
      });
    expect(decodeCommand(bytes(edit(1, 1, [setValue('XFD1048576', number(1))]))).ok).toBe(true);
    expect(refused(edit(1, 1, [setValue(5 as unknown as string, number(1))]))).toEqual({
      code: 'malformed',
      field: 'ref',
    });
  });

  test('cell values', () => {
    const bad: unknown[] = [
      { type: 'number', value: '1' },
      { type: 'number', value: null },
      { type: 'number' },
      { type: 'number', value: 1, extra: 1 },
      { type: 'string', value: 1 },
      { type: 'boolean', value: 'true' },
      { type: 'formula', text: '' },
      { type: 'formula', value: 'A1' },
      { type: 'date', iso: '2024-02-30' },
      { type: 'date', iso: '2024-03-01Z' },
      { type: 'date', iso: 20240301 },
      { type: 'empty', value: null },
      { type: 'error', value: '#N/A' },
      { type: 'inlineStr', value: 'x' },
      'x',
      null,
      [],
    ];
    for (const value of bad)
      expect(refused(edit(1, 1, [setValue('A1', value)]))).toEqual({
        code: 'malformed',
        field: 'value',
      });
    // JSON can name a number past the double range: it reads as Infinity.
    const json = JSON.stringify(edit(1, 1, [setValue('A1', number(1))])).replace(
      '"value":1}',
      '"value":1e400}'
    );
    expect(refused(json)).toEqual({ code: 'malformed', field: 'value' });
    expect(
      refused(
        edit(1, 1, [setValue('A1', { type: 'string', value: 'x'.repeat(MAX_CELL_TEXT + 1) })])
      )
    ).toEqual({
      code: 'too-large',
      field: 'value',
    });
    expect(
      refused(edit(1, 1, [setValue('A1', { type: 'formula', text: '1'.repeat(8193) })]))
    ).toEqual({
      code: 'too-large',
      field: 'value',
    });
    expect(
      decodeCommand(
        bytes(edit(1, 1, [setValue('A1', { type: 'formula', text: '1'.repeat(8192) })]))
      ).ok
    ).toBe(true);
  });

  test('selections', () => {
    const op = [setValue('A1', number(1))];
    const sel = (s: unknown) => refused(edit(1, 1, op, { selectionAfter: s }));
    expect(sel(null)).toEqual({ code: 'malformed', field: 'selection' });
    expect(sel({ ...oneCell(0, 0), extra: 1 })).toEqual({ code: 'malformed', field: 'selection' });
    expect(sel({ ...oneCell(0, 0), active: { row: 1, col: 0 } })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), range: [1, 0, 0, 0] })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), range: [0, 0, 0] })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), range: [0, 0, 0, 0, 0] })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    // The active cell on each side outside the range.
    const around = { ...oneCell(5, 5), range: [4, 4, 6, 6] };
    expect(decodeCommand(bytes(edit(1, 1, op, { selectionAfter: around }))).ok).toBe(true);
    for (const active of [
      { row: 3, col: 5 },
      { row: 7, col: 5 },
      { row: 5, col: 3 },
      { row: 5, col: 7 },
    ])
      expect(sel({ ...around, active })).toEqual({ code: 'malformed', field: 'selection' });
    // An inverted range in the list, while the active range is valid.
    expect(
      sel({
        ...oneCell(0, 0),
        ranges: [
          [0, 0, 0, 0],
          [2, 2, 1, 1],
        ],
        activeRange: 0,
      })
    ).toEqual({ code: 'malformed', field: 'selection' });
    expect(
      sel({
        ...oneCell(0, 0),
        ranges: [
          [0, 0, 0, 0],
          [2, 2, 2, 1],
        ],
        activeRange: 0,
      })
    ).toEqual({ code: 'malformed', field: 'selection' });
    expect(sel({ ...oneCell(0, 0), anchor: { row: -1, col: 0 } })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), focus: { row: 0, col: 16384 } })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), anchor: { row: 1048576, col: 0 } })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), anchor: { row: 0.5, col: 0 } })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), sheet: '' })).toEqual({ code: 'malformed', field: 'selection' });
    expect(
      sel({
        ...oneCell(0, 0),
        ranges: [
          [0, 0, 0, 0],
          [1, 1, 1, 1],
        ],
      })
    ).toEqual({ code: 'malformed', field: 'selection' });
    expect(sel({ ...oneCell(0, 0), activeRange: 0 })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(sel({ ...oneCell(0, 0), ranges: [[0, 0, 0, 0]], activeRange: 0 })).toEqual({
      code: 'malformed',
      field: 'selection',
    });
    expect(
      sel({
        ...oneCell(0, 0),
        ranges: [
          [0, 0, 0, 0],
          [1, 1, 1, 1],
        ],
        activeRange: 2,
      })
    ).toEqual({ code: 'malformed', field: 'selection' });
    expect(
      sel({
        ...oneCell(0, 0),
        ranges: [
          [1, 1, 1, 1],
          [2, 2, 2, 2],
        ],
        activeRange: 0,
      })
    ).toEqual({ code: 'malformed', field: 'selection' });
    const many = Array.from({ length: 65 }, (_, i) => [i, 0, i, 0]);
    expect(sel({ ...oneCell(0, 0), ranges: many, activeRange: 0 })).toEqual({
      code: 'too-many-ranges',
      field: 'selection',
    });
    const kept = many.slice(0, 64);
    expect(
      decodeCommand(
        bytes(
          edit(1, 1, op, { selectionAfter: { ...oneCell(0, 0), ranges: kept, activeRange: 0 } })
        )
      ).ok
    ).toBe(true);
  });

  test('a command whose record cannot fit one frame is refused before any digest', () => {
    const value = { type: 'string', value: '\u0001'.repeat(30_000) };
    const ops = Array.from({ length: 2 }, (_, i) => setValue(`A${i + 1}`, value));
    const input = bytes(edit(1, 1, ops));
    // The input fits; the record does not.
    const limits = commandLimits({ maxInputBytes: input.length, maxRecordBytes: input.length })!;
    expect(refused(input, limits)).toEqual({ code: 'too-large', field: 'body' });
    expect(
      decodeCommand(
        input,
        commandLimits({ maxInputBytes: input.length, maxRecordBytes: input.length + 400 })!
      ).ok
    ).toBe(true);
  });

  test('isSessionGeneration', () => {
    expect(isSessionGeneration(GEN)).toBe(true);
    expect(isSessionGeneration('')).toBe(false);
    expect(isSessionGeneration('a b')).toBe(false);
    expect(isSessionGeneration(1)).toBe(false);
  });
});

describe('commandLimits', () => {
  test('validates overrides', () => {
    expect(commandLimits()).toEqual(DEFAULT_COMMAND_LIMITS);
    expect(commandLimits({ receiptWindow: 4 })!.receiptWindow).toBe(4);
    expect(commandLimits({ receiptWindow: 0 })).toBeNull();
    expect(commandLimits({ receiptWindow: 1.5 })).toBeNull();
    expect(commandLimits({ receiptWindow: 4097 })).toBeNull();
    expect(commandLimits({ maxOps: 4097 })).toBeNull();
    expect(commandLimits({ maxInputBytes: 512 * 1024 + 1 })).toBeNull();
    expect(commandLimits({ maxRecordBytes: 1020 * 1024 + 1 })).toBeNull();
    expect(commandLimits({ maxGenerationLength: 257 })).toBeNull();
    expect(commandLimits({ maxRecordBytes: 1000, maxInputBytes: 1001 })).toBeNull();
    expect(commandLimits({ unknown: 1 })).toBeNull();
    expect(commandLimits(null)).toBeNull();
    expect(commandLimits([])).toBeNull();
    expect(commandLimits({ receiptWindow: '4' })).toBeNull();
    expect(Object.isFrozen(commandLimits({}))).toBe(true);
  });
});
