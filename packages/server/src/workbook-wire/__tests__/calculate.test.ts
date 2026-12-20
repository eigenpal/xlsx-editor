/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { calculationRequestLimits } from '../../workbook-calculation/request/types';
import {
  CALCULATION_COMMAND_FIXED_BYTES,
  CALCULATION_COMMAND_MAX_BYTES,
  COALESCING_KEY_PREFIX,
  calculationIdentity,
  decodeCalculationCommand,
  decodeCalculationContent,
  encodeCalculationCommand,
  encodeCalculationContent,
} from '../calculate';

const hex = (b: Uint8Array) => Buffer.from(b).toString('hex');
const sha = (b: Uint8Array) => createHash('sha256').update(b).digest('hex');
const port = async (b: Uint8Array) => new Uint8Array(createHash('sha256').update(b).digest());
const GENERATION = '00112233445566778899aabbccddeeff';

const cell = {
  revision: 4,
  job: 'explicit',
  mode: 'manual',
  scope: { kind: 'cell', sheet: 1, row: 5, col: 6 },
};
const area = (areas: readonly object[], fields: Record<string, unknown> = {}) => ({
  revision: 9,
  job: 'explicit',
  mode: 'auto',
  scope: { kind: 'area', sheet: 0, areas },
  ...fields,
});
const A = { r0: 0, c0: 0, r1: 3, c1: 2 };
const B = { r0: 10, c0: 1, r1: 10, c1: 4 };

/** Every request shape, each in its canonical form. */
const samples: readonly unknown[] = [
  cell,
  { revision: 1, job: 'explicit', mode: 'manual', scope: { kind: 'workbook' } },
  { revision: 2, job: 'automatic', mode: 'auto', scope: { kind: 'full' } },
  { revision: 2 ** 40 + 3, job: 'save', mode: 'autoNoTable', scope: { kind: 'rebuild' } },
  {
    revision: 5,
    job: 'explicit',
    mode: 'manual',
    scope: { kind: 'sheet', sheet: 65_534, allFormulas: true },
  },
  {
    revision: 5,
    job: 'explicit',
    mode: 'manual',
    scope: { kind: 'sheet', sheet: 3, allFormulas: false },
  },
  area([A, B]),
  area([{ r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 }]),
];

describe('the calculation request content', () => {
  test('has the layout of its specification', () => {
    // Magic "XCLQ", version 1, job explicit, mode manual, scope cell, no flag, reserved, no area;
    // sheet 1, row 5, column 6, revision 4 as U53.
    expect(hex(encodeCalculationContent(cell)!)).toBe(
      '58434c51' +
        '01' +
        '01' +
        '01' +
        '05' +
        '00' +
        '00' +
        '0000' +
        '00000001' +
        '00000005' +
        '00000006' +
        '00000000' +
        '00000004'
    );
    const two = encodeCalculationContent(area([B, A]))!;
    expect(hex(two.subarray(0, 12))).toBe(
      '58434c51' + '01' + '01' + '02' + '06' + '00' + '00' + '0002'
    );
    expect(hex(two.subarray(32))).toBe(
      '00000000' +
        '00000000' +
        '00000003' +
        '00000002' +
        '0000000a' +
        '00000001' +
        '0000000a' +
        '00000004'
    );
  });

  test('round-trips every shape and encodes each decoded value to the same bytes', () => {
    for (const s of samples) {
      const bytes = encodeCalculationContent(s)!;
      const back = decodeCalculationContent(bytes)!;
      expect(back).toStrictEqual(s as never);
      expect(hex(encodeCalculationContent(back)!)).toBe(hex(bytes));
      expect(Object.isFrozen(back) && Object.isFrozen(back.scope)).toBe(true);
    }
  });

  test('writes one encoding for one meaning', () => {
    const one = encodeCalculationContent(area([A, B]))!;
    expect(hex(encodeCalculationContent(area([B, A, { ...A }]))!)).toBe(hex(one));
    const single = { r0: 5, c0: 6, r1: 5, c1: 6 };
    expect(
      hex(
        encodeCalculationContent({ ...cell, scope: { kind: 'area', sheet: 1, areas: [single] } })!
      )
    ).toBe(hex(encodeCalculationContent(cell)!));
    expect(encodeCalculationContent({ ...cell, job: 'later' })).toBeNull();
  });

  test('refuses every byte change that is not another canonical content', () => {
    for (const s of samples) {
      const bytes = encodeCalculationContent(s)!;
      for (let i = 0; i < bytes.length; i += 1) {
        for (const flip of [0x01, 0x80, 0xff]) {
          const changed = Uint8Array.from(bytes);
          changed[i] ^= flip;
          const read = decodeCalculationContent(changed);
          if (read !== null) expect(hex(encodeCalculationContent(read)!)).toBe(hex(changed));
        }
      }
      expect(decodeCalculationContent(bytes.subarray(0, bytes.length - 1))).toBeNull();
      expect(decodeCalculationContent(Uint8Array.of(...bytes, 0))).toBeNull();
    }
  });

  const content = (edit: (b: Uint8Array, v: DataView) => void, from: unknown = area([A, B])) => {
    const b = Uint8Array.from(encodeCalculationContent(from)!);
    edit(b, new DataView(b.buffer));
    return decodeCalculationContent(b);
  };
  const faults: readonly (readonly [string, (b: Uint8Array, v: DataView) => void, unknown?])[] = [
    ['another magic', (b) => (b[0] = 0x59)],
    ['another version', (b) => (b[4] = 2)],
    ['job 0', (b) => (b[5] = 0)],
    ['job past the list', (b) => (b[5] = 4)],
    ['mode past the list', (b) => (b[6] = 4)],
    ['scope past the list', (b) => (b[7] = 7)],
    ['a flag on an area', (b) => (b[8] = 1)],
    ['an unknown flag on a sheet', (b) => (b[8] = 2), samples[4]],
    ['a reserved byte', (b) => (b[9] = 1)],
    ['a sheet on a workbook scope', (b, v) => v.setUint32(12, 1), samples[1]],
    ['a row on an area', (_b, v) => v.setUint32(16, 1)],
    ['a row past the grid', (_b, v) => v.setUint32(16, 1_048_576), cell],
    ['revision 0', (_b, v) => v.setUint32(28, 0), cell],
    ['a revision high word past U53', (_b, v) => v.setUint32(24, 0x20_0000), cell],
    ['an area count without areas', (_b, v) => v.setUint16(10, 3)],
    ['areas out of order', (b) => b.set([...b.subarray(48, 64), ...b.subarray(32, 48)], 32)],
    ['a duplicate area', (b) => b.set(b.subarray(32, 48), 48)],
    ['a reversed area', (_b, v) => v.setUint32(32, 4)],
    ['an area past the grid', (_b, v) => v.setUint32(44, 16_384)],
  ];
  for (const [name, edit, from] of faults)
    test(`refuses ${name}`, () => expect(content(edit, from)).toBeNull());

  test('refuses a single single-cell area, which is spelled as a cell', () => {
    const b = Uint8Array.from(encodeCalculationContent(area([A]))!);
    const v = new DataView(b.buffer);
    v.setUint32(40, 0);
    v.setUint32(44, 0);
    expect(decodeCalculationContent(b)).toBeNull();
  });

  test('keeps the area bound of its limits', () => {
    const lower = calculationRequestLimits({ maxTargetAreas: 1 })!;
    const bytes = encodeCalculationContent(area([A, B]))!;
    expect(decodeCalculationContent(bytes, lower)).toBeNull();
    expect(encodeCalculationContent(area([A, B]), lower)).toBeNull();
  });
});

describe('the calculation command', () => {
  const command = { request: cell, writerToken: 7, generation: GENERATION };

  test('has the layout of its specification and holds the content', () => {
    const bytes = encodeCalculationCommand(command as never)!;
    expect(hex(bytes.subarray(0, CALCULATION_COMMAND_FIXED_BYTES))).toBe(
      '58434c43' + '01000000' + '00000000' + '00000007' + GENERATION
    );
    expect(hex(bytes.subarray(CALCULATION_COMMAND_FIXED_BYTES))).toBe(
      hex(encodeCalculationContent(cell)!)
    );
    const back = decodeCalculationCommand(bytes)!;
    expect(back.command).toStrictEqual(command as never);
    expect(hex(back.content)).toBe(hex(encodeCalculationContent(cell)!));
    expect(back.content.buffer).not.toBe(bytes.buffer);
  });

  test('an unvalidated override cannot raise the protocol ceiling', () => {
    const tooHigh = { maxTargetAreas: 65 };
    const tooMany = area(Array.from({ length: 65 }, (_, i) => ({ r0: i, c0: 0, r1: i, c1: 1 })));
    expect(encodeCalculationCommand({ ...command, request: tooMany } as never, tooHigh)).toBeNull();
    expect(encodeCalculationContent(tooMany, tooHigh)).toBeNull();
    expect(
      decodeCalculationCommand(encodeCalculationCommand(command as never)!, tooHigh)
    ).toBeNull();
    expect(decodeCalculationContent(encodeCalculationContent(cell)!, tooHigh)).toBeNull();
  });
  test('keeps the most bytes of a command bounded', () => {
    const most = Array.from({ length: 64 }, (_, i) => ({ r0: i, c0: 0, r1: i, c1: 1 }));
    const bytes = encodeCalculationCommand({ ...command, request: area(most) } as never)!;
    expect(bytes.byteLength).toBe(CALCULATION_COMMAND_MAX_BYTES);
    expect(decodeCalculationCommand(Uint8Array.of(...bytes, 0))).toBeNull();
    expect(decodeCalculationCommand(bytes.subarray(0, CALCULATION_COMMAND_FIXED_BYTES))).toBeNull();
  });

  test('refuses session fields outside their rules', () => {
    for (const bad of [
      { ...command, writerToken: 0 },
      { ...command, writerToken: 2 ** 53 },
      { ...command, generation: GENERATION.toUpperCase() },
      { ...command, generation: GENERATION.slice(2) },
      { ...command, request: { ...cell, revision: 0 } },
      null,
    ])
      expect(encodeCalculationCommand(bad as never)).toBeNull();
    const bytes = encodeCalculationCommand(command as never)!;
    for (const i of [0, 4, 5, 6, 7]) {
      const changed = Uint8Array.from(bytes);
      changed[i] ^= 0x01;
      expect(decodeCalculationCommand(changed)).toBeNull();
    }
    const zero = Uint8Array.from(bytes);
    zero.fill(0, 8, 16);
    expect(decodeCalculationCommand(zero)).toBeNull();
  });
});

describe('the identity of a request', () => {
  const id = async (r: unknown) => (await calculationIdentity(encodeCalculationContent(r)!, port))!;

  test('is the SHA-256 of the content, and of the content without its revision', async () => {
    const bytes = encodeCalculationContent(cell)!;
    const keyed = Uint8Array.from(bytes);
    keyed.fill(0, 24, 32);
    expect(await id(cell)).toStrictEqual({
      contentDigest: sha(bytes),
      coalescingKey: COALESCING_KEY_PREFIX + sha(keyed),
    });
    // The default port is Web Crypto and gives the same values.
    expect(await calculationIdentity(bytes)).toStrictEqual(await id(cell));
    expect((await id(cell)).coalescingKey.length).toBeLessThanOrEqual(256);
  });

  test('joins only requests for the same work', async () => {
    const one = await id(area([A, B]));
    // A retry and another spelling of the same targets.
    expect(await id(area([B, A]))).toStrictEqual(one);
    // A newer revision: another request content, the same run.
    const newer = await id(area([A, B], { revision: 10 }));
    expect(newer.contentDigest).not.toBe(one.contentDigest);
    expect(newer.coalescingKey).toBe(one.coalescingKey);
    // Any other target, sheet, job or mode: another run.
    for (const other of [
      area([A]),
      area([A, { ...B, c1: 5 }]),
      { ...area([A, B]), scope: { kind: 'area', sheet: 1, areas: [A, B] } },
      area([A, B], { job: 'automatic' }),
      area([A, B], { mode: 'autoNoTable' }),
      { ...area([A, B]), scope: { kind: 'full' } },
    ])
      expect((await id(other)).coalescingKey).not.toBe(one.coalescingKey);
    const sheet = {
      revision: 3,
      job: 'explicit',
      mode: 'manual',
      scope: { kind: 'sheet', sheet: 0, allFormulas: false },
    };
    const all = { ...sheet, scope: { ...sheet.scope, allFormulas: true } };
    expect((await id(sheet)).coalescingKey).not.toBe((await id(all)).coalescingKey);
  });

  test('gives no identity for bytes that are not a content, or when the port fails', async () => {
    const bytes = encodeCalculationContent(cell)!;
    const bad = Uint8Array.from(bytes);
    bad[9] = 1;
    expect(await calculationIdentity(bad, port)).toBeNull();
    expect(
      await calculationIdentity(bytes, async () => {
        throw new Error('down');
      })
    ).toBeNull();
    expect(await calculationIdentity(bytes, async () => new Uint8Array(31))).toBeNull();
  });

  test('gives the port owned copies', async () => {
    const bytes = encodeCalculationContent(cell)!;
    const before = hex(bytes);
    await calculationIdentity(bytes, async (b) => {
      b.fill(0xff);
      return new Uint8Array(32);
    });
    expect(hex(bytes)).toBe(before);
  });
});
