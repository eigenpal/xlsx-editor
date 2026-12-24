/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save command and save header codecs (server task 2.4): round trips of each shape, the
// boundaries of every number, refusals of unknown or repeated codes, corruption of every byte of
// an encoding, and immunity to a later change of the caller's value or bytes.
import { describe, expect, test } from 'bun:test';
import { UNSUPPORTED_REASONS } from '../../formula-engine/reasons';
import {
  SAVE_COMMAND_BYTES,
  SAVE_HEADER_BYTES,
  decodeSaveCommand,
  decodeSaveHeader,
  encodeSaveCommand,
  encodeSaveHeader,
} from '../save';
import type {
  CopyPosition,
  RefusedHeader,
  SaveCommand,
  SavedHeader,
  SaveHeader,
} from '../save-types';

const GiB = 1024 * 1024 * 1024;
const GEN = '0123456789abcdef0123456789abcdef';
const SHA = 'a'.repeat(32) + '0123456789abcdef'.repeat(2);

const command: SaveCommand = {
  revision: 7,
  generation: GEN,
  writerToken: 3,
  maxOutputBytes: 1024,
  kind: 'plain',
  unattended: false,
  calculated: false,
};

const saved: SavedHeader = {
  ok: true,
  revision: 9,
  caches: 'current',
  incomplete: true,
  written: 12,
  unresolved: 3,
  listed: [
    { sheet: 0, row: 0, col: 1, reason: 'function-not-calculated' },
    { sheet: 0, row: 4, col: 0, reason: 'circular-reference' },
    { sheet: 2, row: 0, col: 0, reason: 'unreadable-formula' },
  ],
  uncached: 1,
  bytes: 4096,
  sha256: SHA,
};

const refused: RefusedHeader = {
  ok: false,
  revision: 9,
  failure: 'calculation-required',
  offers: ['calculate-and-save', 'stale-save'],
};

/** Encode, decode, and encode again: the same bytes, an equal frozen value. */
function roundCommand(v: SaveCommand) {
  const bytes = encodeSaveCommand(v);
  if (bytes === null) throw new Error(`refused ${JSON.stringify(v)}`);
  expect(bytes.byteLength).toBe(SAVE_COMMAND_BYTES);
  const back = decodeSaveCommand(bytes);
  expect(back).toEqual(v);
  expect(Object.isFrozen(back)).toBe(true);
  expect(encodeSaveCommand(back!)).toEqual(bytes);
  return bytes;
}

function roundHeader(v: SaveHeader) {
  const bytes = encodeSaveHeader(v);
  if (bytes === null) throw new Error(`refused ${JSON.stringify(v).slice(0, 200)}`);
  expect(bytes.byteLength).toBe(SAVE_HEADER_BYTES);
  const back = decodeSaveHeader(bytes);
  expect(back).toEqual(v);
  expect(Object.isFrozen(back)).toBe(true);
  expect(encodeSaveHeader(back!)).toEqual(bytes);
  return bytes;
}

/** `n` positions in canonical order, one per row of sheet 0. */
const positions = (n: number): CopyPosition[] =>
  Array.from({ length: n }, (_, i) => ({
    sheet: 0,
    row: i,
    col: 0,
    reason: UNSUPPORTED_REASONS[i % UNSUPPORTED_REASONS.length]!,
  }));

/** Every one-byte change of `bytes` decodes to null, or to a value that encodes to the changed bytes. */
function expectCanonical(
  bytes: Uint8Array,
  decode: (b: Uint8Array) => unknown,
  encode: (v: never) => Uint8Array | null
) {
  let accepted = 0;
  for (let i = 0; i < bytes.byteLength; i += 1)
    for (const flip of [0x01, 0x80, 0xff]) {
      const changed = bytes.slice();
      changed[i] = changed[i]! ^ flip;
      const value = decode(changed);
      if (value === null) continue;
      accepted += 1;
      expect(encode(value as never)).toEqual(changed);
    }
  return accepted;
}

describe('save command', () => {
  test('round trips each kind, every flag and the bounds of every number', () => {
    expect(SAVE_COMMAND_BYTES).toBe(48);
    for (const kind of ['plain', 'stale-save', 'calculate-and-save', 'after-calculation'] as const)
      for (const unattended of [false, true])
        for (const calculated of [false, true])
          roundCommand({ ...command, kind, unattended, calculated });
    roundCommand({ ...command, revision: 1, writerToken: 1, maxOutputBytes: 1 });
    roundCommand({
      ...command,
      revision: 0xffff_ffff,
      writerToken: Number.MAX_SAFE_INTEGER,
      maxOutputBytes: GiB,
      generation: 'f'.repeat(32),
    });
  });

  test('refuses a value outside its rules', () => {
    const bad: Partial<Record<keyof SaveCommand, unknown[]>> = {
      revision: [0, -1, 1.5, 0x1_0000_0000, Number.NaN, '7'],
      generation: [
        GEN.toUpperCase(),
        'A' + GEN.slice(1),
        '0' + 'A' + GEN.slice(2),
        GEN.slice(1),
        GEN + '0',
        'g'.repeat(32),
        '',
        7,
      ],
      writerToken: [0, -1, 2.5, Number.MAX_SAFE_INTEGER + 1, Number.POSITIVE_INFINITY],
      maxOutputBytes: [0, GiB + 1, 1.5, -1],
      kind: ['save', 'PLAIN', '', null],
      unattended: [0, 1, 'true', null],
      calculated: [0, 1, 'true', null, undefined],
    };
    for (const [field, values] of Object.entries(bad))
      for (const value of values!)
        expect([
          field,
          value,
          encodeSaveCommand({ ...command, [field]: value } as SaveCommand),
        ]).toEqual([field, value, null]);
    expect(encodeSaveCommand(null as unknown as SaveCommand)).toBeNull();
  });

  test('decodes only the exact canonical bytes', () => {
    const bytes = roundCommand(command);
    for (const length of [0, SAVE_COMMAND_BYTES - 1, SAVE_COMMAND_BYTES + 1])
      expect(decodeSaveCommand(new Uint8Array(length))).toBeNull();
    expect(decodeSaveCommand([...bytes] as unknown as Uint8Array)).toBeNull();
    const accepted = expectCanonical(bytes, decodeSaveCommand, encodeSaveCommand);
    // Only fields with free values can change and still decode: no reserved or magic byte.
    expect(accepted).toBeGreaterThan(0);
    for (const at of [0, 1, 2, 3, 4, 12, 13, 14, 15]) {
      const changed = bytes.slice();
      changed[at] = changed[at]! ^ 1;
      expect([at, decodeSaveCommand(changed)]).toEqual([at, null]);
    }
    // Kind 0 and 5, a flag of 2, a token of 0, a high word past 0x1fffff and a bound past 1 GiB.
    const set = (at: number, v: number) => {
      const changed = bytes.slice();
      changed[at] = v;
      return decodeSaveCommand(changed);
    };
    expect([set(5, 0), set(5, 5), set(6, 2), set(7, 2)]).toEqual([null, null, null, null]);
    const zeroToken = bytes.slice();
    zeroToken.fill(0, 16, 24);
    expect(decodeSaveCommand(zeroToken)).toBeNull();
    const highToken = bytes.slice();
    new DataView(highToken.buffer).setUint32(16, 0x20_0000);
    expect(decodeSaveCommand(highToken)).toBeNull();
    const bigBound = bytes.slice();
    new DataView(bigBound.buffer).setUint32(24, 0);
    new DataView(bigBound.buffer).setUint32(28, GiB + 1);
    expect(decodeSaveCommand(bigBound)).toBeNull();
  });

  test('is immune to a later change of the value or of the bytes', () => {
    const value = { ...command };
    const bytes = encodeSaveCommand(value)!;
    value.revision = 8;
    expect(decodeSaveCommand(bytes)).toEqual(command);
    const decoded = decodeSaveCommand(bytes)!;
    bytes.fill(0);
    expect(decoded).toEqual(command);
    // Each field is read once: a getter that changes cannot make a mixed encoding.
    let reads = 0;
    const tricky = {
      ...command,
      get revision() {
        reads += 1;
        return reads === 1 ? 7 : 0;
      },
    };
    expect(decodeSaveCommand(encodeSaveCommand(tricky)!)).toEqual(command);
    expect(reads).toBe(1);
  });
});

describe('save header', () => {
  test('round trips each shape, the bounds and a full position list', () => {
    expect(SAVE_HEADER_BYTES).toBe(4224);
    roundHeader(saved);
    roundHeader({ ...saved, unresolved: null });
    roundHeader({ ...saved, incomplete: false, unresolved: 0, listed: [] });
    roundHeader({
      ...saved,
      caches: 'none',
      incomplete: null,
      written: 0,
      unresolved: null,
      listed: [],
      uncached: 0,
    });
    roundHeader({ ...saved, caches: 'kept', unresolved: null, listed: [], written: 4 });
    roundHeader({ ...saved, unresolved: 256, listed: positions(256) });
    roundHeader({
      ...saved,
      revision: 0xffff_ffff,
      bytes: GiB,
      written: Number.MAX_SAFE_INTEGER,
      uncached: Number.MAX_SAFE_INTEGER,
      unresolved: Number.MAX_SAFE_INTEGER,
      listed: [
        { sheet: 0, row: 0, col: 0, reason: 'no-clock' },
        { sheet: 65_534, row: 1_048_575, col: 16_383, reason: 'text-locale' },
      ],
    });
    roundHeader({ ...saved, bytes: 1, revision: 1 });
    for (const reason of UNSUPPORTED_REASONS)
      roundHeader({ ...saved, listed: [{ sheet: 1, row: 2, col: 3, reason }] });
  });

  test('round trips every failure with the offers it allows', () => {
    roundHeader(refused);
    roundHeader({ ...refused, offers: ['stale-save', 'calculate-and-save'] });
    roundHeader({ ...refused, failure: 'calculation-failed', offers: ['calculate-and-save'] });
    roundHeader({ ...refused, failure: 'calculation-unavailable', offers: ['stale-save'] });
    for (const failure of [
      'calculation-required',
      'unattended-stale',
      'calculation-failed',
      'calculation-unavailable',
      'stale-revision',
      'lease-lost',
      'busy',
      'too-large',
      'unsupported',
      'save-failed',
    ] as const)
      roundHeader({ ok: false, revision: 1, failure, offers: [] });
  });

  test('refuses a saved header outside its rules', () => {
    const bad: [string, Partial<SavedHeader> | Record<string, unknown>][] = [
      ['revision 0', { revision: 0 }],
      ['revision 2^32', { revision: 0x1_0000_0000 }],
      ['bytes 0', { bytes: 0 }],
      ['bytes past 1 GiB', { bytes: GiB + 1 }],
      ['upper-case digest', { sha256: SHA.toUpperCase() }],
      ['one upper-case digit', { sha256: 'A' + SHA.slice(1) }],
      ['short digest', { sha256: SHA.slice(2) }],
      ['unknown caches', { caches: 'all' }],
      ['negative written', { written: -1 }],
      ['fractional uncached', { uncached: 0.5 }],
      ['unsafe unresolved', { unresolved: 2 ** 53 }],
      ['incomplete as a number', { incomplete: 1 }],
      ['257 positions', { unresolved: 300, listed: positions(257) }],
      ['more positions than unresolved', { unresolved: 2 }],
      ['repeated position', { listed: [saved.listed[0]!, saved.listed[0]!] }],
      ['positions out of order', { listed: [saved.listed[1]!, saved.listed[0]!] }],
      ['sheet 65535', { listed: [{ sheet: 65_535, row: 0, col: 0, reason: 'no-clock' }] }],
      ['row 1048576', { listed: [{ sheet: 0, row: 1_048_576, col: 0, reason: 'no-clock' }] }],
      ['column 16384', { listed: [{ sheet: 0, row: 0, col: 16_384, reason: 'no-clock' }] }],
      ['negative row', { listed: [{ sheet: 0, row: -1, col: 0, reason: 'no-clock' }] }],
      ['unknown reason', { listed: [{ sheet: 0, row: 0, col: 0, reason: 'other' }] }],
      ['positions not an array', { listed: { length: 0 } }],
      ['none with flags', { caches: 'none', unresolved: null, listed: [] }],
      [
        'none with writes',
        { caches: 'none', incomplete: null, written: 1, unresolved: null, listed: [], uncached: 0 },
      ],
      ['current with no flag', { incomplete: null }],
      ['kept and complete', { caches: 'kept', incomplete: false, unresolved: null, listed: [] }],
      ['kept with a count', { caches: 'kept', unresolved: 0, listed: [] }],
      ['complete with unresolved cells', { incomplete: false }],
    ];
    for (const [label, change] of bad)
      expect([label, encodeSaveHeader({ ...saved, ...change } as SaveHeader)]).toEqual([
        label,
        null,
      ]);
  });

  test('refuses a refused header outside its rules', () => {
    const bad: [string, Record<string, unknown>][] = [
      ['revision 0', { revision: 0 }],
      ['unknown failure', { failure: 'lost' }],
      ['unknown offer', { offers: ['retry'] }],
      ['repeated offer', { offers: ['stale-save', 'stale-save'] }],
      ['offer for a lost lease', { failure: 'lease-lost', offers: ['stale-save'] }],
      [
        'calculation offered with no snapshot',
        { failure: 'calculation-unavailable', offers: ['calculate-and-save'] },
      ],
      ['offers not an array', { offers: 'stale-save' }],
      ['ok not a boolean', { ok: 0 }],
    ];
    for (const [label, change] of bad)
      expect([label, encodeSaveHeader({ ...refused, ...change } as SaveHeader)]).toEqual([
        label,
        null,
      ]);
  });

  test('decodes only the exact canonical bytes', () => {
    for (const length of [0, SAVE_HEADER_BYTES - 1, SAVE_HEADER_BYTES + 1])
      expect(decodeSaveHeader(new Uint8Array(length))).toBeNull();
    for (const v of [saved, refused, { ...saved, unresolved: 256, listed: positions(256) }]) {
      const bytes = roundHeader(v as SaveHeader);
      expectCanonical(bytes, decodeSaveHeader, encodeSaveHeader);
    }
    const bytes = roundHeader(saved);
    const view = (b: Uint8Array) => new DataView(b.buffer);
    const variant = (edit: (b: Uint8Array) => void) => {
      const changed = bytes.slice();
      edit(changed);
      return decodeSaveHeader(changed);
    };
    expect(variant((b) => (b[5] = 3))).toBeNull(); // Unknown tag.
    expect(variant((b) => (b[16] = 4))).toBeNull(); // Unknown caches.
    expect(variant((b) => (b[17] = 3))).toBeNull(); // Unknown flag.
    expect(variant((b) => view(b).setUint16(20, 257))).toBeNull(); // Count past the slots.
    expect(variant((b) => view(b).setUint16(20, 2))).toBeNull(); // A filled slot past the count.
    // The next code, and no code, are unknown reasons.
    expect(variant((b) => (b[128 + 12] = UNSUPPORTED_REASONS.length + 1))).toBeNull();
    expect(variant((b) => (b[128 + 12] = 0))).toBeNull();
    expect(variant((b) => (b[128 + 13] = 1))).toBeNull(); // Reserved byte of a slot.
    expect(variant((b) => (b[SAVE_HEADER_BYTES - 1] = 1))).toBeNull(); // Unused slot.
    expect(variant((b) => view(b).setUint32(48, 0x20_0000))).toBeNull(); // U53 high word.
    expect(variant((b) => (b[18] = 0))).toBeNull(); // A count with no count flag.
    const refusedBytes = roundHeader(refused);
    const changedRefused = (edit: (b: Uint8Array) => void) => {
      const changed = refusedBytes.slice();
      edit(changed);
      return decodeSaveHeader(changed);
    };
    expect(changedRefused((b) => (b[17] = 3))).toBeNull(); // Three offers.
    expect(changedRefused((b) => (b[19] = 1))).toBeNull(); // Repeated offer.
    expect(changedRefused((b) => (b[16] = 11))).toBeNull(); // Unknown failure.
    expect(changedRefused((b) => (b[200] = 1))).toBeNull(); // A position in a refusal.
    // An unused offer byte of a refusal with one offer.
    const one = roundHeader({ ...refused, offers: ['stale-save'] }).slice();
    one[19] = 1;
    expect(decodeSaveHeader(one)).toBeNull();
  });

  test('carries no workbook content: only codes, counts, positions and the digest', () => {
    const bytes = roundHeader(saved);
    // The fixed part past the digest is zero; each slot past its 13 bytes is zero.
    expect(bytes.slice(88, 128).every((b) => b === 0)).toBe(true);
    for (let i = 0; i < 256; i += 1)
      expect(bytes.slice(128 + i * 16 + 13, 128 + (i + 1) * 16).every((b) => b === 0)).toBe(true);
    expect(
      roundHeader(refused)
        .slice(20)
        .every((b) => b === 0)
    ).toBe(true);
  });

  test('is immune to a later change of the value or of the bytes', () => {
    const listed = saved.listed.map((p) => ({ ...p }));
    const value = { ...saved, listed };
    const bytes = encodeSaveHeader(value)!;
    listed[0]!.row = 99;
    listed.pop();
    expect(decodeSaveHeader(bytes)).toEqual(saved);
    const decoded = decodeSaveHeader(bytes) as SavedHeader;
    expect(Object.isFrozen(decoded.listed)).toBe(true);
    expect(Object.isFrozen(decoded.listed[0])).toBe(true);
    bytes.fill(0);
    expect(decoded).toEqual(saved);
    const offers: ('calculate-and-save' | 'stale-save')[] = ['calculate-and-save'];
    const r = encodeSaveHeader({ ...refused, offers })!;
    offers.push('stale-save');
    expect(decodeSaveHeader(r)).toEqual({ ...refused, offers: ['calculate-and-save'] });
    expect(Object.isFrozen((decodeSaveHeader(r) as RefusedHeader).offers)).toBe(true);
  });
});

test('framed commands and headers read only the bytes of their input view', () => {
  function frame(bytes: Uint8Array) {
    const framed = Buffer.alloc(bytes.length + 12, 0xff);
    framed.set(bytes, 4);
    return framed.subarray(4, 4 + bytes.length);
  }
  expect(decodeSaveCommand(frame(roundCommand(command)))).toEqual(command);
  for (const header of [saved, refused])
    expect(decodeSaveHeader(frame(roundHeader(header)))).toEqual(header);
});
