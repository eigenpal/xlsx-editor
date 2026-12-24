/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation reply codec (server tasks 3.7 and 8.3). Synthetic values only.
import { describe, expect, test } from 'bun:test';
import { GRAPH_LIMITS } from '../../workbook-calculation/budget';
import { CALCULATION_REFUSALS } from '../../workbook-calculation/request/types';
import {
  CALCULATION_DIAGNOSTICS,
  CALCULATION_FAILURES,
  CALCULATION_REPLY_BYTES,
  CALCULATION_REPLY_MAX_CELLS,
  CALCULATION_REPLY_MAX_WORK,
  COUNT_FIELDS,
  type CalculationCounts,
  type CalculationReplyFailure,
  type CalculationReplySuccess,
  calculationFailureOfRefusal,
  calculationFailureOfStop,
  decodeCalculationReply,
  encodeCalculationReply,
} from '../calculation-reply';

const DIGEST = 'ab'.repeat(32);
const ZERO_DIGEST = '00'.repeat(32);

const counts = (fields: Partial<CalculationCounts> = {}): CalculationCounts => ({
  current: 7,
  errors: 2,
  unsupported: 0,
  missing: 0,
  participants: 0,
  evaluations: 9,
  passes: 1,
  steps: 40,
  visits: 55,
  invalidated: 7,
  reused: 3,
  held: 0,
  ...fields,
});

const success = (fields: Partial<CalculationReplySuccess> = {}): CalculationReplySuccess => ({
  ok: true,
  revision: 12,
  resultSequence: 4,
  generation: '00112233445566778899aabbccddeeff',
  writerToken: 3,
  contentDigest: DIGEST,
  run: 'dirty',
  counts: counts(),
  diagnostic: null,
  ...fields,
});

const failure = (fields: Partial<CalculationReplyFailure> = {}): CalculationReplyFailure => ({
  ok: false,
  code: 'revision-mismatch',
  revision: 13,
  resultSequence: 0,
  writerToken: 3,
  contentDigest: DIGEST,
  ...fields,
});

function encoded(value: unknown): Uint8Array {
  const bytes = encodeCalculationReply(value);
  if (bytes === null) throw new Error('encode');
  return bytes;
}

describe('calculation reply', () => {
  test('a success round-trips at one fixed size, frozen and canonical', () => {
    const value = success({
      revision: 2 ** 40 + 5,
      resultSequence: Number.MAX_SAFE_INTEGER,
      writerToken: 2 ** 33,
      run: 'rebuild',
      counts: counts({ unsupported: 1, missing: 2, participants: 3 }),
      diagnostic: 'circular-reference',
    });
    const bytes = encoded(value);
    expect(bytes.length).toBe(CALCULATION_REPLY_BYTES);
    const decoded = decodeCalculationReply(bytes);
    expect(decoded).toEqual(value);
    expect(Object.isFrozen(decoded)).toBe(true);
    expect(Object.isFrozen((decoded as CalculationReplySuccess).counts)).toBe(true);
    expect(encodeCalculationReply(decoded)).toEqual(bytes);
  });

  test('cell error values and unsupported results keep separate counts', () => {
    const value = success({
      counts: counts({ current: 5, errors: 5, unsupported: 4 }),
      diagnostic: 'unsupported-formula',
    });
    const decoded = decodeCalculationReply(encoded(value)) as CalculationReplySuccess;
    expect(decoded.counts.errors).toBe(5);
    expect(decoded.counts.unsupported).toBe(4);
    // An error value is a current value; an unsupported result is not.
    expect(encodeCalculationReply(success({ counts: counts({ errors: 8 }) }))).toBeNull();
  });

  test('a failure round-trips at the same size, and malformed trusts nothing', () => {
    for (const code of CALCULATION_FAILURES) {
      const value =
        code === 'malformed'
          ? failure({ code, writerToken: 0, contentDigest: ZERO_DIGEST })
          : failure({ code, resultSequence: 9 });
      const bytes = encoded(value);
      expect(bytes.length).toBe(CALCULATION_REPLY_BYTES);
      expect(decodeCalculationReply(bytes)).toEqual(value);
    }
    expect(encodeCalculationReply(failure({ code: 'malformed' }))).toBeNull();
    expect(encodeCalculationReply(failure({ code: 'malformed', writerToken: 0 }))).toBeNull();
    expect(encodeCalculationReply(failure({ writerToken: 0 }))).toBeNull();
    expect(encodeCalculationReply(failure({ contentDigest: ZERO_DIGEST }))).toBeNull();
  });

  test('the failure list holds every request refusal in order, and every graph stop', () => {
    expect(CALCULATION_FAILURES.slice(0, CALCULATION_REFUSALS.length)).toEqual([
      ...CALCULATION_REFUSALS,
    ]);
    for (const code of CALCULATION_REFUSALS) expect(calculationFailureOfRefusal(code)).toBe(code);
    expect(calculationFailureOfStop('visits')).toBe('work-limit');
    expect(calculationFailureOfStop('formulas')).toBe('work-limit');
    expect(calculationFailureOfStop('codeUnits')).toBe('work-limit');
    expect(calculationFailureOfStop('references')).toBe('work-limit');
    expect(calculationFailureOfStop('cancelled')).toBe('cancelled');
    expect(calculationFailureOfStop('unstable-reads')).toBe('unstable-reads');
    expect(calculationFailureOfStop('invalid-source')).toBe('invalid-source');
  });

  test('each count has a fixed bound from the job budget', () => {
    expect(CALCULATION_REPLY_MAX_CELLS).toBe(GRAPH_LIMITS.formulas);
    expect(CALCULATION_REPLY_MAX_WORK).toBe(GRAPH_LIMITS.visits);
    expect(CALCULATION_REPLY_MAX_WORK).toBeLessThan(2 ** 32);
    const work = new Set<string>(['evaluations', 'passes', 'steps', 'visits']);
    for (const field of COUNT_FIELDS) {
      const max = work.has(field) ? CALCULATION_REPLY_MAX_WORK : CALCULATION_REPLY_MAX_CELLS;
      const zero = Object.fromEntries(COUNT_FIELDS.map((f) => [f, 0])) as Record<string, number>;
      const base = { ...zero, [field]: max, ...(field === 'errors' ? { current: max } : {}) };
      const notCurrent = field === 'unsupported' || field === 'missing';
      const diagnostic = notCurrent ? ('unsupported-formula' as const) : null;
      const value = success({ counts: base as never, diagnostic });
      expect(decodeCalculationReply(encoded(value))).toEqual(value);
      for (const bad of [max + 1, -1, 1.5, Number.NaN, '1', null]) {
        expect(
          encodeCalculationReply(
            success({ counts: { ...base, [field]: bad } as never, diagnostic })
          )
        ).toBeNull();
      }
    }
    // The cells in scope together stay within the formula bound.
    const over = counts({ current: CALCULATION_REPLY_MAX_CELLS, errors: 0, missing: 1 });
    expect(
      encodeCalculationReply(success({ counts: over, diagnostic: 'input-not-calculated' }))
    ).toBeNull();
  });

  test('a diagnostic is named exactly when a formula in scope is not current', () => {
    expect(encodeCalculationReply(success({ diagnostic: 'excluded-by-mode' }))).toBeNull();
    expect(encodeCalculationReply(success({ counts: counts({ missing: 1 }) }))).toBeNull();
    expect(
      encodeCalculationReply(
        success({ counts: counts({ missing: 1 }), diagnostic: 'iteration-unverified' })
      )
    ).toBeNull();
    for (const diagnostic of CALCULATION_DIAGNOSTICS) {
      const value =
        diagnostic === 'incomplete-snapshot'
          ? success({ diagnostic })
          : success({
              counts: counts({ missing: 1, participants: 2, unsupported: 1 }),
              diagnostic,
            });
      expect(decodeCalculationReply(encoded(value))).toEqual(value);
    }
  });

  for (const [diagnostic, position] of [
    ['work-limit', 7],
    ['text-conversion', 8],
  ] as const)
    test(diagnostic + ' needs a formula with an unsupported result', () => {
      expect(encodeCalculationReply(success({ diagnostic }))).toBeNull();
      expect(
        encodeCalculationReply(success({ counts: counts({ missing: 1 }), diagnostic }))
      ).toBeNull();
      const value = success({ counts: counts({ unsupported: 1 }), diagnostic });
      const bytes = encoded(value);
      expect(decodeCalculationReply(bytes)).toEqual(value);
      // Positions are part of the wire: a new diagnostic never moves an older one.
      expect(bytes[7]).toBe(position);
      const complete = encoded(success());
      complete[7] = position;
      expect(decodeCalculationReply(complete)).toBeNull();
    });

  test('the encoder refuses values out of range or not its own', () => {
    const bad: unknown[] = [
      null,
      7,
      {},
      { ...success(), ok: 'true' },
      success({ revision: 0 }),
      success({ revision: 2 ** 53 }),
      success({ resultSequence: 0 }),
      success({ writerToken: 0 }),
      success({ generation: '00112233445566778899AABBCCDDEEFF' }),
      success({ generation: '0011' }),
      success({ contentDigest: ZERO_DIGEST }),
      success({ contentDigest: DIGEST.slice(2) }),
      success({ run: 'partial' as never }),
      success({ diagnostic: 'unknown' as never }),
      { ...success(), diagnostic: undefined },
      failure({ code: 'busy' as never }),
      failure({ revision: 0 }),
      failure({ resultSequence: -1 }),
      Object.create(success()),
    ];
    for (const value of bad) expect(encodeCalculationReply(value)).toBeNull();
  });

  test('every changed byte decodes to null or to its own canonical bytes', () => {
    const inputs = [
      encoded(
        success({
          counts: counts({ unsupported: 1, participants: 1 }),
          diagnostic: 'circular-reference',
        })
      ),
      encoded(failure()),
      encoded(failure({ code: 'malformed', writerToken: 0, contentDigest: ZERO_DIGEST })),
    ];
    for (const good of inputs) {
      for (let at = 0; at < good.length; at += 1) {
        for (const value of [0, 1, 0x20, 0xff]) {
          if (good[at] === value) continue;
          const bad = Uint8Array.from(good, (b, i) => (i === at ? value : b));
          const decoded = decodeCalculationReply(bad);
          if (decoded !== null) expect(encodeCalculationReply(decoded)).toEqual(bad);
        }
      }
    }
  });

  test('the decoder refuses each fixed field that is wrong', () => {
    const good = encoded(success());
    const fail = encoded(failure());
    const at = (bytes: Uint8Array, index: number, value: number) =>
      Uint8Array.from(bytes, (b, i) => (i === index ? value : b));
    const cases: unknown[] = [
      null,
      Array.from(good),
      good.subarray(0, CALCULATION_REPLY_BYTES - 1),
      new Uint8Array([...good, 0]),
      at(good, 0, 0),
      at(good, 4, 2),
      at(good, 5, 0),
      at(good, 5, 3),
      at(good, 6, 0),
      at(good, 6, 4),
      at(good, 7, CALCULATION_DIAGNOSTICS.length + 1),
      at(good, 8, 0x01), // revision high word past U53
      at(good, 16, 0x01),
      at(good, 24, 0x01),
      at(fail, 6, CALCULATION_FAILURES.length + 1),
      at(fail, 7, 1),
      at(fail, 40, 1), // a generation byte in a failure
      at(fail, 127, 1), // a count byte in a failure
    ];
    for (const bad of cases) expect(decodeCalculationReply(bad)).toBeNull();
    // A view into a larger buffer decodes from its own offset.
    const wide = new Uint8Array(CALCULATION_REPLY_BYTES + 8);
    wide.set(good, 8);
    expect(decodeCalculationReply(wide.subarray(8))).toEqual(success());
  });
});
