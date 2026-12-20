// The checks of host messages: types, bounds, receipt arithmetic and contiguous receipt windows.

import { describe, expect, test } from 'bun:test';
import { hostMessage, MAX_GENERATION_LENGTH, MAX_PAGE_BYTES, MAX_PAGE_CELLS } from '../validate.ts';
import { cell, DIGEST, GEN, opened, page, receipt } from './harness.ts';

describe('hostMessage', () => {
  test('takes each well-formed kind', () => {
    for (const m of [
      opened(3, 2, [
        { requestId: 1, baseRevision: 1 },
        { requestId: 2, baseRevision: 2 },
      ]),
      receipt(1, 3),
      receipt(1, 3, true, 'no-op'),
      page(1, 3, 0, 0, true, [cell(0, 0, '')]),
      { kind: 'refused', generation: GEN, requestId: 1, code: 'busy', revision: 3 },
      {
        kind: 'invalidated',
        generation: GEN,
        revision: 3,
        invalidation: {
          scope: 'ranges',
          ranges: [{ sheet: 'S', range: { top: 0, left: 0, bottom: 0, right: 0 } }],
        },
      },
      { kind: 'calculation', generation: GEN, revision: 3, runId: 1, state: 'current' },
      { kind: 'denied', code: 'expired' },
    ])
      expect(hostMessage(m)).toEqual(m as never);
  });

  const bad: [string, unknown][] = [
    ['no object', 'opened'],
    ['an array', []],
    ['an unknown kind', { kind: 'patch', generation: GEN }],
    ['a long generation', { ...receipt(1, 3), generation: 'a'.repeat(MAX_GENERATION_LENGTH + 1) }],
    [
      'an accepted receipt that skips a revision',
      {
        ...receipt(1, 3),
        receipt: {
          requestId: 1,
          baseRevision: 3,
          revision: 5,
          outcome: 'accepted',
          contentDigest: DIGEST,
        },
      },
    ],
    [
      'a no-op that moves the revision',
      {
        ...receipt(1, 3),
        receipt: {
          requestId: 1,
          baseRevision: 3,
          revision: 4,
          outcome: 'no-op',
          contentDigest: DIGEST,
        },
      },
    ],
    ['request id 0', { kind: 'refused', generation: GEN, requestId: 0, code: 'busy', revision: 3 }],
    [
      'an unknown refusal code',
      { kind: 'refused', generation: GEN, requestId: 1, code: 'other', revision: 3 },
    ],
    [
      'receipts with a gap',
      opened(3, 3, [
        { requestId: 1, baseRevision: 1 },
        { requestId: 3, baseRevision: 2 },
      ]),
    ],
    ['receipts that end before the last id', opened(3, 5, [{ requestId: 1, baseRevision: 1 }])],
    ['a fractional revision', { ...page(1, 3, 0, 0, true), revision: 1.5 }],
    [
      'too many cells',
      page(
        1,
        3,
        0,
        0,
        true,
        Array.from({ length: MAX_PAGE_CELLS + 1 }, () => cell(0, 0, ''))
      ),
    ],
    ['a page of no bytes', page(1, 3, 0, 0, true, [], 0)],
    ['a page over 256 KiB', page(1, 3, 0, 0, true, [], MAX_PAGE_BYTES + 1)],
    ['a page without its size', { ...page(1, 3, 0, 0, true), bytes: undefined }],
    ['a cell past the last column', page(1, 3, 0, 0, true, [cell(0, 16_384, '')])],
    [
      'an inverted range',
      {
        kind: 'invalidated',
        generation: GEN,
        revision: 3,
        invalidation: {
          scope: 'ranges',
          ranges: [{ sheet: 'S', range: { top: 2, left: 0, bottom: 1, right: 0 } }],
        },
      },
    ],
    ['an inherited field', Object.create({ kind: 'denied', code: 'revoked' })],
  ];
  for (const [name, m] of bad) test(`refuses ${name}`, () => expect(hostMessage(m)).toBeNull());
});
