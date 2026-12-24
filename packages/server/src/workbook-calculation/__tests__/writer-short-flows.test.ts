/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.173. Keep the x:f (CT_CellFormula, 18.3.1.40)
// of each investment and check its stored x:v (ST_Xstring, 18.3.1.96).
import { expect, test } from 'bun:test';
import { c, f, manual, row, session } from './writer-functions';

const count = 10_000;
const amount = (k: number) => (10_000 + k) * (9_999 + k);
const rate = (i: number) => 'IRR(A' + i + ':C' + i + ')';

test('one calculation covers ten thousand two-period investments with an intermediate payment', () => {
  // For growth g = (10000 + k) / 10000, the payments sum to zero
  // after discounting. Use whole numbers for all three inputs.
  const rows = Array.from({ length: count }, (_, i) => {
    const r = i + 1;
    return row(r, [
      c('A' + r, -100_000_000),
      c('B' + r, 10_000),
      c('C' + r, amount(r)),
      f('D' + r, rate(r)),
    ]);
  }).join('');
  const book = session(manual([{ name: 'Result', rows }]));
  try {
    const run = book.run();
    expect(run.counts.current).toBe(count);
    expect(run.result.complete).toBe(true);
    expect(run.counts.evaluations).toBe(count);
    let delta = 0;
    let residual = 0;
    for (let k = 1; k <= count; k++) {
      const found = book.read('D' + k);
      if (found.kind !== 'number') throw Error('missing return in row ' + k);
      const growth = 1 + found.value;
      delta = Math.max(delta, Math.abs(found.value - k / count));
      residual = Math.max(
        residual,
        Math.abs(10_000 / growth + amount(k) / (growth * growth) - 100_000_000)
      );
    }
    expect(delta).toBeLessThan(4e-15);
    expect(residual).toBeLessThan(1e-6);
    book.edit('C1', { type: 'number', value: amount(7500) }, 'Result');
    expect(book.run().counts.evaluations).toBe(1);
    expect(book.read('D1')).toEqual({ kind: 'number', value: 0.75 });
    const saved = book.save();
    expect(saved.incomplete).toBe(false);
    const copy = session(saved.bytes);
    try {
      expect(copy.stored('D1')).toMatchObject({
        text: rate(1),
        stored: { kind: 'number', value: 0.75 },
      });
      expect(copy.stored('D10000')).toMatchObject({
        text: rate(count),
        stored: { kind: 'number', value: 1 },
      });
      expect(copy.run({ kind: 'rebuild' }).counts.current).toBe(count);
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
}, 30_000);
