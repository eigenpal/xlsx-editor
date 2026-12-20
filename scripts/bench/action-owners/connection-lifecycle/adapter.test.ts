import { beforeAll, expect, test } from 'bun:test';
import { adapterUnit } from './adapter-unit.ts';
import type { Trials } from './common.ts';

let out: Trials;
beforeAll(() => {
  out = adapterUnit();
}, 30000);
for (const adapter of ['react', 'vue'] as const) {
  test(adapter + ' closes, releases eight pending inputs and rejects stale receipts', () => {
    expect(out.controls.filter((c) => c.adapter === adapter && !c.detected)).toEqual([]);
    const ordinary = out.observations.filter(
      (o) => o.adapter === adapter && o.check.includes('.release.')
    );
    expect(ordinary).toHaveLength(8);
    expect(ordinary.filter((o) => o.differences.length)).toEqual([]);
  });
  test(adapter + ' releases the disposed watch listener', () => {
    const check = out.observations.find(
      (o) => o.adapter === adapter && o.check.includes('.subscribe.')
    );
    expect(check?.differences).toEqual([]);
  });
  for (const kind of ['receipt', 'busy'])
    test(adapter + ' ignores a cancelled ' + kind + ' timer after reconnect', () => {
      for (const variant of ['baseline', 'late']) {
        const key =
          'connection-lifecycle.' + adapter + '.controller.' + kind + '-' + variant + '.disposed';
        expect(out.observations.find((o) => o.check === key)?.differences).toEqual([]);
      }
    });
}
