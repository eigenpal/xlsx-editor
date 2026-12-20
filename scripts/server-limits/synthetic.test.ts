// Synthetic failure scenarios over the real supervisor and the in-process doubles of task 1.3
// (server-workbook-calculation task 1.4; work check `worker.loss`). Each scenario passes, and its
// negative control fails it. No process, socket or host state is used.
import { describe, expect, test } from 'bun:test';
import { CASE_IDS } from './cases';
import { SCENARIOS, runSynthetic } from './synthetic';

describe('synthetic scenarios', () => {
  test('the scenarios cover the case catalog in order', () => {
    expect(Object.keys(SCENARIOS)).toEqual([...CASE_IDS]);
  });

  for (const id of CASE_IDS) {
    test(`${id}: passes, and its control fails it`, async () => {
      const ok = await SCENARIOS[id](false);
      expect(ok.checks.filter((c) => !c.pass).map((c) => c.name)).toEqual([]);
      expect(ok.pass).toBe(true);
      const control = await SCENARIOS[id](true);
      expect(control.pass).toBe(false);
    });
  }

  test('the memory control cannot claim a memory cause', async () => {
    const control = await SCENARIOS.memory(true);
    const failed = control.checks.filter((c) => !c.pass).map((c) => c.name);
    expect(failed).toContain('outside attribution');
    expect(failed).toContain('end cause memory-limit');
  });

  test('a run gives one result per case', async () => {
    const results = await runSynthetic();
    expect(results.map((r) => r.id)).toEqual([...CASE_IDS]);
    expect(results.every((r) => r.pass)).toBe(true);
  });
});
