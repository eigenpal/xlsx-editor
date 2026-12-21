// Tests of the arguments, the plan bound, the fresh view inputs and the generated workbooks. No
// browser: each refusal comes from fixed inputs, before any work.

import { afterAll, describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, realpathSync, rmSync, symlinkSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readXlsx } from '../../../packages/core/src/store/index.ts';
import { UsageError } from '../args.ts';
import { parseArgs } from './cli.ts';
import { LARGE_LIMITS, largeWorkbook, responseWorkbook } from './fixture.ts';
import { MAX_RUNS, plannedRunCount, plannedRuns } from './plan.ts';
import { draftSteps, draftValue, variantOf } from './reference.ts';

// A repository root with a writable local/ folder, a folder outside it and a link that leaves it.
const ROOT = mkdtempSync(join(tmpdir(), 'xlsx-response-cli-'));
mkdirSync(join(ROOT, 'local/triage/x'), { recursive: true });
mkdirSync(join(ROOT, 'outside'));
symlinkSync(join(ROOT, 'outside'), join(ROOT, 'local/leak'));
afterAll(() => rmSync(ROOT, { recursive: true, force: true }));
const parse = (...argv: string[]) => parseArgs(argv, ROOT);

describe('arguments', () => {
  test('defaults select both adapters, both profiles and every case', () => {
    const args = parse('response');
    expect(args).toMatchObject({
      command: 'response',
      adapters: ['react', 'vue'],
      profiles: ['production', 'instrumented'],
      samples: 1,
      port: 5290,
    });
  });

  test('each refusal is a usage error before any work', () => {
    for (const argv of [
      [],
      ['respond'],
      ['response', '--cases', 'input.nothing'],
      ['response', '--adapters', 'svelte'],
      ['response', '--samples', '0'],
      ['response', '--samples', '101'],
      ['response', '--port', '5179'],
      ['response', '--port', '80'],
      ['response', '--self-test', '--cases', 'input.commit'],
      ['response', '--self-test', '--profiles', 'instrumented'],
      ['response', '--evidence', '/tmp/frames'],
      ['response', '--evidence', 'local/../frames'],
      ['response', '--evidence', 'local/missing'],
      ['response', '--evidence', 'local/leak'],
      ['response', '--evidence', 'outside'],
      ['builds', '--evidence', 'local/triage/x'],
      ['response', '--unknown'],
      ['builds', '--large-rows', String(LARGE_LIMITS.rows + 1)],
      ['builds', '--cycles', '11'],
      ['builds', '--self-test'],
    ])
      expect(() => parse(...argv)).toThrow(UsageError);
  });

  test('a list keeps one copy of each name, and evidence stays under local/', () => {
    const args = parse('response', '--adapters', 'vue,vue', '--evidence', 'local/triage/x/');
    expect(args).toMatchObject({
      adapters: ['vue'],
      evidence: realpathSync(join(ROOT, 'local/triage/x')),
    });
  });

  test('100 samples of one case fit the plan bound, and a plan over it is refused before work', () => {
    const one = parse(
      'response',
      '--adapters',
      'react',
      '--profiles',
      'production',
      '--cases',
      'input.suffix',
      '--samples',
      '100'
    );
    expect(one).toMatchObject({ samples: 100 });
    expect(() => parse('response', '--samples', '100')).toThrow(UsageError);
    expect(() => parse('response', '--samples', '100')).toThrow(/over the limit of 512/);
  });

  test('the counted plan equals the built plan, and the instrumented self-test needs its control', () => {
    const selections = [
      {
        adapters: ['react', 'vue'],
        profiles: ['production', 'instrumented'],
        cases: ['input.suffix', 'edit.overlap'],
        samples: 3,
        selfTest: true,
      },
      {
        adapters: ['vue'],
        profiles: ['production'],
        cases: ['input.suffix'],
        samples: 100,
        selfTest: true,
      },
      {
        adapters: ['react'],
        profiles: ['instrumented'],
        cases: ['edit.supersede'],
        samples: 7,
        selfTest: false,
      },
    ] as const;
    for (const s of selections) {
      expect(plannedRunCount(s)).toBe(plannedRuns(s).length);
      expect(plannedRunCount(s)).toBeLessThanOrEqual(MAX_RUNS);
    }
    expect(() => parse('response', '--self-test', '--cases', 'input.suffix')).toThrow(
      /edit\.overlap/
    );
  });
});

describe('fresh view inputs', () => {
  test('a draft with a composition puts the caret after it', () => {
    const spec = {
      kind: 'draft',
      cell: 'B2',
      text: 'ab-cd',
      caret: 2,
      compose: 'xy',
      zoom: 100,
    } as const;
    expect(draftValue(spec)).toEqual({ value: 'abxy-cd', caret: 4 });
    expect(draftSteps(spec).map((s) => s.kind)).toEqual(['key', 'key', 'key', 'key', 'compose']);
  });

  test('a draft of a plain number opens from a number cell', () => {
    expect(
      variantOf({ kind: 'draft', cell: 'C3', text: '7123.5', caret: 6, zoom: 100 }).cells
    ).toEqual({ C3: 7123.5 });
    expect(variantOf({ kind: 'draft', cell: 'B2', text: 'v1', caret: 2, zoom: 100 }).cells).toEqual(
      { B2: 'v1' }
    );
  });
});

describe('generated workbooks', () => {
  test('each build gives the same bytes and opens', () => {
    const a = responseWorkbook({ cells: { B2: 'x' }, zoom: 110 });
    expect(
      Buffer.from(a).equals(Buffer.from(responseWorkbook({ cells: { B2: 'x' }, zoom: 110 })))
    ).toBe(true);
    expect(readXlsx(a).ok).toBe(true);
    expect(readXlsx(largeWorkbook(50, 3)).ok).toBe(true);
  });

  test('a variant outside the workbook is refused before the build', () => {
    expect(() => responseWorkbook({ cells: { Z9: 1 } })).toThrow(RangeError);
    expect(() => responseWorkbook({ zoom: 401 })).toThrow(RangeError);
    expect(() => largeWorkbook(LARGE_LIMITS.rows + 1, 1)).toThrow(RangeError);
  });
});
