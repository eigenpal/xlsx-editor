// Run the gate in a child process. Check late input completion and gate failures.

import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { runHarness } from './index.ts';
import { CHECKS } from './sites.ts';
import { HARNESS_DIRS, readScope } from './source.ts';

const ROOT = join(import.meta.dir, '../../../..');
const HARNESS = HARNESS_DIRS[0]!;
const GATE = 'packages/server/src/isolation/gate.ts';
const EVENTS = ['drain', 'data', 'end', 'error'] as const;

describe('the report of a stopped gate', () => {
  const ENTRY = `
    import { writeFileSync } from 'node:fs';
    import { dirname, join } from 'node:path';
    import { fileURLToPath } from 'node:url';
    import { PAYLOAD_SOURCE } from './fixtures.ts';
    import { inactiveCode, stoppedThen } from './gate-io.ts';
    const dir = dirname(fileURLToPath(import.meta.url));
    writeFileSync(join(dir, 'payload.mjs'), PAYLOAD_SOURCE, { mode: 0o600 });
    const env = { entry: join(dir, 'gate-child.mjs'), dir };
    const ended = await stoppedThen(env, false);
    const reset = await stoppedThen(env, true);
    for (const event of ${JSON.stringify(EVENTS)}) {
      const actual = inactiveCode(event === 'error' ? reset : ended, event);
      console.log(JSON.stringify({ check: event, actual, input: '' }));
    }
    process.stdout.write(JSON.stringify({ end: 4 }) + '\\n', () => process.exit(0));
  `;
  type Edit = readonly [path: string, from: string, to: string];
  const outcomes = async (...edits: Edit[]): Promise<Record<string, string>> => {
    const source = readScope(ROOT);
    const harness = readScope(ROOT, HARNESS_DIRS);
    const files: Record<string, string> = { ...source.files, ...harness.files };
    for (const [path, from, to] of edits) {
      expect(files[path]!.split(from)).toHaveLength(2);
      files[path] = files[path]!.replace(from, () => to);
    }
    files[`${HARNESS}/main.ts`] = ENTRY;
    const pick = (names: Readonly<Record<string, string>>) =>
      Object.fromEntries(Object.keys(names).map((name) => [name, files[name]!]));
    const run = await runHarness(
      [],
      { files: pick(source.files), digest: source.digest },
      { files: pick(harness.files), digest: harness.digest }
    );
    expect(run.errors).toEqual([]);
    return Object.fromEntries(run.rows.map((r) => [r.check, r.actual]));
  };
  const EXPECTED = Object.fromEntries(
    EVENTS.map((event) => [
      event,
      CHECKS.find((c) => c.check === `isolation.gate-io.${event}.inactive`)!.expected,
    ])
  );
  // The parent reads nothing from before the drain bytes until the input ended, so the child
  // sees the drain last. It waits for a report that comes before the drain, which is wrong.
  const LATE_DRAIN: readonly Edit[] = [
    [
      `${HARNESS}/gate-io.ts`,
      "    g.write(ascii('G1:1:1\\n'));",
      "    g.child.stdout!.pause();\n    g.write(ascii('G1:1:1\\n'));",
    ],
    [
      `${HARNESS}/gate-io.ts`,
      '    g.endInput();\n  }\n  await g.closedWithin();',
      "    g.endInput();\n    await until(() => g.report('I') !== undefined, 1_000);\n" +
        '    g.child.stdout!.resume();\n  }\n  await g.closedWithin();',
    ],
  ];
  /** The gate gives a drain to the payload after it stopped. */
  const DRAIN_FAULT: Edit = [
    GATE,
    'if (open && live && !endSent) handlers?.drain();',
    'handlers?.drain();',
  ];
  /** The gate exits again when its input ends or fails after it stopped. */
  const END_FAULT: Edit = [
    GATE,
    'io.onInputEnd(() => {\n    if (finished) return;',
    'io.onInputEnd(() => {\n    if (finished) return io.exit(4);',
  ];

  test('a drain after the input end does not change a result', async () => {
    expect(await outcomes(...LATE_DRAIN)).toEqual(EXPECTED);
  }, 60_000);

  test('a gate that acts on a late drain fails', async () => {
    const rows = await outcomes(...LATE_DRAIN, DRAIN_FAULT);
    expect(rows.drain).toBe('x2.sink-y.handler1.writes0.exits1');
  }, 60_000);

  test('a gate that acts on the input end or error fails', async () => {
    const rows = await outcomes(END_FAULT);
    expect(rows.end).toBe('x2.sink-y.writes0.exits2');
    expect(rows.error).toBe('x2.sink-y.writes0.exits2');
  }, 60_000);

  test('a missing drain or a missing input end gives no report and fails', async () => {
    const noDrain = await outcomes([
      `${HARNESS}/gate-child.ts`,
      'realWrite(new Uint8Array(4 * 1024 * 1024));',
      'realWrite(new Uint8Array(1));',
    ]);
    const noEnd = await outcomes([
      `${HARNESS}/gate-io.ts`,
      '    g.endInput();\n  }\n  await g.closedWithin();',
      '  }\n  await g.closedWithin();',
    ]);
    for (const rows of [noDrain, noEnd]) {
      for (const event of ['drain', 'data', 'end']) expect(rows[event]).toBe('x2.report-missing');
      expect(rows.error).toBe(EXPECTED.error!);
    }
  }, 60_000);
});
