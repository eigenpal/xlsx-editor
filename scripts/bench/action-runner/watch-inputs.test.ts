import { afterEach, beforeEach, expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, renameSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { stagedInputsMatch } from './coverage.ts';
import { watchInputs } from './watch.ts';

// File events arrive asynchronously. Wait for one with a deadline, and let a quiet
// interval pass before an assertion that no event arrived.
const QUIET_MS = 150;
const DEADLINE_MS = 2000;

let dir: string;
let events: number;
let failed: boolean;
let stop: (() => void) | undefined;

const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
const write = (name: string) => writeFileSync(join(dir, name), 'export {};\n');

async function settle() {
  await pause(QUIET_MS);
  events = 0;
}

async function expectEvent(action: () => void) {
  await settle();
  action();
  const end = Date.now() + DEADLINE_MS;
  while (events === 0 && Date.now() < end) await pause(10);
  expect(events).toBeGreaterThan(0);
  expect(failed).toBe(false);
}

async function expectQuiet(action: () => void) {
  await settle();
  action();
  await pause(QUIET_MS);
  expect(events).toBe(0);
  expect(failed).toBe(false);
}

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'watch-inputs-'));
  for (const name of [
    'packages/core/src/editor',
    'scripts/bench',
    'scripts/parity',
    'scripts/fixtures',
  ])
    mkdirSync(join(dir, name), { recursive: true });
  write('package.json');
  write('bun.lock');
  events = 0;
  failed = false;
  stop = watchInputs(
    dir,
    () => events++,
    () => (failed = true)
  );
});

afterEach(() => {
  stop?.();
  stop = undefined;
  rmSync(dir, { recursive: true, force: true });
});

test('an atomically replaced source folder moves the watch to the new folder', async () => {
  await expectEvent(() => {
    renameSync(join(dir, 'packages/core/src'), join(dir, 'packages/core/old'));
    mkdirSync(join(dir, 'packages/core/src/editor'), { recursive: true });
  });
  await expectEvent(() => write('packages/core/src/editor/consumer.ts'));
  await expectQuiet(() => write('packages/core/old/editor/stale.ts'));
});

test('a folder swapped into place by a rename is watched', async () => {
  mkdirSync(join(dir, 'packages/core/next/editor'), { recursive: true });
  await expectEvent(() => {
    renameSync(join(dir, 'packages/core/src'), join(dir, 'packages/core/old'));
    renameSync(join(dir, 'packages/core/next'), join(dir, 'packages/core/src'));
  });
  await expectEvent(() => write('packages/core/src/editor/a.ts'));
  await expectQuiet(() => write('packages/core/old/editor/a.ts'));
});

test('a replaced packages folder and scripts folder reattach every handle', async () => {
  await expectEvent(() => {
    renameSync(join(dir, 'packages'), join(dir, 'old-packages'));
    mkdirSync(join(dir, 'packages/core/src'), { recursive: true });
  });
  // The package folder can appear before its own handle exists. Its next entry still counts.
  await expectEvent(() => write('packages/core/src/a.ts'));
  await expectQuiet(() => write('old-packages/core/src/editor/a.ts'));

  await expectEvent(() => {
    renameSync(join(dir, 'scripts/bench'), join(dir, 'scripts/old-bench'));
    mkdirSync(join(dir, 'scripts/bench'));
  });
  await expectEvent(() => write('scripts/bench/runner.ts'));
  await expectQuiet(() => write('scripts/old-bench/runner.ts'));
});

test('the root manifest, configuration and lockfile are inputs, and other root files are not', async () => {
  await expectEvent(() => write('package.json'));
  await expectEvent(() => write('bun.lock'));
  await expectEvent(() => write('bunfig.toml'));
  await expectEvent(() => write('tsconfig.base.json'));
  // An atomic save writes a temporary file and renames it over the input.
  await expectEvent(() => {
    write('package.json.tmp-1');
    renameSync(join(dir, 'package.json.tmp-1'), join(dir, 'package.json'));
  });
  await expectQuiet(() => write('notes.ts'));
  await expectQuiet(() => write('.bun.lock.swp'));
  await expectQuiet(() => {
    mkdirSync(join(dir, 'local'));
    write('local/report.json');
  });
});

test('the staged and watch checks include page resources, package settings and the watchdog', async () => {
  const paths = [
    'packages/core/src/editor/styles.css',
    'packages/core/package.json',
    'packages/core/bunfig.toml',
    'packages/i18n/en.json',
    'scripts/bench/index.html',
    'scripts/hang/watchdog.ts',
    'tsconfig.json',
  ];
  const git = (...args: string[]) => execFileSync('git', args, { cwd: dir });
  git('init', '-q');
  mkdirSync(join(dir, 'packages/i18n'));
  mkdirSync(join(dir, 'scripts/hang'));
  git('add', '--', '.');
  for (const file of paths) {
    await expectEvent(() => write(file));
    expect(stagedInputsMatch(dir)).toBe(false);
    git('add', '--', file);
    expect(stagedInputsMatch(dir)).toBe(true);
    writeFileSync(join(dir, file), 'changed');
    expect(stagedInputsMatch(dir)).toBe(false);
    write(file);
    expect(stagedInputsMatch(dir)).toBe(true);
  }
}, 20_000);

test('a removed folder detaches and its return reattaches', async () => {
  await expectEvent(() => rmSync(join(dir, 'packages/core/src'), { recursive: true }));
  await expectEvent(() => mkdirSync(join(dir, 'packages/core/src')));
  await expectEvent(() => write('packages/core/src/back.ts'));
});

test('links are not followed', async () => {
  const outside = mkdtempSync(join(tmpdir(), 'watch-outside-'));
  try {
    mkdirSync(join(outside, 'src'));
    await expectEvent(() => symlinkSync(outside, join(dir, 'packages/linked')));
    await expectQuiet(() => writeFileSync(join(outside, 'src/a.ts'), ''));
  } finally {
    rmSync(outside, { recursive: true, force: true });
  }
});

test('an idle watch reports nothing, and a closed watch reports nothing', async () => {
  await expectQuiet(() => {});
  stop?.();
  stop = undefined;
  await expectQuiet(() => {
    write('packages/core/src/editor/a.ts');
    write('package.json');
    renameSync(join(dir, 'packages/core/src'), join(dir, 'packages/core/old'));
    mkdirSync(join(dir, 'packages/core/src'));
  });
});
