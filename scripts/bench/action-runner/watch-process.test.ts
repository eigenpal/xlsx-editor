// Process-level checks of the watched run: a synthetic check starts a grandchild and
// makes a temporary copy, like the server owner harnesses. Each case verifies that no
// process and no file outlives the run, that runs never overlap, and that only the
// result for the latest source is published.
import { afterEach, beforeEach, expect, test } from 'bun:test';
import { spawn, type ChildProcess } from 'node:child_process';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { ownedRun } from './watch-cli.ts';

const DEADLINE_MS = 8000;
const QUIET_MS = 300;

// The grandchild holds until the release file exists, with its own bound.
const GRANDCHILD = `import { existsSync } from 'node:fs';
const release = process.argv[2];
const end = Date.now() + 10000;
while (!existsSync(release) && Date.now() < end) await new Promise((r) => setTimeout(r, 20));
`;

// The synthetic check reads the watched source, copies data to a temporary folder,
// waits for its grandchild and cleans up. In abandon mode it exits without cleanup.
const CHILD = `import { appendFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawn } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
const [log, release, mode] = process.argv.slice(2);
const input = readFileSync(join(process.cwd(), 'scripts/bench/input.ts'), 'utf8').trim();
const copy = mkdtempSync(join(tmpdir(), 'synthetic-copy-'));
writeFileSync(join(copy, 'copy.bin'), Buffer.alloc(4096));
const grand = spawn(process.execPath, [join(import.meta.dirname, 'grandchild.mjs'), release], { stdio: 'ignore' });
const note = (event) =>
  appendFileSync(log, JSON.stringify({ event, input, pid: process.pid, grand: grand.pid, copy }) + '\\n');
note('start');
if (mode === 'abandon') process.exit(0);
await new Promise((r) => grand.once('exit', r));
rmSync(copy, { recursive: true, force: true });
note('end');
process.stdout.write('checked ' + input + '\\n');
`;

interface Note {
  readonly event: 'start' | 'end';
  readonly input: string;
  readonly pid: number;
  readonly grand: number;
  readonly copy: string;
}

let dir: string;
let root: string;
let tmp: string;
let log: string;
let release: string;
let child: string;
let watchers: ChildProcess[];

const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

async function until(check: () => boolean, ms = DEADLINE_MS) {
  const end = Date.now() + ms;
  while (!check()) {
    if (Date.now() > end) throw Error('The expected state did not occur.');
    await pause(20);
  }
}

function notes(): Note[] {
  if (!existsSync(log)) return [];
  return readFileSync(log, 'utf8')
    .split('\n')
    .filter(Boolean)
    .map((line) => JSON.parse(line) as Note);
}

function alive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
}

function source(text: string) {
  writeFileSync(join(root, 'scripts/bench/input.ts'), text + '\n');
}

function expectGone(rows: readonly Note[]) {
  for (const row of rows) {
    expect(alive(row.pid)).toBe(false);
    expect(alive(row.grand)).toBe(false);
    expect(existsSync(row.copy)).toBe(false);
    // The private folder of the run, which holds the copy, is gone too.
    expect(basename(dirname(row.copy))).toStartWith('xlsx-watch-run-');
    expect(existsSync(dirname(row.copy))).toBe(false);
  }
}

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'watch-process-'));
  root = join(dir, 'root');
  tmp = join(dir, 'tmp');
  log = join(dir, 'log.jsonl');
  release = join(dir, 'release');
  child = join(dir, 'child.mjs');
  mkdirSync(join(root, 'scripts/bench'), { recursive: true });
  mkdirSync(tmp);
  writeFileSync(child, CHILD);
  writeFileSync(join(dir, 'grandchild.mjs'), GRANDCHILD);
  source('v1');
  watchers = [];
});

afterEach(async () => {
  writeFileSync(release, '');
  for (const watcher of watchers) {
    if (watcher.exitCode === null && watcher.signalCode === null) watcher.kill('SIGKILL');
  }
  for (const row of notes())
    for (const pid of [row.pid, row.grand]) if (alive(pid)) process.kill(pid, 'SIGKILL');
  rmSync(dir, { recursive: true, force: true });
});

function run(mode: string, signal = new AbortController().signal) {
  return ownedRun(
    [process.execPath, child, log, release, mode],
    root,
    { PATH: process.env.PATH },
    signal
  );
}

test('a run resolves after its child and grandchild leave and removes its folder', async () => {
  const pending = run('drain');
  await until(() => notes().length === 1);
  const [start] = notes();
  expect(alive(start!.grand)).toBe(true);
  expect(existsSync(start!.copy)).toBe(true);
  writeFileSync(release, '');
  const result = await pending;
  expect(result).toEqual({ code: 0, output: 'checked v1\n', diagnostics: '' });
  expect(notes().map((n) => n.event)).toEqual(['start', 'end']);
  expectGone(notes());
});

test('a check that leaves a grandchild and a copy fails, and the watcher removes both', async () => {
  const result = await run('abandon');
  expect(result.code).toBe(1);
  expect(result.diagnostics).toContain('The work check left processes. The watcher stopped them.');
  expect(notes().map((n) => n.event)).toEqual(['start']);
  expectGone(notes());
});

test('a forced stop ends the process group and still removes the folder', async () => {
  const controller = new AbortController();
  const pending = run('drain', controller.signal);
  await until(() => notes().length === 1);
  controller.abort();
  const result = await pending;
  expect(result.code).not.toBe(0);
  expect(result.output).toBe('');
  expect(notes().map((n) => n.event)).toEqual(['start']);
  expectGone(notes());
});

const CLI = join(import.meta.dir, 'watch-cli.ts');

function watch() {
  const driver = join(dir, 'driver.ts');
  writeFileSync(
    driver,
    `import { followCommand } from ${JSON.stringify(CLI)};
const [root, child, log, release] = process.argv.slice(2);
followCommand(root, [process.execPath, child, log, release, 'drain'], { PATH: process.env.PATH });
`
  );
  const watcher = spawn(process.execPath, [driver, root, child, log, release], {
    cwd: dir,
    env: { PATH: process.env.PATH, TMPDIR: tmp, TMP: tmp, TEMP: tmp },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  watchers.push(watcher);
  const io = { stdout: '', stderr: '' };
  watcher.stdout!.setEncoding('utf8').on('data', (c: string) => (io.stdout += c));
  watcher.stderr!.setEncoding('utf8').on('data', (c: string) => (io.stderr += c));
  const exited = new Promise<number | null>((done) => watcher.once('exit', (code) => done(code)));
  return { watcher, io, exited };
}

const started = (input: string) => () =>
  notes().some((n) => n.event === 'start' && n.input === input);

test('changes during a run let it finish, discard it and check only the latest source', async () => {
  const { watcher, io, exited } = watch();
  await until(started('v1'));
  source('v2');
  await pause(QUIET_MS / 3);
  source('v3');
  await pause(QUIET_MS);
  // The stale run continues and no other run starts beside it.
  expect(notes().map((n) => n.event + ' ' + n.input)).toEqual(['start v1']);
  expect(alive(notes()[0]!.pid)).toBe(true);
  writeFileSync(release, '');
  await until(() => io.stdout.includes('checked v3'));
  expect(io.stdout).toBe('checked v3\n');
  expect(io.stderr).toContain('Discarded superseded run 1.');
  expect(notes().map((n) => n.event + ' ' + n.input)).toEqual([
    'start v1',
    'end v1',
    'start v3',
    'end v3',
  ]);
  expectGone(notes());

  // An interrupt waits for the active run and its cleanup, and publishes nothing.
  rmSync(release);
  source('v4');
  await until(started('v4'));
  watcher.kill('SIGINT');
  await pause(QUIET_MS);
  expect(watcher.exitCode).toBeNull();
  expect(alive(notes().at(-1)!.grand)).toBe(true);
  expect(io.stderr).toContain('Stopping after the active run and its cleanup.');
  writeFileSync(release, '');
  expect(await exited).toBe(0);
  expect(notes().at(-1)!.event + ' ' + notes().at(-1)!.input).toBe('end v4');
  expect(io.stdout).toBe('checked v3\n');
  expectGone(notes());
  expect(readdirSync(tmp)).toEqual([]);
}, 20000);

for (const signals of [['SIGINT', 'SIGINT'], ['SIGTERM']] as const) {
  test(
    signals.join(' then ') + ' stops the active run now and leaves nothing',
    async () => {
      const { watcher, io, exited } = watch();
      await until(started('v1'));
      for (const name of signals) {
        watcher.kill(name);
        await pause(50);
      }
      // Without the release, a run that drained would hold for ten seconds.
      const end = Date.now() + 4000;
      await exited;
      expect(Date.now()).toBeLessThan(end);
      expect(notes().map((n) => n.event)).toEqual(['start']);
      expect(io.stdout).toBe('');
      expectGone(notes());
      expect(readdirSync(tmp)).toEqual([]);
    },
    15000
  );
}
