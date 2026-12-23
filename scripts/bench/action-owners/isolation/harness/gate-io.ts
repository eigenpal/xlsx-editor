// The processGateIo checks: the four listeners that the real gate registers on its own process
// stdio, and its dynamic import of the payload. Each scenario starts a fresh Node.js child from
// `gate-child.mjs` with socket stdio, sends real bytes, ends or resets the input, and reads the
// gate records and the child reports. A child ends by itself: the gate exits, or the harness
// child exits after its report, and the parent kills it after a fixed bound.

import { spawn, type ChildProcess } from 'node:child_process';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { processGateIo } from '../../../../../packages/server/src/isolation/gate.ts';
import { inputDigest, Sink, sleep, until, yn } from './common.ts';
import { PAYLOAD_SOURCE } from './fixtures.ts';

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));
const record = (tag: number, payload: Uint8Array = new Uint8Array(0)): Uint8Array => {
  const out = new Uint8Array(5 + payload.length);
  out[0] = tag;
  new DataView(out.buffer).setUint32(1, payload.length, false);
  out.set(payload, 5);
  return out;
};
const control = (text: string): Uint8Array => record(1, ascii(text));

const CHILD_BOUND_MS = 8_000;
const MAX_REPORT = 64;
const MAX_CONTROLS = 64;

/** One gate child, with a streaming reader of its output that keeps control records only. */
class GateChild {
  readonly child: ChildProcess;
  readonly controls: string[] = [];
  readonly reports: string[] = [];
  ready = false;
  exitCode: number | null = null;
  exited = false;
  closed = false;
  /** True after this parent ended or reset the child input. */
  parentClosedInput = false;
  #head = '';
  #header: number[] = [];
  #tag = 0;
  #remaining = 0;
  #control = '';
  #tail = false;
  #err = '';
  readonly #timer: NodeJS.Timeout;

  constructor(entry: string, mode: string) {
    this.child = spawn(process.execPath, [entry, mode], {
      stdio: ['pipe', 'pipe', 'pipe'],
      env: { PATH: '/usr/bin:/bin' },
      shell: false,
      windowsHide: true,
    });
    this.child.stdout!.on('data', (b: Buffer) => this.#out(b));
    this.child.stderr!.on('data', (b: Buffer) => this.#errOut(b));
    this.child.stdin!.on('error', () => undefined);
    this.child.on('exit', (code) => {
      this.exited = true;
      this.exitCode = code;
    });
    this.child.on('close', () => {
      this.closed = true;
      clearTimeout(this.#timer);
    });
    this.#timer = setTimeout(() => this.child.kill('SIGKILL'), CHILD_BOUND_MS);
  }

  #out(b: Buffer): void {
    for (const byte of b) {
      if (this.#tail) return;
      if (!this.ready) {
        this.#head += String.fromCharCode(byte);
        if (this.#head === 'R1\n') this.ready = true;
        else if (!'R1\n'.startsWith(this.#head)) this.#tail = true;
        continue;
      }
      if (this.#remaining > 0) {
        if (this.#tag === 1) this.#control += String.fromCharCode(byte);
        this.#remaining--;
        if (this.#remaining === 0 && this.#tag === 1 && this.controls.length < MAX_CONTROLS)
          this.controls.push(this.#control);
        continue;
      }
      this.#header.push(byte);
      if (this.#header.length < 5) continue;
      const [tag, a, b2, c, d] = this.#header as [number, number, number, number, number];
      const len = ((a << 24) | (b2 << 16) | (c << 8) | d) >>> 0;
      this.#header = [];
      if (tag < 1 || tag > 3 || (tag === 1 && len > 63) || (tag === 2 && len > 65_536)) {
        // Bytes that are not a gate record, such as the harness drain bytes: stop reading.
        this.#tail = true;
        return;
      }
      this.#tag = tag;
      this.#remaining = len;
      this.#control = '';
    }
  }

  #errOut(b: Buffer): void {
    this.#err += b.toString('latin1');
    let nl = this.#err.indexOf('\n');
    while (nl !== -1) {
      if (this.reports.length < MAX_REPORT) this.reports.push(this.#err.slice(0, nl));
      this.#err = this.#err.slice(nl + 1);
      nl = this.#err.indexOf('\n');
    }
    if (this.#err.length > 256) this.#err = '';
  }

  report(prefix: string): string | undefined {
    return this.reports.find((r) => r.startsWith(prefix));
  }
  endInput(): void {
    this.parentClosedInput = true;
    this.child.stdin!.end();
  }
  resetInput(): void {
    this.parentClosedInput = true;
    this.child.stdin!.destroy();
  }
  write(bytes: Uint8Array): void {
    if (!this.child.stdin!.destroyed) this.child.stdin!.write(bytes);
  }
  done(): string {
    const d = this.controls.find((c) => c.startsWith('D'));
    return d === undefined ? 'done-none' : `done-${d.slice(1).replace(':', '-')}`;
  }
  deltas(): string {
    return `l${this.report('L')?.slice(1) ?? 'none'}`;
  }
  async closedWithin(ms = CHILD_BOUND_MS): Promise<boolean> {
    return until(() => this.closed, ms);
  }
}

export interface GateEnv {
  readonly entry: string;
  readonly dir: string;
}

/** Release, open the link, hold the output for 200 ms, and wait for the end. */
async function released(env: GateEnv, releaseMode: number): Promise<GateChild> {
  const g = new GateChild(env.entry, 'plain');
  if (!(await until(() => g.ready, 3_000))) throw new Error('no ready line');
  g.write(ascii(`G1:1:${releaseMode}\n`));
  if (!(await until(() => g.controls.includes('P3'), 3_000))) {
    await g.closedWithin();
    return g;
  }
  g.write(control('L'));
  g.child.stdout!.pause();
  await sleep(200);
  g.child.stdout!.resume();
  await g.closedWithin();
  return g;
}

/** Before release: end the input, or reset it in `reset` mode. */
async function inputClosed(env: GateEnv, reset: boolean): Promise<GateChild> {
  const g = new GateChild(env.entry, reset ? 'reset' : 'plain');
  if (!(await until(() => g.ready && g.report('L') !== undefined, 3_000)))
    throw new Error('no ready line');
  if (reset) g.resetInput();
  else g.endInput();
  await g.closedWithin();
  return g;
}

const endCode = (g: GateChild): string => {
  const e = g.report('E')?.slice(1).split('.') ?? ['n', 'n'];
  return `end${e[0]}.err${e[1]}.x${g.exitCode}.${g.deltas()}`;
};

/**
 * After a stop by a protocol violation, send events and read what reached the gate. Exported for
 * the tests.
 */
export async function stoppedThen(env: GateEnv, reset: boolean): Promise<GateChild> {
  const g = new GateChild(env.entry, reset ? 'intercept-reset' : 'intercept');
  if (!(await until(() => g.ready, 3_000))) throw new Error('no ready line');
  if (reset) {
    g.write(ascii('Z\n'));
  } else {
    g.write(ascii('G1:1:2\n'));
    if (!(await until(() => g.controls.includes('P3'), 3_000))) throw new Error('not loaded');
    g.write(control('L'));
    await sleep(50);
    g.write(record(9));
  }
  if (!(await until(() => g.reports.includes('S'), 3_000))) throw new Error('no stop');
  if (reset) {
    g.resetInput();
  } else {
    g.write(ascii('G1:1:1\n'));
    g.write(control('L'));
    await sleep(200);
    g.endInput();
  }
  await g.closedWithin();
  return g;
}

/** The outcome code of a stopped gate. Exported for the tests. */
export const inactiveCode = (g: GateChild, event: 'data' | 'end' | 'error' | 'drain'): string => {
  const x = g.report('X')?.slice(1) ?? 'n';
  const i = g.report('I')?.slice(1).split('.').map(Number);
  if (!i || i.length !== 7) return `x${x}.report-missing`;
  const [data, end, error, drain, writes, exits, payload] = i as [
    number,
    number,
    number,
    number,
    number,
    number,
    number,
  ];
  const sink = { data, end, error, drain }[event] > 0;
  const handler = event === 'drain' ? `.handler${payload}` : '';
  return `x${x}.sink-${yn(sink)}${handler}.writes${writes}.exits${1 + exits}`;
};

const disposedCode = (g: GateChild, openInput: boolean): string =>
  `x${g.exitCode}.closed-${yn(g.closed)}${openInput ? (g.parentClosedInput ? '.ended-input' : '.open-input') : ''}`;

/** The server group: the processGateIo listeners and its dynamic import. */
export async function gateIoServer(sink: Sink, env: GateEnv): Promise<void> {
  const digest = (check: string, ...parts: (string | number)[]) =>
    inputDigest(check, PAYLOAD_SOURCE, ...parts);
  const rows: [string, string, string][] = [];
  const add = (check: string, actual: string, input: string) => rows.push([check, actual, input]);
  const guard = async (checks: string[], fn: () => Promise<void>): Promise<void> => {
    try {
      await fn();
    } catch {
      for (const c of checks) add(c, 'harness-fault', digest(c));
    }
  };

  // Two rounds: the second runs after each child of the first closed (`reopened`).
  const firstRound: Record<string, GateChild> = {};
  for (const round of [1, 2] as const) {
    const state = round === 1 ? 'active' : 'reopened';
    const prior = (key: string) =>
      round === 2 ? `.prior-${firstRound[key]?.closed ? 'closed' : 'open'}` : '';
    const c1 = [`isolation.gate-io.drain.${state}`, `isolation.gate-io.data.${state}`];
    await guard(c1, async () => {
      const g = await released(env, 1);
      add(
        c1[0]!,
        `${g.done()}.x${g.exitCode}.${g.deltas()}${prior('released')}`,
        digest(c1[0]!, 'G1:1:1')
      );
      add(
        c1[1]!,
        `loaded-${yn(g.controls.includes('P3'))}.${g.done()}.x${g.exitCode}.${g.deltas()}${prior('released')}`,
        digest(c1[1]!, 'G1:1:1')
      );
      if (round === 1) {
        firstRound.released = g;
        for (const name of ['drain', 'data']) {
          const c = `isolation.gate-io.${name}.disposed`;
          add(c, disposedCode(g, true), digest(c, 'G1:1:1'));
        }
      }
    });
    for (const [name, reset] of [
      ['end', false],
      ['error', true],
    ] as const) {
      const c = `isolation.gate-io.${name}.${state}`;
      await guard([c], async () => {
        const g = await inputClosed(env, reset);
        add(c, `${endCode(g)}${prior(name)}`, digest(c, reset ? 'reset' : 'end'));
        if (round === 1) {
          firstRound[name] = g;
          const d = `isolation.gate-io.${name}.disposed`;
          add(d, disposedCode(g, false), digest(d, reset ? 'reset' : 'end'));
        }
      });
    }
  }

  const inactive = ['drain', 'data', 'end'].map((n) => `isolation.gate-io.${n}.inactive`);
  await guard(inactive, async () => {
    const g = await stoppedThen(env, false);
    for (const [i, event] of (['drain', 'data', 'end'] as const).entries())
      add(inactive[i]!, inactiveCode(g, event), digest(inactive[i]!, 'G1:1:2.L.bad-record'));
  });
  const errorInactive = 'isolation.gate-io.error.inactive';
  await guard([errorInactive], async () => {
    const g = await stoppedThen(env, true);
    add(errorInactive, inactiveCode(g, 'error'), digest(errorInactive, 'Z.reset'));
  });

  const small = 'isolation.gate-io.drain.small-write.active';
  await guard([small], async () => {
    const g = await released(env, 3);
    add(small, `${g.done()}.x${g.exitCode}.${g.deltas()}`, digest(small, 'G1:1:3'));
  });
  const bad = 'isolation.gate-io.data.bad-release.active';
  await guard([bad], async () => {
    const g = new GateChild(env.entry, 'plain');
    if (!(await until(() => g.ready && g.report('L') !== undefined, 3_000)))
      throw new Error('no ready line');
    g.write(ascii('Z\n'));
    await g.closedWithin();
    add(
      bad,
      `loaded-${yn(g.controls.includes('P3'))}.x${g.exitCode}.${g.deltas()}`,
      digest(bad, 'Z')
    );
  });

  // The dynamic import of processGateIo, in this process: the real `load` of the gate io.
  const load = 'isolation.gate-load.active';
  await sink.run(load, digest(load, 'mode-0'), async () => {
    const io = processGateIo(pathToFileURL(join(env.dir, 'payload.mjs')));
    const mod = await io.load();
    const fn = typeof mod?.run === 'function';
    const value = fn ? await mod.run({ mode: 0 } as never) : null;
    return `run-${fn ? 'fn' : 'none'}.value-${value ?? 'none'}`;
  });
  const missing = 'isolation.gate-load.missing.active';
  await sink.run(missing, digest(missing, 'absent'), async () => {
    const io = processGateIo(pathToFileURL(join(env.dir, 'absent.mjs')));
    return io.load().then(
      () => 'loaded',
      () => 'rejected'
    );
  });
  for (const [check, actual, input] of rows) sink.add(check, actual, input);
}
