// The createNodeHostRunner checks: the four stdio listeners of `attach`. The runner starts the
// configured container tool with fixed arguments and no shell. Here the tool path names a
// trusted synthetic tool in the harness directory (`fixtures.ts`), so the real runner starts a
// real child with real pipes, and no container runtime, service manager or group is touched.
//
// The runner never removes these listeners: it relies on the end of the child streams. So
// `inactive` is the owner after it ended the input (writes are refused before they reach the
// stream) or stopped the client (output stops), and `disposed` is the owner after the child
// exited (late exit listeners run at once, input stays closed, output stays still).

import type { LinuxExecutorConfig } from '../../../../../packages/server/src/isolation/config.ts';
import type { AttachedWorker } from '../../../../../packages/server/src/isolation/host.ts';
import { createNodeHostRunner } from '../../../../../packages/server/src/isolation/node-host.ts';
import { inputDigest, Sink, sleep, until, yn } from './common.ts';

const ECHO = '1'.repeat(64);
const SLOW = '2'.repeat(64);
const CLOSED = '3'.repeat(64);
const CHATTER = '4'.repeat(64);
const BIG = 4 * 1024 * 1024;
const ECHO_TEXT = 'hello';
const SMALL = 16;
const BAD_ID = 'not-an-id';
/** The exact scenario values, in every input digest of this file. */
const SCENARIO = JSON.stringify({ ECHO, SLOW, CLOSED, CHATTER, BIG, ECHO_TEXT, SMALL, BAD_ID });

interface Attached {
  readonly w: AttachedWorker;
  readonly seen: { out: number[]; err: number[]; drain: number; exit: number };
}

function attach(tool: string, id: string): Attached | null {
  // Only the tool path is read by `attach`; the other fields stay out of this check.
  const runner = createNodeHostRunner({ containerTool: tool } as unknown as LinuxExecutorConfig);
  const w = runner.attach(id);
  if (w === null) return null;
  const seen = { out: [] as number[], err: [] as number[], drain: 0, exit: 0 };
  w.onStdout((b) => {
    for (const x of b) if (seen.out.length < 4096) seen.out.push(x);
  });
  w.onStderr((b) => {
    for (const x of b) if (seen.err.length < 4096) seen.err.push(x);
  });
  w.onDrain(() => seen.drain++);
  w.onExit(() => seen.exit++);
  return { w, seen };
}

async function started(tool: string, id: string): Promise<Attached> {
  const a = attach(tool, id);
  if (a === null) throw new Error('attach refused');
  if (!(await until(() => a.seen.err.length > 0, 3_000))) throw new Error('tool not ready');
  return a;
}

async function ended(a: Attached): Promise<void> {
  a.w.endInput();
  if (!(await until(() => a.seen.exit > 0, 4_000))) a.w.stopClient();
  await until(() => a.seen.exit > 0, 1_000);
}

const text = (bytes: number[]) => String.fromCharCode(...bytes);

/** What a late exit listener, the input and the output show after the child exited. */
async function disposedFacts(a: Attached): Promise<string> {
  let late = false;
  a.w.onExit(() => {
    late = true;
  });
  const out = a.seen.out.length;
  const err = a.seen.err.length;
  const write = a.w.write('z');
  await sleep(100);
  const frozen = a.seen.out.length === out && a.seen.err.length === err && !write;
  return `x${a.seen.exit}.closed-${yn(a.w.closed)}.late-exit-${yn(late)}.frozen-${yn(frozen)}`;
}

export async function hostServer(sink: Sink, tool: string, toolText: string): Promise<void> {
  const digest = (check: string, ...parts: string[]) =>
    inputDigest(check, toolText, SCENARIO, ...parts);
  const listeners = ['input-error', 'drain', 'stdout', 'stderr'] as const;
  type L = (typeof listeners)[number];

  const active: Record<L, () => Promise<[string, Attached]>> = {
    'input-error': async () => {
      const a = await started(tool, CLOSED);
      a.w.write('x');
      await sleep(50);
      a.w.write('y');
      await until(() => a.w.closed || a.seen.exit > 0, 1_000);
      const code = `closed-before-exit-${yn(a.w.closed && a.seen.exit === 0)}`;
      a.w.stopClient();
      await until(() => a.seen.exit > 0, 2_000);
      return [code, a];
    },
    drain: async () => {
      const a = await started(tool, SLOW);
      const write = a.w.write(new Uint8Array(BIG));
      await until(() => a.seen.drain > 0, 2_000);
      const code = `write-${write}.drain${a.seen.drain}`;
      await ended(a);
      return [code, a];
    },
    stdout: async () => {
      const a = await started(tool, ECHO);
      a.w.write(ECHO_TEXT);
      await until(() => a.seen.out.length >= ECHO_TEXT.length, 2_000);
      const code = text(a.seen.out) === ECHO_TEXT ? 'echo-ok' : 'echo-bad';
      await ended(a);
      return [code, a];
    },
    stderr: async () => {
      const a = await started(tool, ECHO);
      const code = text(a.seen.err) === 'S' ? 'marker-ok' : 'marker-bad';
      await ended(a);
      return [code, a];
    },
  };

  for (const l of listeners) {
    const name = `isolation.host.${l}`;
    let first: Attached | null = null;
    await sink.run(`${name}.active`, digest(`${name}.active`), async () => {
      const [code, a] = await active[l]();
      first = a;
      return code;
    });
    await sink.run(`${name}.reopened`, digest(`${name}.reopened`), async () => {
      if (first === null) return 'prior-missing';
      const prior = first as Attached;
      const [code] = await active[l]();
      return `${code}.prior-x${prior.seen.exit}`;
    });
    await sink.run(`${name}.disposed`, digest(`${name}.disposed`), async () => {
      const a = await started(tool, l === 'drain' ? SLOW : l === 'input-error' ? CLOSED : ECHO);
      if (l === 'input-error') a.w.stopClient();
      await ended(a);
      const facts = await disposedFacts(a);
      if (l === 'stdout' || l === 'stderr') return facts;
      const base = facts.replace(/\.frozen-[yn]$/, '');
      return l === 'drain' ? `${base}.drain${a.seen.drain}` : base;
    });
    await sink.run(`${name}.inactive`, digest(`${name}.inactive`), async () => {
      if (l === 'input-error' || l === 'drain') {
        const a = await started(tool, l === 'drain' ? SLOW : CLOSED);
        a.w.endInput();
        const write = a.w.write(l === 'drain' ? new Uint8Array(BIG) : 'x');
        await sleep(l === 'drain' ? 500 : 100);
        const code =
          l === 'drain'
            ? `refused-${yn(!write)}.drain${a.seen.drain}`
            : `refused-${yn(!write)}.closed-${yn(a.w.closed)}`;
        a.w.stopClient();
        await until(() => a.seen.exit > 0, 2_000);
        return code;
      }
      const a = await started(tool, CHATTER);
      const stream = l === 'stdout' ? a.seen.out : a.seen.err;
      await until(() => stream.length > 3, 2_000);
      a.w.stopClient();
      const stopped = await until(() => a.seen.exit > 0, 2_000);
      const at = stream.length;
      await sleep(100);
      return `stopped-${yn(stopped)}.frozen-${yn(stream.length === at)}`;
    });
  }

  const openPeer = 'isolation.host.input-error.open-peer.active';
  await sink.run(openPeer, digest(openPeer), async () => {
    const a = await started(tool, ECHO);
    a.w.write('x');
    await sleep(50);
    a.w.write('y');
    await sleep(150);
    const code = `closed-before-exit-${yn(a.w.closed && a.seen.exit === 0)}`;
    await ended(a);
    return code;
  });
  const small = 'isolation.host.drain.small-write.active';
  await sink.run(small, digest(small), async () => {
    const a = await started(tool, ECHO);
    const write = a.w.write(new Uint8Array(SMALL));
    await sleep(200);
    const code = `write-${write}.drain${a.seen.drain}`;
    await ended(a);
    return code;
  });
  for (const l of ['stdout', 'stderr'] as const) {
    const check = `isolation.host.${l}.bad-id.active`;
    await sink.run(check, digest(check, BAD_ID), () =>
      attach(tool, BAD_ID) === null ? 'attach-null' : 'attached'
    );
  }
}
