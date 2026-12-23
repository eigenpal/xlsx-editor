// In-process isolation checks: the worker gate on an in-memory gate io (its abort listener and
// the inline `destroy` of its payload link), the abort listeners of the trusted test payload, the
// supervisor link, and the close paths of the executor, the worker run and the resident worker.
// The executor runs on the owner's trusted in-memory host (`__tests__/fake-host.ts`), which runs
// the real executor, the real worker run and the real gate in one process. Nothing here touches
// the host: no process, no group, no container and no file outside memory.

import { getEventListeners } from 'node:events';
import {
  FakeWorld,
  makeExecutor,
  sleep,
} from '../../../../../packages/server/src/isolation/__tests__/fake-host.ts';
import {
  runGate,
  type GateIo,
  type OperationRequest,
  type PayloadControl,
  type PayloadModule,
} from '../../../../../packages/server/src/isolation/gate.ts';
import {
  MUX_CONTROL,
  MUX_END,
  muxControl,
  muxRecord,
} from '../../../../../packages/server/src/isolation/mux.ts';
import {
  run as payloadRun,
  TEST_MODE_AWAIT_CANCEL,
  TEST_MODE_RESIDENT,
} from '../../../../../packages/server/src/isolation/test-payload.ts';
import { SupervisorLink } from '../../../../../packages/server/src/isolation/worker-link.ts';
import { handlerCounts, inputDigest, Sink, turns, until, yn } from './common.ts';
import { SubjectTimers } from './timers.ts';

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0));

/** A record of the gate output: tag and payload text. */
interface OutRecord {
  readonly tag: number;
  readonly text: string;
}

/** Split gate output after the `R1` line into mux records. Independent of `mux.ts`. */
export function decodeRecords(bytes: Uint8Array): OutRecord[] | null {
  const out: OutRecord[] = [];
  let at = 0;
  while (at < bytes.length) {
    if (bytes.length - at < 5) return null;
    const tag = bytes[at]!;
    const len =
      ((bytes[at + 1]! << 24) | (bytes[at + 2]! << 16) | (bytes[at + 3]! << 8) | bytes[at + 4]!) >>>
      0;
    if (bytes.length - at - 5 < len) return null;
    const payload = bytes.subarray(at + 5, at + 5 + len);
    out.push({ tag, text: tag === MUX_CONTROL ? String.fromCharCode(...payload) : '' });
    at += 5 + len;
  }
  return out;
}

/** The worker gate on in-memory effects: manual input, timers and exit. */
export function memoryGate(load: () => Promise<PayloadModule>) {
  const writes: Uint8Array[] = [];
  const input: ((chunk: Uint8Array) => void)[] = [];
  const inputEnd: (() => void)[] = [];
  const drain: (() => void)[] = [];
  const exits: number[] = [];
  const timers: { ms: number; fn: () => void; cancelled: boolean }[] = [];
  const io: GateIo = {
    write(bytes, done) {
      writes.push(bytes.slice());
      if (done) queueMicrotask(done);
      return true;
    },
    onDrain: (l) => void drain.push(l),
    onInput: (l) => void input.push(l),
    onInputEnd: (l) => void inputEnd.push(l),
    pauseInput: () => undefined,
    exit: (code) => void exits.push(code),
    setTimer(ms, fn) {
      const t = { ms, fn, cancelled: false };
      timers.push(t);
      return { cancel: () => void (t.cancelled = true) };
    },
    load,
  };
  runGate(io);
  const records = (): OutRecord[] => {
    const rest = writes.slice(1);
    const total = rest.reduce((n, w) => n + w.length, 0);
    const all = new Uint8Array(total);
    let at = 0;
    for (const w of rest) {
      all.set(w, at);
      at += w.length;
    }
    return decodeRecords(all) ?? [];
  };
  return {
    writes,
    exits,
    line: (text: string) => input.forEach((l) => l(ascii(text))),
    control: (text: string) => input.forEach((l) => l(muxControl(text))),
    raw: (bytes: Uint8Array) => input.forEach((l) => l(bytes)),
    end: () => inputEnd.forEach((l) => l()),
    fireTimers: (ms: number) => {
      for (const t of timers.splice(0)) if (!t.cancelled && t.ms === ms) t.fn();
    },
    records,
    controls: () =>
      records()
        .filter((r) => r.tag === MUX_CONTROL)
        .map((r) => r.text),
    ends: () => records().filter((r) => r.tag === MUX_END).length,
  };
}

/**
 * A resident payload for the gate abort listener. Job 11 waits for its operation signal and
 * rejects on abort. Job 15 resolves with 15 at once. It keeps the operation signals it saw.
 */
function residentPayload() {
  const signals = new Map<number, AbortSignal>();
  let control: PayloadControl | null = null;
  const mod: PayloadModule = {
    async run(c) {
      control = c;
      const handler = (op: OperationRequest): Promise<number> => {
        signals.set(op.job, op.signal);
        if (op.job === 15) return Promise.resolve(15);
        return new Promise((_, reject) => {
          op.signal.addEventListener('abort', () => reject(new Error('cancelled')));
        });
      };
      if (!c.operations(handler)) {
        await new Promise<void>((r) => c.signal.addEventListener('abort', () => r()));
        return 0;
      }
      await new Promise<void>((r) => c.signal.addEventListener('abort', () => r()));
      return 0;
    },
  };
  return { mod, signals, signal: () => control?.signal ?? null };
}

const opEnds = (controls: string[]) => controls.filter((t) => t.startsWith('E'));

async function gateAbort(sink: Sink): Promise<void> {
  const settings = 'H7.B11:1.B15:1';
  const begin = async (job: number) => {
    const p = residentPayload();
    const g = memoryGate(async () => p.mod);
    g.line('H7\n');
    await turns(6);
    if (!g.controls().includes('K')) throw new Error('not resident');
    g.control(`B${job}:1`);
    await turns(4);
    return { g, p };
  };
  const code = (g: ReturnType<typeof memoryGate>, p: ReturnType<typeof residentPayload>) => {
    const ends = opEnds(g.controls());
    const aborted = p.signals.get(11)?.aborted ?? p.signals.get(15)?.aborted ?? false;
    return `e${ends.length}.c${ends.filter((t) => t.startsWith('E2')).length}.a${aborted ? 1 : 0}.x${g.exits[0] ?? 'n'}`;
  };
  const check = (state: string) => `isolation.gate-abort.${state}`;
  await sink.run(check('active'), inputDigest(check('active'), settings), async () => {
    const { g, p } = await begin(11);
    g.end();
    await turns(6);
    return code(g, p);
  });
  await sink.run(check('inactive'), inputDigest(check('inactive'), settings), async () => {
    const { g, p } = await begin(15);
    g.end();
    await turns(6);
    return `${code(g, p)}.signal-${yn(p.signal()?.aborted === true)}`;
  });
  await sink.run(check('reopened'), inputDigest(check('reopened'), settings), async () => {
    const first = await begin(11);
    first.g.end();
    await turns(6);
    first.g.fireTimers(250);
    const prior = opEnds(first.g.controls()).length;
    const { g, p } = await begin(11);
    g.end();
    await turns(6);
    const after = opEnds(first.g.controls()).length;
    return `${code(g, p)}.prior-e${after === prior ? prior : 'changed'}`;
  });
  await sink.run(check('disposed'), inputDigest(check('disposed'), settings), async () => {
    const { g, p } = await begin(11);
    g.raw(muxRecord(9));
    await turns(4);
    const writes = g.writes.length;
    g.end();
    await turns(6);
    return `${code(g, p)}.after${g.writes.length - writes}`;
  });
  const control = 'isolation.gate-abort.begin-single.active';
  await sink.run(control, inputDigest(control, 'G1:1:7.B11:1'), async () => {
    const p = residentPayload();
    const g = memoryGate(async () => p.mod);
    g.line('G1:1:7\n');
    await turns(6);
    g.control('B11:1');
    await turns(4);
    return code(g, p);
  });
}

async function gateLinkDestroy(sink: Sink): Promise<void> {
  // Mode 1: destroy after the supervisor opened the link. Mode 2: destroy before it opens.
  const scenario = async (beforeOpen: boolean, twice: boolean) => {
    const seen = { write: true as boolean, secondWrites: -1 };
    let gate: ReturnType<typeof memoryGate> | null = null;
    const mod: PayloadModule = {
      run(control) {
        return new Promise((resolve) => {
          let opened = false;
          control.link.start({
            data: () => undefined,
            drain() {
              if (opened) return;
              opened = true;
              if (beforeOpen) return;
              control.link.destroy();
              seen.write = control.link.write([Uint8Array.of(1)], () => undefined);
              if (twice && gate) {
                const n = gate.writes.length;
                control.link.destroy();
                seen.secondWrites = gate.writes.length - n;
              }
              resolve(0);
            },
            end: () => undefined,
            error: () => resolve(0),
          });
          if (beforeOpen) {
            // Stay alive until the input ends, so the gate can still send the deferred end.
            control.link.destroy();
            control.signal.addEventListener('abort', () => resolve(0));
          }
        });
      },
    };
    gate = memoryGate(async () => mod);
    gate.line('G1:1:5\n');
    await turns(6);
    const endsBefore = gate.ends();
    gate.control('L');
    await turns(6);
    return { g: gate, seen, endsBefore };
  };
  const settings = 'G1:1:5.L';
  let check = 'isolation.gate-link.destroy.active';
  await sink.run(check, inputDigest(check, settings), async () => {
    const { g, seen } = await scenario(false, false);
    return `end${g.ends()}.write-${seen.write}`;
  });
  check = 'isolation.gate-link.destroy.disposed';
  await sink.run(check, inputDigest(check, settings), async () => {
    const { g, seen } = await scenario(false, true);
    return `end${g.ends()}.noop-${yn(seen.secondWrites === 0)}`;
  });
  check = 'isolation.gate-link.destroy.before-open.active';
  await sink.run(check, inputDigest(check, settings, 'before-open'), async () => {
    const { g, endsBefore } = await scenario(true, false);
    const ends = g.ends();
    g.end();
    await turns(6);
    return `end${endsBefore}.deferred-end${ends}`;
  });
}

/** The trusted payload's abort listeners: resident run, await-cancel run, waitForAbort. */
type PayloadKey = 'resident' | 'await-cancel' | 'wait-for-abort';

function payloadControl(mode: number, signal: AbortSignal) {
  let handler: ((op: OperationRequest) => Promise<number>) | null = null;
  const control: PayloadControl = {
    job: 1,
    attempt: 1,
    mode,
    signal,
    phase: () => undefined,
    link: { start() {}, write: () => false, end() {}, destroy() {} },
    operations: (next) => {
      handler = next;
      return true;
    },
    resident: mode === TEST_MODE_RESIDENT,
  };
  return { control, handler: () => handler };
}

/**
 * Start the subject and return its settle promise and the signal that its listener holds. With
 * `timers`, the subject starts and aborts inside that probe, and the harness waits stay outside.
 */
async function startPayload(key: PayloadKey, preAbort: boolean, timers?: SubjectTimers) {
  const outer = new AbortController();
  const target = new AbortController();
  if (preAbort) (key === 'wait-for-abort' ? target : outer).abort();
  const mode = key === 'await-cancel' ? TEST_MODE_AWAIT_CANCEL : TEST_MODE_RESIDENT;
  const { control, handler } = payloadControl(mode, outer.signal);
  const signal = key === 'wait-for-abort' ? target.signal : outer.signal;
  const base = getEventListeners(signal, 'abort').length;
  const start = () => payloadRun(control);
  const runPromise = timers ? timers.run(start) : start();
  let pending: Promise<number> = runPromise;
  if (key === 'wait-for-abort') {
    await turns(2);
    const h = handler();
    if (h === null) throw new Error('no operations');
    // Operation kind 2 waits through `waitForAbort` (job ordinal modulo 10).
    const begin = () => h({ job: 12, attempt: 1, signal: target.signal, phase: () => undefined });
    pending = timers ? timers.run(begin) : begin();
  }
  const state = { settled: 0, value: 'none' as string };
  pending.then(
    (v) => {
      state.settled++;
      state.value = String(v);
    },
    () => {
      state.settled++;
      state.value = 'rej';
    }
  );
  await turns(2);
  const delta = getEventListeners(signal, 'abort').length - base;
  const stop = () => (key === 'wait-for-abort' ? target : outer).abort();
  const abort = () => (timers ? timers.end(stop) : stop());
  return { state, delta, abort, signal, outer, runPromise };
}

/** The abort listeners of the trusted payload. Exported for the tests. */
export async function payloadListeners(sink: Sink): Promise<void> {
  for (const key of ['resident', 'await-cancel', 'wait-for-abort'] as const) {
    const name = `isolation.payload.${key}`;
    const settings = `${key}.job-12`;
    const activeRun = async (pre = false, timers?: SubjectTimers) => {
      const t = await startPayload(key, pre, timers);
      const start = performance.now();
      if (!pre) t.abort();
      const prompt = await until(() => t.state.settled > 0, 1_000);
      const fast = prompt && performance.now() - start < 1_000;
      return { t, code: `v${t.state.value}.l${t.delta}.prompt-${yn(fast)}` };
    };
    const release = async (t: Awaited<ReturnType<typeof startPayload>>) => {
      // The wait-for-abort operation runs in a resident run: end that run too.
      if (key === 'wait-for-abort') t.outer.abort();
      await t.runPromise.catch(() => undefined);
    };
    await sink.run(`${name}.active`, inputDigest(`${name}.active`, settings), async () => {
      const { t, code } = await activeRun();
      await release(t);
      return code;
    });
    await sink.run(`${name}.inactive`, inputDigest(`${name}.inactive`, settings), async () => {
      const { t } = await activeRun();
      const value = t.state.value;
      t.signal.dispatchEvent(new Event('abort'));
      await turns(4);
      await release(t);
      const again = t.state.settled - 1 + (t.state.value === value ? 0 : 1);
      return `settled-${t.state.settled === 1 ? 'once' : t.state.settled}.again${again}`;
    });
    await sink.run(`${name}.reopened`, inputDigest(`${name}.reopened`, settings), async () => {
      const first = await activeRun();
      await release(first.t);
      const second = await activeRun();
      await release(second.t);
      const prior = first.t.state.settled === 1 ? 'settled' : 'changed';
      return `${second.code}.prior-${prior}`;
    });
    await sink.run(`${name}.disposed`, inputDigest(`${name}.disposed`, settings), async () => {
      const timers = new SubjectTimers();
      try {
        const { t } = await activeRun(false, timers);
        await release(t);
        await turns(4);
        // Both waits start a timer. A probe that saw none proves nothing about its clear.
        if (key !== 'resident' && timers.started === 0) throw new Error('no timer seen');
        const left = timers.left;
        const settled = t.state.settled;
        t.signal.dispatchEvent(new Event('abort'));
        await turns(4);
        return `timers${left}.again${t.state.settled - settled}`;
      } finally {
        timers.dispose();
      }
    });
    const control = `${name}.pre-aborted.active`;
    await sink.run(control, inputDigest(control, settings, 'pre-aborted'), async () => {
      const { t, code } = await activeRun(true);
      await release(t);
      return code;
    });
  }
}

async function supervisorLink(sink: Sink): Promise<void> {
  const make = (closed: boolean) => {
    const writes: Uint8Array[] = [];
    const out = {
      write: (bytes: Uint8Array) => {
        writes.push(bytes.slice());
        return true;
      },
      closed,
    };
    return { link: new SupervisorLink(out), writes };
  };
  const ends = (writes: Uint8Array[]) => writes.filter((w) => w[0] === MUX_END).length;
  let check = 'isolation.supervisor-link.destroy.active';
  await sink.run(check, inputDigest(check, 'L.end'), () => {
    const { link, writes } = make(false);
    const h = handlerCounts();
    link.start(h.handlers);
    link.destroy();
    const write = link.write([Uint8Array.of(1)], () => undefined);
    link.deliver(Uint8Array.of(2));
    return `end${ends(writes)}.write-${write}.data${h.c.data}`;
  });
  check = 'isolation.supervisor-link.destroy.disposed';
  await sink.run(check, inputDigest(check, 'L.end.end'), () => {
    const { link, writes } = make(false);
    link.start(handlerCounts().handlers);
    link.destroy();
    const n = writes.length;
    link.destroy();
    return `end${ends(writes)}.noop-${yn(writes.length === n)}`;
  });
  check = 'isolation.supervisor-link.destroy.output-closed.active';
  await sink.run(check, inputDigest(check, 'closed'), () => {
    const { link, writes } = make(true);
    const h = handlerCounts();
    link.start(h.handlers);
    link.destroy();
    return `end${ends(writes)}.error${h.c.error}`;
  });
}

async function openedExecutor(world = new FakeWorld()) {
  const ex = makeExecutor(world);
  const r = await ex.open();
  if (!r.ok) throw new Error('open refused');
  return { world, ex };
}

async function working(world: FakeWorld) {
  const { ex } = await openedExecutor(world);
  const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
  if (!r.ok) throw new Error('launch refused');
  for (let i = 0; i < 200 && r.value.record.phase !== 'working'; i++) await sleep(5);
  if (r.value.record.phase !== 'working') throw new Error('not working');
  return { ex, run: r.value };
}

const staged = (world: FakeWorld): number =>
  [...world.staged.keys()].filter((k) => k.startsWith('/state/')).length;

async function executorFamily(sink: Sink): Promise<void> {
  const settings = `mode-${TEST_MODE_AWAIT_CANCEL}.job-1`;
  let check = 'isolation.worker-run.close.active';
  await sink.run(check, inputDigest(check, settings), async () => {
    const world = new FakeWorld();
    const { ex, run } = await working(world);
    const o = await run.close();
    await ex.close();
    const head = o.kind === 'exited' ? `exited.${o.attribution}` : `refused.${o.reason}`;
    return `${head}.${o.record.cleanup}.containers${world.containers.size}`;
  });
  check = 'isolation.worker-run.close.disposed';
  await sink.run(check, inputDigest(check, settings), async () => {
    const world = new FakeWorld();
    const { ex, run } = await working(world);
    const o = await run.close();
    const calls = world.hostCalls.length;
    const again = await run.close();
    const code = `same-outcome-${yn(again === o)}.host-calls${world.hostCalls.length - calls}`;
    await ex.close();
    return code;
  });
  check = 'isolation.worker-run.close.before-release.active';
  await sink.run(check, inputDigest(check, settings, 'before-release'), async () => {
    const { ex } = await openedExecutor();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error('launch refused');
    const o = await r.value.close();
    await ex.close();
    return o.kind === 'refused' ? `refused.${o.reason}` : `exited.${o.attribution}`;
  });

  const resident = async (world: FakeWorld) => {
    const { ex } = await openedExecutor(world);
    const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
    if (!r.ok) throw new Error('start refused');
    const ready = await r.value.ready;
    if (!ready.ok) throw new Error('not ready');
    return { ex, w: r.value };
  };
  const rsettings = `mode-${TEST_MODE_RESIDENT}`;
  check = 'isolation.resident.close.active';
  await sink.run(check, inputDigest(check, rsettings), async () => {
    const { ex, w } = await resident(new FakeWorld());
    const o = await w.close();
    const slots = ex.snapshot().slotsInUse;
    await ex.close();
    return `${o.record.state}.${o.record.attribution}.${o.cleanup}.slots${slots}`;
  });
  check = 'isolation.resident.close.disposed';
  await sink.run(check, inputDigest(check, rsettings), async () => {
    const world = new FakeWorld();
    const { ex, w } = await resident(world);
    const o = await w.close();
    const calls = world.hostCalls.length;
    const again = await w.close();
    const code = `same-outcome-${yn(again === o)}.host-calls${world.hostCalls.length - calls}`;
    await ex.close();
    return code;
  });
  check = 'isolation.resident.close.busy.active';
  await sink.run(check, inputDigest(check, rsettings, 'job-12'), async () => {
    const { ex, w } = await resident(new FakeWorld());
    const op = await w.begin({ job: 12, attempt: 1 });
    if (!op.ok) throw new Error('begin refused');
    await sleep(20);
    const o = await w.close();
    const settled = await op.value.settled;
    await ex.close();
    return `${o.record.state}.${o.record.attribution}.${settled.status}`;
  });

  check = 'isolation.executor.close.active';
  await sink.run(check, inputDigest(check, settings), async () => {
    const world = new FakeWorld();
    const { ex, run } = await working(world);
    const code = await ex.close();
    const o = await run.outcome;
    const worker = o.kind === 'exited' ? o.attribution : o.reason;
    const again = ex.launch({ job: 2, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    const refuse = !again.ok && again.reason === 'executor-closed';
    return `${code}.worker-${worker}.containers${world.containers.size}.staged${staged(world)}.${refuse ? 'refuse-launch' : 'launch-open'}`;
  });
  check = 'isolation.executor.close.disposed';
  await sink.run(check, inputDigest(check, settings), async () => {
    const world = new FakeWorld();
    const { ex } = await working(world);
    await ex.close();
    const calls = world.hostCalls.length;
    const code = await ex.close();
    return `${code}.host-calls${world.hostCalls.length - calls}`;
  });
  check = 'isolation.executor.close.remove-fails.active';
  await sink.run(check, inputDigest(check, settings, 'remove-fails'), async () => {
    const world = new FakeWorld();
    const { ex } = await working(world);
    world.faults.removeFails = true;
    return await ex.close();
  });
}

/** The core group: lifecycle routes of the isolation layer. */
export async function isolationCore(sink: Sink): Promise<void> {
  await gateLinkDestroy(sink);
  await supervisorLink(sink);
  await executorFamily(sink);
}

/** The server group: in-process listener sites of the isolation layer. */
export async function isolationServer(sink: Sink): Promise<void> {
  await gateAbort(sink);
  await payloadListeners(sink);
}
