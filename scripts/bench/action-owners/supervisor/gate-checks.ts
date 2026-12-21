// Executed checks of the capsule payload `run` (`capsuleRun`, server-workbook-calculation task
// 1.3, design section 6) inside the real worker gate. `runGate` runs with in-memory process
// effects (`GateIo`): the check writes the supervisor's release line and multiplexed control
// records with the isolation owner's own encoders, and decodes every gate record with its own
// decoder. The payload module is `{ run: capsuleRun(handlers) }`, called with the gate's own
// `PayloadControl`. No process, file or timer of the host is used; the gate timers never fire.
//
// The subject is the abort listener that `capsuleRun` adds to the gate's payload signal. States:
// `active` ends the worker input while the capsule serves; `inactive` ends the run through the
// transport first and then ends the input late; `reopened` runs a second gate with the same
// module; `disposed` sends input after the gate stopped.
import {
  formatSupervisorMessage,
  parseWorkerLine,
} from '../../../../packages/server/src/isolation/control.ts';
import {
  runGate,
  type GateIo,
  type PayloadControl,
  type PayloadModule,
} from '../../../../packages/server/src/isolation/gate.ts';
import {
  MUX_END,
  MuxDecoder,
  muxControl,
  muxRecord,
} from '../../../../packages/server/src/isolation/mux.ts';
import { capsuleRun } from '../../../../packages/server/src/supervisor/capsule-payload.ts';
import { code, listenerProbe, runCase, turns, until, type Observation } from './observe.ts';
import { CAPSULE_RUN } from './subjects.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const GATE_IDENTITY = loadedIdentity('gate');

/** How long a check waits for one gate record. A fault control reaches it; a pass does not. */
const RECORD_WAIT_MS = 500;
const MAX_RECORDS = 64;

/** A payload `run`. The checks use `capsuleRun({})`; a fault control substitutes another. */
export type PayloadRun = (control: PayloadControl) => Promise<number>;

export interface GateRun {
  /** Worker records in order: control lines, `end` for the end of the link, `data` per fragment. */
  readonly records: string[];
  readonly exits: number[];
  /** `pending`, `throw` or the resolved value of the payload `run`. */
  readonly run: string;
  /** Listeners that `run` added to the payload signal, and how many the signal still holds. */
  readonly added: number;
  held(): number;
  input(bytes: Uint8Array): void;
  inputEnd(): void;
  /** Bytes that the gate wrote after it called `exit`. */
  readonly lateWrites: number;
}

const ascii = (text: string) => new TextEncoder().encode(text);

/** Starts one gate over in-memory effects with the given payload `run`. */
export function startGate(run: PayloadRun): GateRun {
  const records: string[] = [];
  const exits: number[] = [];
  let onInput: (chunk: Uint8Array) => void = () => undefined;
  let onInputEnd: () => void = () => undefined;
  let released = false;
  let lateWrites = 0;
  let result = 'pending';
  let probe: ReturnType<typeof listenerProbe> | null = null;
  const push = (r: string) => {
    if (records.length < MAX_RECORDS) records.push(r);
  };
  const decoder = new MuxDecoder(
    {
      control: (text) => (push(parseWorkerLine(text) === null ? 'invalid' : text), true),
      data: () => (push('data'), true),
      end: () => (push('end'), true),
    },
    16 * 1024
  );
  const io: GateIo = {
    write: (bytes, done) => {
      if (exits.length > 0) lateWrites += bytes.length;
      // Before the release the gate writes only its ready line, as text.
      if (!released) push(new TextDecoder().decode(bytes).trimEnd());
      else decoder.push(bytes);
      queueMicrotask(() => done?.());
      return true;
    },
    onDrain: () => undefined,
    onInput: (listener) => {
      onInput = listener;
    },
    onInputEnd: (listener) => {
      onInputEnd = listener;
    },
    pauseInput: () => undefined,
    exit: (exitCode) => {
      exits.push(exitCode);
    },
    // The gate timeout and the close grace never fire: a check ends on records, not on time.
    setTimer: () => ({ cancel: () => undefined }),
    load: async (): Promise<PayloadModule> => ({
      run: (control) => {
        probe = listenerProbe(control.signal);
        const pending = probe.around(() => run(control));
        return pending.then(
          (value) => {
            result = String(value);
            return value;
          },
          (error: unknown) => {
            result = 'throw';
            throw error;
          }
        );
      },
    }),
  };
  runGate(io);
  return {
    records,
    exits,
    get run() {
      return result;
    },
    get added() {
      return probe?.added ?? 0;
    },
    held: () => probe?.held() ?? 0,
    input: (bytes) => {
      released = true;
      onInput(bytes);
    },
    inputEnd: () => onInputEnd(),
    get lateWrites() {
      return lateWrites;
    },
  };
}

const RESIDENT = (mode: number) => ascii(formatSupervisorMessage({ kind: 'resident', mode }));
const SINGLE_JOB = ascii(formatSupervisorMessage({ kind: 'release', job: 1, attempt: 1, mode: 0 }));
const LINK = muxControl(formatSupervisorMessage({ kind: 'link' }).trimEnd());
const BEGIN = muxControl(formatSupervisorMessage({ kind: 'begin', job: 1, attempt: 1 }).trimEnd());
const LINK_END = muxRecord(MUX_END);

const has = (g: GateRun, record: string) => g.records.includes(record);
const doneOf = (g: GateRun) => g.records.find((r) => r.startsWith('D'))?.slice(1, 2) ?? 'none';
const exitOf = (g: GateRun) => (g.exits.length === 0 ? 'none' : String(g.exits[0]));

async function released(g: GateRun, release: Uint8Array): Promise<string> {
  g.input(release);
  const ready = await until(() => has(g, 'K') || g.exits.length > 0, RECORD_WAIT_MS);
  return ready && has(g, 'K') ? 'yes' : 'no';
}

async function ended(g: GateRun): Promise<void> {
  await until(() => g.exits.length > 0 && g.run !== 'pending', RECORD_WAIT_MS);
  await turns();
}

/** The gate ends its input while the capsule serves: the payload signal aborts. */
export async function runActive(run: PayloadRun) {
  const g = startGate(run);
  const ready = await released(g, RESIDENT(0));
  const added = g.added;
  g.inputEnd();
  await ended(g);
  return code([
    ['ready', ready],
    ['added', added],
    ['run', g.run],
    ['done', doneOf(g)],
    ['exit', exitOf(g)],
    ['held', g.held()],
  ]);
}

/** A release that the capsule refuses: another payload mode, or a single-job release. */
export async function runRefused(run: PayloadRun, release: Uint8Array) {
  const g = startGate(run);
  const ready = await released(g, release);
  await ended(g);
  return code([
    ['ready', ready],
    ['added', g.added],
    ['run', g.run],
    ['done', doneOf(g)],
    ['exit', exitOf(g)],
  ]);
}

/** The transport ends first (the link ends), so `run` resolves; then the input ends late. */
export async function runInactive(run: PayloadRun) {
  const g = startGate(run);
  const ready = await released(g, RESIDENT(0));
  g.input(LINK);
  g.input(LINK_END);
  await ended(g);
  // Retention counts after the run ended and before the late event.
  const held = g.held();
  const records = g.records.length;
  g.inputEnd();
  await turns();
  return code([
    ['ready', ready],
    ['run', g.run],
    ['done', doneOf(g)],
    ['exit', exitOf(g)],
    ['late', g.records.length === records && g.exits.length === 1 ? 'none' : 'changed'],
    ['held', held],
  ]);
}

/** A second gate with the same payload module, after the first one stopped. */
export async function runReopened(run: PayloadRun) {
  const first = startGate(run);
  await released(first, RESIDENT(0));
  first.inputEnd();
  await ended(first);
  const firstRecords = first.records.length;
  const g = startGate(run);
  const ready = await released(g, RESIDENT(0));
  g.inputEnd();
  await ended(g);
  return code([
    [
      'prior',
      first.records.length === firstRecords && first.exits.length === 1 ? 'none' : 'changed',
    ],
    ['ready', ready],
    ['run', g.run],
    ['done', doneOf(g)],
    ['exit', exitOf(g)],
    ['held', g.held()],
  ]);
}

/** Input after the gate stopped: a begin record and a second end of input. */
export async function runDisposed(run: PayloadRun) {
  const g = startGate(run);
  await released(g, RESIDENT(0));
  g.inputEnd();
  await ended(g);
  const records = g.records.length;
  g.input(BEGIN);
  g.inputEnd();
  await turns();
  return code([
    ['late', g.records.length === records && g.lateWrites === 0 ? 'none' : 'changed'],
    ['exits', g.exits.length],
    ['held', g.held()],
  ]);
}

interface GateCase {
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly release: string;
  readonly expected: string;
  readonly body: (run: PayloadRun) => Promise<string>;
}

const RUN = 'supervisor.capsule-run';

export const GATE_CASES: readonly GateCase[] = [
  {
    check: `${RUN}.active.input-end`,
    state: 'active',
    role: 'positive',
    release: 'resident-0',
    expected: 'ready-yes.added-1.run-0.done-2.exit-0.held-0',
    body: runActive,
  },
  {
    check: `${RUN}.active.mode-refused`,
    state: 'active',
    role: 'control',
    release: 'resident-3',
    expected: 'ready-no.added-0.run-throw.done-1.exit-1',
    body: (run) => runRefused(run, RESIDENT(3)),
  },
  {
    check: `${RUN}.active.single-job-refused`,
    state: 'active',
    role: 'control',
    release: 'single-job-0',
    expected: 'ready-no.added-0.run-throw.done-1.exit-1',
    body: (run) => runRefused(run, SINGLE_JOB),
  },
  {
    check: `${RUN}.inactive.link-ended`,
    state: 'inactive',
    role: 'positive',
    release: 'resident-0',
    expected: 'ready-yes.run-0.done-0.exit-0.late-none.held-0',
    body: runInactive,
  },
  {
    check: `${RUN}.reopened.second-gate`,
    state: 'reopened',
    role: 'positive',
    release: 'resident-0',
    expected: 'prior-none.ready-yes.run-0.done-2.exit-0.held-0',
    body: runReopened,
  },
  {
    check: `${RUN}.disposed.after-exit`,
    state: 'disposed',
    role: 'positive',
    release: 'resident-0',
    expected: 'late-none.exits-1.held-0',
    body: runDisposed,
  },
];

/** The payload of the checks: the capsule run with no application handler. */
export const capsulePayload = (): PayloadRun => capsuleRun({});

/** Runs the gate cases, each with fresh gates. */
export async function gateChecks(
  make: () => PayloadRun = capsulePayload,
  cases: readonly GateCase[] = GATE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    out.push(
      await runCase({
        id: CAPSULE_RUN,
        check: k.check,
        adapter: 'server',
        state: k.state,
        role: k.role,
        input: {
          harness: 'gate-memory-io',
          source: GATE_IDENTITY.digest,
          release: k.release,
          handlers: 'none',
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(make()),
      })
    );
  }
  return out;
}
