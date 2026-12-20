// Fixed scope of the connected session teardown checks. The action inventory assigns editor
// lifecycle methods to the two UI adapters, server lifecycle methods to core, and the subscription
// in the binding to server. No source under test supplies a check's expected outcome.
import type { Adapter, SubjectState } from '../../action-inventory/index.ts';
import { canonical, inputDigest } from '../supervisor/observe.ts';

const EDITOR = ['react', 'vue'] as const;
const ENGINE = ['core'] as const;
const LIFE = ['active', 'disposed'] as const;
export type UI = (typeof EDITOR)[number];
const route = (id: string, adapters: typeof EDITOR | typeof ENGINE) =>
  ({ id: 'lifecycle:' + id, adapters, states: LIFE, kind: 'route' }) as const;
export const SITES = {
  controller: route('core/ConnectionController:dispose>ConnectionController.dispose', EDITOR),
  editor: route('core/Editor:close>Editor.close', EDITOR),
  inputs: route('core/InputBook:dispose>InputBook.dispose', EDITOR),
  client: route('core/WatchClientImpl:dispose>WatchClientImpl.dispose', EDITOR),
  bridge: route('server/Bridge:dispose>Bridge.dispose', ENGINE),
  hub: route('server/Hub:dispose>Hub.dispose', ENGINE),
  binding: route('server/bindWorkbookConnection:dispose@object>inline', ENGINE),
  listener: {
    id: 'consumer:packages/server/src/workbook-connection/binding/binding.ts#bindWorkbookConnection:adapter.addEventListener:1',
    adapters: ['server'],
    states: ['active', 'inactive', 'reopened', 'disposed'],
    kind: 'consumer',
  },
} as const;
export type Site = keyof typeof SITES;
export interface Observation {
  readonly site: Site;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  readonly check: string;
  readonly expected: string;
  readonly actual: string;
  readonly differences: readonly string[];
}
export interface Control {
  readonly fault: string;
  readonly site: Site;
  readonly adapter: Adapter;
  readonly detected: boolean;
}
export interface Trials {
  readonly observations: Observation[];
  readonly controls: Control[];
}
export const trials = (): Trials => ({ observations: [], controls: [] });

const outcome = (facts: object) => 'v-' + inputDigest('session', facts).slice(0, 40);
type Facts = Record<string, unknown>;

/** Compare named work units and independent effects. Only digests leave the probe. */
export function observe<S extends Site>(
  site: S,
  adapter: (typeof SITES)[S]['adapters'][number],
  state: (typeof SITES)[S]['states'][number],
  expected: Facts,
  actual: Facts,
  variant = 'release'
): Observation {
  const keys = new Set([...Object.keys(expected), ...Object.keys(actual)]);
  const differences = [...keys].filter((k) => canonical(expected[k]) !== canonical(actual[k]));
  return {
    site,
    adapter,
    state,
    check: ['connection-lifecycle', adapter, site, variant, state].join('.'),
    expected: outcome(expected),
    actual: outcome(actual),
    differences,
  };
}

/** A control must break its own measurement. An unrelated failure cannot satisfy it. */
export function detect(
  baseline: Observation[],
  changed: Observation[],
  fault: string,
  site: Site,
  state: SubjectState,
  field: string,
  variant = 'release'
): Control {
  const match = (o: Observation) =>
    o.site === site && o.state === state && o.check.endsWith('.' + variant + '.' + state);
  const a = baseline.find(match);
  const b = changed.find(match);
  if (!a || !b || a.check !== b.check || a.expected !== b.expected) throw new Error('control-pair');
  return {
    fault,
    site,
    adapter: a.adapter,
    detected:
      !a.differences.includes(field) && b.differences.includes(field) && b.actual !== a.actual,
  };
}

export const range = (col: number) => ({ top: 0, bottom: 0, left: col, right: col });
export const generation = 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa';
export const replacement = 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb';

/** A retained callback can run after cancellation. No clock advances unless a case requests it. */
export class Clock {
  readonly pending = new Map<number, () => void>();
  readonly delays: number[] = [];
  peak = 0;
  clears = 0;
  constructor(
    readonly leak = false,
    readonly reuse = false
  ) {}
  setTimeout(run: () => void, ms: number) {
    if (this.delays.length >= 24) throw new Error('timer-limit');
    this.delays.push(ms);
    const id = this.reuse && !this.pending.has(1) ? 1 : this.delays.length;
    this.pending.set(id, run);
    this.peak = Math.max(this.peak, this.pending.size);
    return id;
  }
  clearTimeout(id: unknown) {
    if (typeof id === 'number' && !this.leak && this.pending.delete(id)) this.clears++;
  }
  callback() {
    const run = this.pending.values().next().value;
    if (!run) throw new Error('timer-missing');
    return run;
  }
  fire() {
    const run = this.callback();
    this.pending.delete(this.pending.keys().next().value!);
    run();
  }
}

/** The test chooses the exact point where the late host answer arrives. */
export function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}
