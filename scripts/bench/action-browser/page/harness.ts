// The page side of the browser cache calibration (`../run.ts`). It runs in an isolated headless
// browser on synthetic texts only (`../texts.ts`), and the runner drives it through
// `window.__calibration`.
//
// The cache under calibration is `AdvanceCache` (`packages/core/src/layout/text/advance-cache.ts`),
// the bounded two-generation cache that the HarfBuzz measurer keeps for measured advances. Its
// payloads come from the real measurer (`createHarfBuzzMeasurer`) over packaged open faces. The
// measurer offers no switch that bypasses its own cache, so the calibrated instance is a second
// `AdvanceCache` that the page owns, with the measurer's limit, its key form, and copies of its
// payloads. Each read calls the measurer in both modes, in the same order, so the measurer's own
// bounded cache holds the same entries in both modes, and only admission to the calibrated
// instance differs between an enabled and a bypassed session.
//
// `measurerCheck` exercises the measurer's own cache instance: cold reads on a new measurer,
// reused reads on the same measurer (a hit returns the same array), the reverse order on a second
// measurer, and a read after enough other texts to evict the first. The runner compares each answer
// with the advances that it reads from the font tables itself.

import { AdvanceCache } from '../../../../packages/core/src/layout/text/advance-cache.ts';
import {
  createHarfBuzzMeasurer,
  initializeHarfBuzz,
  type FontSource,
} from '../../../../packages/core/src/layout/text/harfbuzz-measurer.ts';
import type {
  ResolvedFace,
  TextMeasurer,
} from '../../../../packages/core/src/layout/text/measurer.ts';
import { syntheticText } from '../texts.ts';

/** How a session treats the calibrated cache: it admits each miss, or it admits nothing. */
type Mode = 'enabled' | 'bypassed';

/** The face families that the page loads, served by the runner (`FONT_ROUTE`). */
const FAMILIES = [
  { family: 'Liberation Sans', file: 'LiberationSans-Regular.ttf' },
  { family: 'Liberation Mono', file: 'LiberationMono-Regular.ttf' },
] as const;

/** The route of the font files, served by the runner from the packaged open faces. */
const FONT_ROUTE = '/__calibration-fonts/';

/** One holder of a calibrated cache. Two readers that share it count it once. */
interface Owner {
  readonly cache: AdvanceCache<Float64Array> | null;
  refs: number;
  /** New keys admitted: the input of the charge method's generation model. */
  inserted: number;
  /** Whether a hit came after the first full generation, where the model is not exact. */
  hitAfterRotation: boolean;
}

/** What the charge method reads of one live owner. */
export interface OwnerState {
  readonly size: number;
  readonly inserted: number;
  readonly refs: number;
  readonly hitAfterRotation: boolean;
}

/** The counts of one read step. */
export interface ReadStats {
  reads: number;
  hits: number;
  misses: number;
  admitted: number;
  bypassed: number;
  producerCalls: number;
  /** Hits whose payload differs from the measurer's answer for the same text. */
  mismatches: number;
}

/** What the page holds now: the input of the charge method in the runner. */
export interface PageState {
  /** Each live owner with a cache, once, however many readers share it. */
  readonly owners: readonly OwnerState[];
  readonly injectedBytes: number;
  readonly pinnedListeners: number;
  readonly totals: ReadStats;
}

/** The answers of `measurerCheck`: advances as plain numbers, and the identity checks. */
export interface MeasurerCheck {
  readonly family: string;
  readonly texts: readonly string[];
  readonly coldAscending: readonly (readonly number[])[];
  readonly reusedAscending: readonly (readonly number[])[];
  /** Whether each reused read returned the array of the cold read: a hit. */
  readonly reusedIdentical: readonly boolean[];
  readonly coldDescending: readonly (readonly number[])[];
  /** Whether the first text kept its array after fewer insertions than half the limit. */
  readonly keptAfterFew: boolean;
  /** Whether the first text got a new array after twice half the limit of other texts. */
  readonly replacedAfterMany: boolean;
  readonly afterEviction: readonly number[];
  readonly limit: number;
}

let sources: FontSource[] = [];
let limit = 0;
let producer: TextMeasurer | null = null;
let face: ResolvedFace | null = null;
const owners = new Map<string, Owner>();
/** Retained buffers of the uncharged-buffer fault. Never released in the session. */
const injected: Uint8Array[] = [];
/** Listeners of the pinned-listener fault. Never removed in the session. */
const pinned: (() => void)[] = [];
let watched: WeakRef<Float64Array> | null = null;
const totals: ReadStats = {
  reads: 0,
  hits: 0,
  misses: 0,
  admitted: 0,
  bypassed: 0,
  producerCalls: 0,
  mismatches: 0,
};

function need<T>(value: T | null, what: string): T {
  if (value === null) throw new Error(`calibration page: ${what} before init`);
  return value;
}

/**
 * The key of the calibrated cache: the measurer's key form (`harfbuzz-measurer.ts`, `advances`)
 * with a `c` before it. The engine stores equal string keys once, so a key equal to the measurer's
 * own key would share its storage until the measurer drops it, and the calibrated cache would hold
 * it alone only from then on. A distinct key belongs to the calibrated cache from its admission.
 */
const calibratedKey = (faceId: string, text: string): string => `c${faceId}\u0000${text}`;

const equal = (a: Float64Array, b: Float64Array): boolean =>
  a.length === b.length && a.every((x, i) => x === b[i]);

const plain = (a: Float64Array): number[] => Array.from(a);

async function init(config: { readonly limit: number }): Promise<{ faceId: string }> {
  if (!Number.isInteger(config.limit) || config.limit < 2 || config.limit > 1_000_000)
    throw new Error('calibration page: bad limit');
  limit = config.limit;
  await initializeHarfBuzz();
  sources = await Promise.all(
    FAMILIES.map(async ({ family, file }) => {
      const response = await fetch(`${FONT_ROUTE}${file}`);
      if (!response.ok) throw new Error(`calibration page: font ${file} did not load`);
      const bytes = new Uint8Array(await response.arrayBuffer());
      return { family, bold: false, italic: false, bytes, origin: 'substitute' };
    })
  );
  producer = createHarfBuzzMeasurer(sources);
  face = producer.resolve({ family: 'Liberation Sans', bold: false, italic: false });
  if (face.substituted) throw new Error('calibration page: Liberation Sans did not resolve');
  return { faceId: face.id };
}

/**
 * Warms both modes the same way: the producer measures `count` texts, and a temporary enabled
 * owner reads them twice, so the code of the cache path is compiled in a bypassed session too.
 * The temporary owner is released before the baseline, and its reads stay out of the totals.
 */
function warm(seed: number, count: number, length: number): void {
  open('warm', 'enabled');
  readOwner(owners.get('warm')!, seed, 0, count, length, 2);
  release('warm');
}

function open(id: string, mode: Mode): void {
  if (owners.has(id)) throw new Error(`calibration page: owner ${id} is open`);
  owners.set(id, {
    cache: mode === 'enabled' ? new AdvanceCache(limit) : null,
    refs: 1,
    inserted: 0,
    hitAfterRotation: false,
  });
}

function share(id: string): void {
  const owner = owners.get(id);
  if (!owner) throw new Error(`calibration page: no owner ${id}`);
  owner.refs += 1;
}

/** Releases one reference. The last release drops the owner and its cache. */
function release(id: string): void {
  const owner = owners.get(id);
  if (!owner) throw new Error(`calibration page: no owner ${id}`);
  owner.refs -= 1;
  if (owner.refs === 0) owners.delete(id);
}

/** Reads `count` texts from `start`, `passes` times, through the owner's cache. */
function read(
  id: string,
  seed: number,
  start: number,
  count: number,
  length: number,
  passes: number
): ReadStats {
  const owner = owners.get(id);
  if (!owner) throw new Error(`calibration page: no owner ${id}`);
  const stats = readOwner(owner, seed, start, count, length, passes);
  for (const k of Object.keys(stats) as (keyof ReadStats)[]) totals[k] += stats[k];
  return stats;
}

/** The read path of `read`, without the totals. */
function readOwner(
  owner: Owner,
  seed: number,
  start: number,
  count: number,
  length: number,
  passes: number
): ReadStats {
  const m = need(producer, 'read');
  const f = need(face, 'read');
  const stats: ReadStats = {
    reads: 0,
    hits: 0,
    misses: 0,
    admitted: 0,
    bypassed: 0,
    producerCalls: 0,
    mismatches: 0,
  };
  for (let pass = 0; pass < passes; pass += 1)
    for (let i = start; i < start + count; i += 1) {
      const text = syntheticText(seed, i, length);
      const key = calibratedKey(f.id, text);
      const answer = m.advances(f, text, { kerning: false });
      stats.producerCalls += 1;
      stats.reads += 1;
      if (!owner.cache) {
        stats.bypassed += 1;
        continue;
      }
      const hit = owner.cache.get(key);
      if (hit) {
        stats.hits += 1;
        if (owner.inserted > Math.floor(limit / 2)) owner.hitAfterRotation = true;
        if (!equal(hit, answer)) stats.mismatches += 1;
        continue;
      }
      stats.misses += 1;
      owner.cache.set(key, Float64Array.from(answer));
      owner.inserted += 1;
      stats.admitted += 1;
    }
  return stats;
}

function state(): PageState {
  return {
    owners: [...owners.values()]
      .filter((o) => o.cache !== null)
      .map((o) => ({
        size: o.cache!.size,
        inserted: o.inserted,
        refs: o.refs,
        hitAfterRotation: o.hitAfterRotation,
      })),
    injectedBytes: injected.reduce((n, b) => n + b.byteLength, 0),
    pinnedListeners: pinned.length,
    totals: { ...totals },
  };
}

/** Fault: a retained buffer that no charge accounts for. Each page is written, so it is held. */
function injectUncharged(bytes: number): void {
  if (!Number.isInteger(bytes) || bytes < 1 || bytes > 256 * 1024 * 1024)
    throw new Error('calibration page: bad buffer size');
  injected.push(new Uint8Array(bytes).fill(1));
}

/** Fault: a window listener that keeps the owner's cache after its last release. */
function pinListener(id: string): void {
  const owner = owners.get(id);
  if (!owner) throw new Error(`calibration page: no owner ${id}`);
  const cache = owner.cache;
  const listener = () => void cache?.size;
  window.addEventListener('message', listener);
  pinned.push(listener);
}

/** Holds a weak reference to the payload of one text in the owner's cache. */
function watchEntry(id: string, seed: number, index: number, length: number): boolean {
  const owner = owners.get(id);
  const f = need(face, 'watch');
  const payload = owner?.cache?.get(calibratedKey(f.id, syntheticText(seed, index, length)));
  watched = payload ? new WeakRef(payload) : null;
  return watched !== null;
}

/** Whether the watched payload is still alive. Call it in a later task than a collection. */
function entryAlive(): boolean | null {
  return watched ? watched.deref() !== undefined : null;
}

/**
 * One reopen: a new measurer and a new owner, `count` reads, then the last release. With `pin`,
 * a window listener keeps the owner's cache after the release (the reopen-listener fault).
 */
function reopenCycle(seed: number, count: number, length: number, pin: boolean): number {
  const measurer = createHarfBuzzMeasurer(sources);
  const f = measurer.resolve({ family: 'Liberation Sans', bold: false, italic: false });
  open('reopen', 'enabled');
  const owner = owners.get('reopen')!;
  for (let i = 0; i < count; i += 1) {
    const text = syntheticText(seed, i, length);
    owner.cache!.set(calibratedKey(f.id, text), Float64Array.from(measurer.advances(f, text)));
    owner.inserted += 1;
  }
  const size = owner.cache!.size;
  if (pin) pinListener('reopen');
  release('reopen');
  return size;
}

/** Exercises the measurer's own cache instance. See the header. */
function measurerCheck(spec: {
  readonly family: string;
  readonly seed: number;
  readonly count: number;
  readonly length: number;
}): MeasurerCheck {
  const { family, seed, count, length } = spec;
  const half = Math.max(1, Math.floor(limit / 2));
  if (count >= half) throw new Error('calibration page: the check needs fewer texts than half');
  const texts = Array.from({ length: count }, (_, i) => syntheticText(seed, i, length));
  const first = createHarfBuzzMeasurer(sources);
  const f1 = first.resolve({ family, bold: false, italic: false });
  if (f1.substituted) throw new Error(`calibration page: ${family} did not resolve`);
  const cold = texts.map((t) => first.advances(f1, t));
  const coldAscending = cold.map(plain);
  const reused = texts.map((t) => first.advances(f1, t));
  const reusedIdentical = reused.map((a, i) => a === cold[i]);
  const second = createHarfBuzzMeasurer(sources);
  const f2 = second.resolve({ family, bold: false, italic: false });
  const descending = [...texts].reverse().map((t) => plain(second.advances(f2, t)));
  // Other texts from another seed: `half - count - 1` keep the first text in a generation.
  const other = (n: number, from: number) => {
    for (let i = 0; i < n; i += 1) first.advances(f1, syntheticText(seed + 1, from + i, length));
  };
  other(half - count - 1, 0);
  const keptAfterFew = first.advances(f1, texts[0]!) === cold[0];
  // Two full generations of new texts drop every older entry that no read refreshed.
  other(2 * half, half);
  const again = first.advances(f1, texts[0]!);
  return {
    family,
    texts,
    coldAscending,
    reusedAscending: reused.map(plain),
    reusedIdentical,
    coldDescending: descending.reverse(),
    keptAfterFew,
    replacedAfterMany: again !== cold[0],
    afterEviction: plain(again),
    limit,
  };
}

const api = {
  init,
  warm,
  open,
  share,
  release,
  read,
  state,
  injectUncharged,
  pinListener,
  watchEntry,
  entryAlive,
  reopenCycle,
  measurerCheck,
};

export type CalibrationPage = typeof api;

(window as unknown as { __calibration: CalibrationPage }).__calibration = api;
