/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor end of a save reply (server task 2.4), against fixture bodies, a scripted region
// and the real save codec. No worker runs. Files are a few bytes. Each case names the condition
// that it holds. `save-stream-flow.test.ts` runs the same reader on real worker replies.
import { createHash } from 'node:crypto';
import { describe, expect, test } from 'bun:test';
import type { Extent, LedgerResult, RegionAccess } from '../../residency/storage-ledger';
import type { BodyRead, IncomingBody, Page } from '../../transport/incoming';
import { SAVE_HEADER_BYTES, encodeSaveHeader } from '../../workbook-wire/save';
import type { RefusedHeader, SavedHeader, SaveHeader } from '../../workbook-wire/save-types';
import { receiveSave } from '../save-stream';

const REVISION = 7;
const MAX = 64;
const SHEETS = 2;
const CHUNK = 4;

/** A region that records each write. Hooks script a failure, a wait or a revocation. */
class ScriptedRegion implements RegionAccess {
  readonly kind = 'save' as const;
  readonly capacity: number;
  revoked = false;
  readonly writes: Uint8Array[] = [];
  syncs = 0;
  gate: Promise<void> | null = null;
  onAppend: ((n: number) => LedgerResult<Extent> | null) | null = null;
  syncResult: LedgerResult<void> = { ok: true, value: undefined };
  #size = 0;

  constructor(capacity = MAX) {
    this.capacity = capacity;
  }
  get size(): number {
    return this.revoked ? 0 : this.#size;
  }
  set size(n: number) {
    this.#size = n;
  }
  async append(bytes: Uint8Array): Promise<LedgerResult<Extent>> {
    if (this.gate !== null) await this.gate;
    const scripted = this.onAppend?.(this.writes.length) ?? null;
    if (scripted !== null) return scripted;
    if (this.revoked) return { ok: false, reason: 'stale-lease' };
    const offset = this.#size;
    this.writes.push(bytes.slice());
    this.#size += bytes.length;
    return { ok: true, value: { offset, length: bytes.length } };
  }
  async read(): Promise<LedgerResult<Uint8Array>> {
    return { ok: false, reason: 'invalid-argument' };
  }
  async sync(): Promise<LedgerResult<void>> {
    this.syncs++;
    return this.syncResult;
  }
  stored(): Buffer {
    return Buffer.concat(this.writes);
  }
}

/** A fixture body over fixed pages. A released page throws on a later read of its bytes. */
function fixtureBody(
  pages: readonly Uint8Array[],
  end: 'end' | 'aborted' = 'end',
  declared?: number,
  onNext?: (read: number) => void
) {
  const state = { released: 0, lent: 0, discards: 0, reads: 0 };
  let at = 0;
  const body: IncomingBody = {
    channel: 'job',
    metadata: new Uint8Array(0),
    declaredMaxBytes: declared ?? SAVE_HEADER_BYTES + MAX,
    next: async (): Promise<BodyRead> => {
      state.reads++;
      onNext?.(state.reads);
      if (at < pages.length) {
        let data: Uint8Array | null = pages[at++];
        const length = data.length;
        state.lent++;
        const page: Page = {
          get bytes() {
            if (data === null) throw new RangeError('released');
            return data;
          },
          length,
          release() {
            if (data === null) return false;
            data = null;
            state.released++;
            return true;
          },
        };
        return { kind: 'page', page };
      }
      return end === 'end' ? { kind: 'end' } : { kind: 'aborted', reason: 'cancelled' };
    },
    discard: () => {
      state.discards++;
    },
  };
  return { body, state };
}

const FILE = Uint8Array.from({ length: 19 }, (_, i) => (i * 37 + 11) & 0xff);
const digest = (b: Uint8Array) => createHash('sha256').update(b).digest('hex');

function saved(file: Uint8Array = FILE, over: Partial<SavedHeader> = {}): SavedHeader {
  return {
    ok: true,
    revision: REVISION,
    caches: 'current',
    incomplete: true,
    written: 3,
    unresolved: 2,
    listed: [{ sheet: 1, row: 4, col: 2, reason: 'no-clock' }],
    uncached: 1,
    bytes: file.length,
    sha256: digest(file),
    ...over,
  };
}

function refused(over: Partial<RefusedHeader> = {}): RefusedHeader {
  return {
    ok: false,
    revision: REVISION,
    failure: 'calculation-required',
    offers: ['calculate-and-save', 'stale-save'],
    ...over,
  };
}

/** A valid frame with bytes changed at `at`: the codec must refuse it. */
function tampered(h: SaveHeader, at: number, bytes: readonly number[]): Uint8Array {
  const out = frame(h);
  out.set(bytes, at);
  return out;
}

function frame(h: SaveHeader): Uint8Array {
  const bytes = encodeSaveHeader(h);
  if (bytes === null) throw new Error('header');
  expect(bytes.length).toBe(SAVE_HEADER_BYTES);
  return bytes;
}

/** Splits bytes at the given offsets into pages. */
function split(bytes: Uint8Array, cuts: readonly number[]): Uint8Array[] {
  const out: Uint8Array[] = [];
  let from = 0;
  for (const cut of [...cuts, bytes.length]) {
    out.push(bytes.slice(from, cut));
    from = cut;
  }
  return out;
}

const join = (...parts: Uint8Array[]) => new Uint8Array(Buffer.concat(parts));

function run(
  pages: readonly Uint8Array[],
  options: {
    region?: ScriptedRegion;
    end?: 'end' | 'aborted';
    declared?: number;
    revision?: number;
    max?: number;
    sheets?: number;
    chunk?: number;
    active?: () => boolean;
    onNext?: (read: number) => void;
  } = {}
) {
  const region = options.region ?? new ScriptedRegion();
  const { body, state } = fixtureBody(pages, options.end, options.declared, options.onNext);
  const done = receiveSave(
    body,
    region,
    options.revision ?? REVISION,
    options.max ?? MAX,
    options.sheets ?? SHEETS,
    options.chunk ?? CHUNK,
    options.active ?? (() => true)
  );
  return { region, state, done };
}

/** Every lent page was released, and the body was discarded only when it did not end. */
function settled(state: { released: number; lent: number; discards: number }, discarded: boolean) {
  expect(state.released).toBe(state.lent);
  expect(state.discards).toBe(discarded ? 1 : 0);
}

describe('receiveSave', () => {
  test('a header and its file in one page: stores only the file, in bounded writes, then syncs', async () => {
    const h = saved();
    const { region, state, done } = run([join(frame(h), FILE)]);
    expect(await done).toEqual(h);
    expect(new Uint8Array(region.stored())).toEqual(FILE);
    expect(region.writes.every((w) => w.length <= CHUNK)).toBe(true);
    expect(region.syncs).toBe(1);
    settled(state, false);
  });

  test('a header split across pages, and a last header page that also holds file bytes', async () => {
    const h = saved();
    const all = join(frame(h), FILE);
    const pages = split(all, [
      1,
      100,
      SAVE_HEADER_BYTES - 1,
      SAVE_HEADER_BYTES + 5,
      SAVE_HEADER_BYTES + 6,
    ]);
    const { region, state, done } = run(pages, { chunk: 3 });
    expect(await done).toEqual(h);
    expect(new Uint8Array(region.stored())).toEqual(FILE);
    expect(region.writes.every((w) => w.length <= 3)).toBe(true);
    settled(state, false);
  });

  test('a refusal with no file is returned as it is, and nothing is written or synced', async () => {
    for (const h of [refused(), refused({ failure: 'busy', offers: [] })]) {
      const { region, state, done } = run(split(frame(h), [10]));
      expect(await done).toEqual(h);
      expect(region.writes.length).toBe(0);
      expect(region.syncs).toBe(0);
      settled(state, false);
    }
  });

  test('a refusal is broken when the access is no longer empty or is revoked at the end', async () => {
    for (const change of ['size', 'revoked'] as const) {
      const region = new ScriptedRegion();
      const onNext = (read: number) => {
        if (read !== 2) return;
        if (change === 'size') region.size = 1;
        else region.revoked = true;
      };
      const { state, done } = run([frame(refused())], { region, onNext });
      expect(await done).toBeNull();
      settled(state, false);
    }
  });

  test('a refusal followed by any byte is broken', async () => {
    const { region, state, done } = run([frame(refused()), new Uint8Array(1)]);
    expect(await done).toBeNull();
    expect(region.writes.length).toBe(0);
    settled(state, true);
  });

  test('a body that ends inside the header, or a header that does not decode, is broken', async () => {
    const short = run([frame(saved()).subarray(0, SAVE_HEADER_BYTES - 1)]);
    expect(await short.done).toBeNull();
    settled(short.state, false);
    const garbage = run([new Uint8Array(SAVE_HEADER_BYTES).fill(0xff)]);
    expect(await garbage.done).toBeNull();
    settled(garbage.state, true);
  });

  test('a file shorter or longer than its claim is broken; a longer one stops before it is written', async () => {
    const shorter = run([frame(saved()), FILE.subarray(0, FILE.length - 1)]);
    expect(await shorter.done).toBeNull();
    expect(shorter.region.syncs).toBe(0);
    const longer = run([frame(saved()), FILE, new Uint8Array(1)]);
    expect(await longer.done).toBeNull();
    expect(longer.region.size).toBe(FILE.length);
    expect(longer.region.syncs).toBe(0);
    settled(longer.state, true);
  });

  test('a digest that does not match the stored bytes is broken, before the sync', async () => {
    const other = FILE.slice();
    other[0] ^= 1;
    const { region, state, done } = run([frame(saved(FILE, { sha256: digest(other) })), FILE]);
    expect(await done).toBeNull();
    expect(region.syncs).toBe(0);
    settled(state, false);
  });

  test('revision: a success and most refusals state the command revision', async () => {
    const wrong = run([frame(saved(FILE, { revision: REVISION + 1 })), FILE]);
    expect(await wrong.done).toBeNull();
    expect(wrong.region.writes.length).toBe(0);
    // The worker states its own committed revision for these three refusals.
    for (const failure of ['stale-revision', 'lease-lost', 'busy'] as const) {
      const h = refused({ failure, revision: REVISION + 3, offers: [] });
      expect(await run([frame(h)]).done).toEqual(h);
    }
    // Every other refusal comes after the revision check: it states the command revision.
    for (const failure of ['too-large', 'save-failed', 'unattended-stale'] as const) {
      const h = refused({ failure, revision: REVISION + 1, offers: [] });
      expect(await run([frame(h)]).done).toBeNull();
    }
    const other = refused({ revision: REVISION - 1 });
    expect(await run([frame(other)]).done).toBeNull();
    // Revision 0 is outside the codec range.
    expect(
      await run([tampered(refused({ failure: 'busy', offers: [] }), 8, [0, 0, 0, 0])]).done
    ).toBeNull();
  });

  test('output size: a claim past the bound or past the declared body is refused before a write', async () => {
    const big = new Uint8Array(MAX + 1);
    const past = run([frame(saved(big)), big], { declared: SAVE_HEADER_BYTES + MAX });
    expect(await past.done).toBeNull();
    expect(past.region.writes.length).toBe(0);
    const undeclared = run([frame(saved()), FILE], {
      declared: SAVE_HEADER_BYTES + FILE.length - 1,
    });
    expect(await undeclared.done).toBeNull();
    expect(undeclared.region.writes.length).toBe(0);
    // A file of zero bytes is outside the codec range: the length field is a U53 at byte 48.
    const empty = run([tampered(saved(), 48, [0, 0, 0, 0, 0, 0, 0, 0])]);
    expect(await empty.done).toBeNull();
    expect(empty.region.writes.length).toBe(0);
  });

  test('the declared body includes the fixed header: above header plus bound is refused unread', async () => {
    const { state, done } = run([join(frame(saved()), FILE)], {
      declared: SAVE_HEADER_BYTES + MAX + 1,
    });
    expect(await done).toBeNull();
    expect(state.reads).toBe(0);
    settled(state, true);
    const small = run([frame(refused())], { declared: SAVE_HEADER_BYTES - 1 });
    expect(await small.done).toBeNull();
    expect(small.state.reads).toBe(0);
  });

  test('listed positions must lie in the session summary', async () => {
    for (const sheet of [SHEETS, 65_534]) {
      const h = saved(FILE, { listed: [{ sheet, row: 0, col: 0, reason: 'no-clock' }] });
      const { region, done } = run([frame(h), FILE]);
      expect(await done).toBeNull();
      expect(region.writes.length).toBe(0);
    }
    const edge = saved(FILE, {
      listed: [{ sheet: SHEETS - 1, row: 1_048_575, col: 16_383, reason: 'unknown-input' }],
    });
    expect(await run([frame(edge), FILE]).done).toEqual(edge);
    // The same header with one sheet more in the session summary.
    const wide = saved(FILE, { listed: [{ sheet: SHEETS, row: 0, col: 0, reason: 'no-clock' }] });
    expect(await run([frame(wide), FILE], { sheets: SHEETS + 1 }).done).toEqual(wide);
  });

  test('each shape of the codec reads; a header outside the codec rules is refused unwritten', async () => {
    const shapes: SavedHeader[] = [
      saved(FILE, {
        caches: 'none',
        incomplete: null,
        written: 0,
        unresolved: null,
        listed: [],
        uncached: 0,
      }),
      saved(FILE, { caches: 'kept', incomplete: true, unresolved: null, listed: [] }),
      saved(FILE, { caches: 'current', incomplete: false, unresolved: 0, listed: [] }),
    ];
    for (const h of shapes) {
      const { region, done } = run([frame(h), FILE]);
      expect(await done).toEqual(h);
      expect(new Uint8Array(region.stored())).toEqual(FILE);
    }
    const h = saved();
    const cases: [number, number[]][] = [
      [0, [0]], // magic
      [4, [2]], // version
      [5, [3]], // tag
      [6, [1]], // reserved
      [16, [9]], // cache code
      [17, [3]], // incomplete flag
      [100, [1]], // reserved tail of the fixed part
      [128 + 12, [0]], // reason of the listed position
      [128 + 16, [1]], // an unused position slot
    ];
    for (const [at, bytes] of cases) {
      const { region, state, done } = run([tampered(h, at, bytes), FILE]);
      expect(await done).toBeNull();
      expect(region.writes.length).toBe(0);
      settled(state, true);
    }
  });

  test('an aborted body is broken, and its pages are released', async () => {
    const { state, done } = run([frame(saved()), FILE.subarray(0, 5)], { end: 'aborted' });
    expect(await done).toBeNull();
    settled(state, true);
  });

  test('inactive during a write: no further write, the page is released, the body discarded', async () => {
    let live = true;
    const region = new ScriptedRegion();
    let open!: () => void;
    region.gate = new Promise((resolve) => {
      open = resolve;
    });
    const { state, done } = run([frame(saved()), FILE], { region, active: () => live });
    await new Promise<void>((resolve) => setImmediate(resolve));
    live = false;
    open();
    expect(await done).toBeNull();
    expect(region.writes.length).toBe(1);
    expect(region.syncs).toBe(0);
    settled(state, true);
  });

  test('inactive from the start, or after the sync, is broken', async () => {
    const before = run([frame(saved()), FILE], { active: () => false });
    expect(await before.done).toBeNull();
    expect(before.state.reads).toBe(0);
    settled(before.state, true);
    const region = new ScriptedRegion();
    let live = true;
    const original = region.sync.bind(region);
    region.sync = async () => {
      const r = await original();
      live = false;
      return r;
    };
    expect(await run([frame(saved()), FILE], { region, active: () => live }).done).toBeNull();
  });

  test('a failed, misplaced, short or revoked write, a failed sync, or a throw is broken', async () => {
    const scripts: ((r: ScriptedRegion) => void)[] = [
      (r) => {
        r.onAppend = (n) => (n === 1 ? { ok: false, reason: 'region-full' } : null);
      },
      (r) => {
        r.onAppend = (n) => (n === 1 ? { ok: true, value: { offset: 99, length: CHUNK } } : null);
      },
      (r) => {
        r.onAppend = (n) => (n === 0 ? { ok: true, value: { offset: 0, length: 1 } } : null);
      },
      (r) => {
        // The bytes land, but the extent names another place.
        r.onAppend = (n) => {
          if (n !== 1) return null;
          r.writes.push(new Uint8Array(CHUNK));
          r.size = r.writes.length * CHUNK;
          return { ok: true, value: { offset: CHUNK + 1, length: CHUNK } };
        };
      },
      (r) => {
        r.onAppend = (n) => {
          if (n === 1) r.revoked = true;
          return null;
        };
      },
      (r) => {
        r.syncResult = { ok: false, reason: 'store-failed' };
      },
      (r) => {
        r.onAppend = () => {
          throw new Error('store');
        };
      },
    ];
    for (const script of scripts) {
      const region = new ScriptedRegion();
      script(region);
      const { state, done } = run([frame(saved()), FILE], { region });
      expect(await done).toBeNull();
      expect(state.released).toBe(state.lent);
    }
  });

  test('a used, revoked or too small access, or a bad argument, is refused before a read', async () => {
    const used = new ScriptedRegion();
    used.size = 1;
    const revoked = new ScriptedRegion();
    revoked.revoked = true;
    const cases = [
      { region: used },
      { region: revoked },
      { region: new ScriptedRegion(MAX - 1) },
      { revision: 0 },
      { max: 0 },
      { max: Number.MAX_SAFE_INTEGER },
      { sheets: 0 },
      { sheets: 1.5 },
      { chunk: 0 },
    ];
    for (const options of cases) {
      const { state, done } = run([frame(saved()), FILE], options);
      expect(await done).toBeNull();
      expect(state.reads).toBe(0);
      settled(state, true);
    }
  });
});
