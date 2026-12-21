/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Copies at the journal boundary and the frame bound of each kind. A caller value, a `Buffer` and a
// region read can share memory with something that changes later. The journal state, the frame
// and the receipt must keep the bytes of the call. Synthetic bytes in memory only.
import { describe, expect, test } from 'bun:test';
import { createJournal, openJournal } from '../journal.ts';
import type { CommandRecord } from '../types.ts';
import {
  bytesOf,
  collect,
  command,
  commandsOf,
  digestOf,
  generation,
  journalOf,
  limits,
  MemoryJournalRegion,
  stream,
} from './doubles.ts';

const L = limits(512, { receiptLimit: 2 });
const BASE = Uint8Array.of(7, 4, 0, 9);

/** A region whose reads are `Buffer` views of its own bytes, as a zero-copy store gives. */
class ViewRegion extends MemoryJournalRegion {
  override async read(offset: number, length: number) {
    if (this.failReads || offset < 0 || offset + length > this.size) return null;
    return Buffer.from(this.bytes.buffer as ArrayBuffer, this.bytes.byteOffset + offset, length);
  }
}

/** A region that keeps the caller's bytes for one turn before it copies them. */
class DeferredRegion extends MemoryJournalRegion {
  beforeCopy: (() => void) | null = null;
  override async append(data: Uint8Array) {
    await Promise.resolve();
    const hook = this.beforeCopy;
    this.beforeCopy = null;
    hook?.();
    return super.append(data);
  }
}

async function made(region: MemoryJournalRegion, gen: Uint8Array = generation(37)) {
  const base = stream(BASE);
  const journal = journalOf(
    await createJournal(region, L, {
      generation: gen,
      writerToken: 1,
      base: { declaredBytes: BASE.byteLength, bytes: base.iterable },
    })
  );
  return journal;
}

describe('the generation is a copy', () => {
  test('a Buffer generation, the value given back and the stored frame stay apart', async () => {
    const region = new MemoryJournalRegion(4096);
    const original = Buffer.alloc(16, 33);
    const journal = await made(region, original);
    original[0] = 1;
    const exposed = journal.generation();
    exposed[1] = 0;
    expect([...journal.generation()]).toEqual(new Array(16).fill(33));
    const reopened = journalOf(await openJournal(region, L));
    expect([...reopened.generation()]).toEqual(new Array(16).fill(33));
  });

  test('a reopened generation is not a view of the region', async () => {
    const region = new ViewRegion(4096);
    await made(region);
    const reopened = journalOf(await openJournal(region, L));
    const exposed = reopened.generation();
    exposed.fill(0);
    expect([...reopened.generation()]).toEqual([...generation(37)]);
    // The open frame is unchanged, so the region still opens with the same generation.
    const again = journalOf(await openJournal(region, L));
    expect([...again.generation()]).toEqual([...generation(37)]);
  });

  test('receipts loaded from region views keep their digests after the region changes', async () => {
    const region = new ViewRegion(4096);
    const journal = await made(region);
    expect((await journal.commit(command(1, 2, 'A1 = 8'))).kind).toBe('durable');
    expect((await journal.checkpoint({ revision: 2, ...upload(Uint8Array.of(5)) })).kind).toBe(
      'durable'
    );
    expect((await journal.commit(command(2, 3, 'B2 = 4'))).kind).toBe('durable');
    const reopened = journalOf(await openJournal(region, L));
    // Rewrite every byte after the open frame (header and payload): a view would follow this.
    const keep = region.bytes.slice(0, region.size);
    region.bytes.fill(0xee, 48 + 24, region.size);
    expect(reopened.lookup(1, digestOf('A1 = 8'))).toEqual({ kind: 'duplicate', revision: 2 });
    expect(reopened.lookup(2, digestOf('B2 = 4'))).toEqual({ kind: 'duplicate', revision: 3 });
    region.bytes.set(keep);
  });
});

describe('a commit takes the record at the call', () => {
  test('a digest changed while the commit waits changes neither the frame nor the receipt', async () => {
    for (const kind of ['array', 'buffer'] as const) {
      const region = new MemoryJournalRegion(4096);
      const journal = await made(region);
      const c = command(1, 2);
      const digest = c.contentDigest.slice();
      if (kind === 'buffer') c.contentDigest = Buffer.from(digest);
      const pending = journal.commit(c);
      c.contentDigest.fill(0);
      expect(await pending).toEqual({ kind: 'durable', revision: 2, sequence: 4 });
      const reopened = journalOf(await openJournal(region, L));
      for (const j of [journal, reopened]) {
        expect(j.lookup(1, digest)).toEqual({ kind: 'duplicate', revision: 2 });
        expect(j.lookup(1, new Uint8Array(32))).toEqual({ kind: 'conflict' });
      }
    }
  });

  test('fields changed while the commit waits do not reach the state or the answer', async () => {
    const region = new MemoryJournalRegion(4096);
    const journal = await made(region);
    const c: { -readonly [K in keyof CommandRecord]: CommandRecord[K] } = command(1, 2, 'A1 = 8');
    const pending = journal.commit(c);
    c.requestId = 9;
    c.revision = 7;
    c.payload = new TextEncoder().encode('other');
    expect(await pending).toEqual({ kind: 'durable', revision: 2, sequence: 4 });
    expect(journal.state.revision).toBe(2);
    expect(journal.lookup(1, digestOf('A1 = 8'))).toEqual({ kind: 'duplicate', revision: 2 });
    expect(journal.lookup(9, digestOf('A1 = 8'))).toEqual({ kind: 'new' });
    const reopened = journalOf(await openJournal(region, L));
    expect(commandsOf(await collect(reopened))).toEqual([
      { requestId: 1, revision: 2, text: 'A1 = 8' },
    ]);
    expect(reopened.state.revision).toBe(2);
    // The next command follows revision 2, in this journal and after reopen.
    expect((await journal.commit(command(2, 3))).kind).toBe('durable');
  });
});

describe('a checkpoint body is copied before it is hashed', () => {
  test('a Buffer piece that changes while the store holds it keeps the digest valid', async () => {
    const region = new DeferredRegion(4096);
    const journal = await made(region);
    const piece = Buffer.from(bytesOf(300, 5));
    const body = piece.slice();
    let mutated = false;
    const bytes: AsyncIterable<Uint8Array> = {
      async *[Symbol.asyncIterator]() {
        // The begin frame is already stored. Change the piece while the store holds its bytes.
        region.beforeCopy = () => {
          piece.fill(0);
          mutated = true;
        };
        yield piece;
      },
    };
    expect(
      (await journal.checkpoint({ revision: 1, declaredBytes: body.byteLength, bytes })).kind
    ).toBe('durable');
    expect(mutated).toBe(true);
    const reopened = await openJournal(region, L);
    expect(reopened.ok).toBe(true);
    if (reopened.ok) expect(reopened.journal.state.pending?.bodyBytes).toBe(300);
  });

  test('the declared length is read once', async () => {
    const region = new MemoryJournalRegion(4096);
    const journal = await made(region);
    let reads = 0;
    const image = {
      revision: 1,
      get declaredBytes() {
        reads++;
        return reads === 1 ? 2 : 4000;
      },
      bytes: stream(Uint8Array.of(1, 2)).iterable,
    };
    expect((await journal.checkpoint(image)).kind).toBe('durable');
    expect(reads).toBe(1);
    expect(journal.state.pending?.bodyBytes).toBe(2);
  });
});

describe('each frame kind has its own bound at reopen', () => {
  test('a command over the payload cap is refused, even when a full checkpoint end is larger', async () => {
    const region = new MemoryJournalRegion(8192);
    const journal = await made(region);
    expect((await journal.commit(command(1, 2, 'over-8-bytes'))).kind).toBe('durable');
    const size = region.size;
    const smaller = limits(512, { maxPayloadBytes: 8, receiptLimit: 2 });
    expect(await openJournal(region, smaller)).toEqual({ ok: false, reason: 'corrupt' });
    expect(region.size).toBe(size);
    // At the cap, the same journal reopens.
    const exact = new MemoryJournalRegion(8192);
    const other = await made(exact);
    expect((await other.commit(command(1, 2, '8-bytes!'))).kind).toBe('durable');
    expect((await openJournal(exact, smaller)).ok).toBe(true);
  });

  test('a checkpoint end with more receipts than the limit is refused', async () => {
    const wide = limits(512, { receiptLimit: 3 });
    const region = new MemoryJournalRegion(8192);
    const journal = journalOf(
      await createJournal(region, wide, {
        generation: generation(3),
        writerToken: 1,
        base: { declaredBytes: BASE.byteLength, bytes: stream(BASE).iterable },
      })
    );
    for (const id of [1, 2, 3]) {
      expect((await journal.commit(command(id, id + 1))).kind).toBe('durable');
    }
    expect((await journal.checkpoint({ revision: 4, ...upload(Uint8Array.of(1)) })).kind).toBe(
      'durable'
    );
    expect(await openJournal(region, L)).toEqual({ ok: false, reason: 'corrupt' });
    expect((await openJournal(region, wide)).ok).toBe(true);
  });
});

function upload(bytes: Uint8Array) {
  return { declaredBytes: bytes.byteLength, bytes: stream(bytes).iterable };
}
