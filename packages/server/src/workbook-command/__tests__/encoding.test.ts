/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { Buffer } from 'node:buffer';
import { describe, expect, test } from 'bun:test';
import { decodeCommand } from '../decode';
import { contentDigest, hexDigest, isContentDigest, webCryptoDigest } from '../digest';
import { encodeCommand, recordOverheadBytes } from '../encode';
import { commandLimits } from '../limits';
import { decodeRecord, decodeSnapshot, encodeRecord, encodeSnapshot } from '../record';
import type { ContentDigest, EditReceipt, LogicalRevision, RequestId } from '../types';
import {
  bytes,
  digestOf,
  edit,
  envelope,
  history,
  nodeDigest,
  number,
  oneCell,
  setValue,
  text,
} from './support';

const B2 = [setValue('B2', number(41))];

function receipt(
  env: ReturnType<typeof envelope>,
  digest: ContentDigest,
  changed = true
): EditReceipt {
  return {
    requestId: env.requestId,
    kind: env.command.kind,
    baseRevision: env.command.baseRevision,
    revision: (env.command.baseRevision + (changed ? 1 : 0)) as LogicalRevision,
    outcome: changed ? 'accepted' : 'no-op',
    contentDigest: digest,
  };
}

describe('canonical command bytes', () => {
  test('the exact text of an edit and of an undo', () => {
    expect(text(envelope(edit(7, 3, B2)).canonical)).toBe(
      '{"protocol":1,"kind":"edit","baseRevision":3,"ops":[{"op":"setCellValue","sheet":"Sheet1","ref":"B2","value":{"type":"number","value":41}}],"selectionBefore":null,"selectionAfter":null}'
    );
    expect(text(envelope(history('undo', 8, 4)).canonical)).toBe(
      '{"protocol":1,"kind":"undo","baseRevision":4}'
    );
  });

  test('key order, spacing and escapes of the input do not change the bytes', () => {
    const a = envelope(edit(1, 1, B2, { selectionAfter: oneCell(1, 1) }));
    const b = envelope(
      ' { "ops" : [ { "value" : { "value" : 4.1e1 , "type" : "number" } , "ref" : "\\u0042\\u0032" , "sheet" : "Sheet1" , "op" : "setCellValue" } ] ,' +
        ' "kind":"edit", "selectionAfter":{"range":[1,1,1,1],"focus":{"col":1,"row":1},"anchor":{"row":1,"col":1},"active":{"col":1,"row":1},"sheet":"Sheet1"},' +
        ' "baseRevision":1, "requestId":1, "generation":"a1b2c3d4e5f60718293a4b5c6d7e8f90", "protocol":1 } '
    );
    expect(text(b.canonical)).toBe(text(a.canonical));
  });

  test('the generation and the request id are not in the bytes', () => {
    const a = envelope(edit(1, 1, B2));
    const b = envelope({ ...edit(9, 1, B2), generation: 'other' });
    expect(text(a.canonical)).toBe(text(b.canonical));
  });

  test('the type, the base revision, the kind and the selections are in the bytes', () => {
    const base = text(envelope(edit(1, 1, B2)).canonical);
    const variants = [
      edit(1, 1, [setValue('B2', { type: 'string', value: '41' })]),
      edit(1, 2, B2),
      edit(1, 1, B2, { selectionBefore: oneCell(1, 1) }),
      edit(1, 1, B2, { selectionAfter: oneCell(1, 1) }),
      edit(1, 1, [setValue('B2', { type: 'formula', text: '41' })]),
    ];
    const seen = new Set([base]);
    for (const v of variants) seen.add(text(envelope(v).canonical));
    seen.add(text(envelope(history('undo', 1, 1)).canonical));
    seen.add(text(envelope(history('redo', 1, 1)).canonical));
    expect(seen.size).toBe(variants.length + 3);
  });

  test('encodeCommand is the envelope bytes and has no byte order mark or spaces', () => {
    const env = envelope(edit(1, 1, [setValue('A1', { type: 'string', value: '\uFEFF a' })]));
    expect(encodeCommand(env.command)).toEqual(env.canonical);
    expect(env.canonical[0]).toBe(0x7b);
    expect(text(env.canonical)).not.toContain('" ');
  });
});

describe('digest port', () => {
  test('the Web Crypto port equals SHA-256', async () => {
    const env = envelope(edit(1, 1, B2));
    const web = await contentDigest(env.canonical);
    const host = await contentDigest(env.canonical, nodeDigest);
    expect(web).toEqual(host);
    if (!web.ok) throw new Error('digest failed');
    expect(isContentDigest(web.digest)).toBe(true);
    // FIPS 180-4 test vector for "abc".
    expect(hexDigest(await webCryptoDigest(new Uint8Array([0x61, 0x62, 0x63])))).toBe(
      'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad' as ContentDigest
    );
  });

  test('the Web Crypto port reads the global object when it is called', async () => {
    const saved = Object.getOwnPropertyDescriptor(globalThis, 'crypto')!;
    Object.defineProperty(globalThis, 'crypto', { value: undefined, configurable: true });
    try {
      expect(await contentDigest(new Uint8Array([1]))).toEqual({
        ok: false,
        code: 'digest-failed',
        field: 'body',
      });
    } finally {
      Object.defineProperty(globalThis, 'crypto', saved);
    }
    expect((await contentDigest(new Uint8Array([1]))).ok).toBe(true);
  });

  test('a failing port is a typed refusal', async () => {
    const refused = { ok: false, code: 'digest-failed', field: 'body' } as const;
    const c = new Uint8Array([1, 2]);
    expect(await contentDigest(c, () => Promise.reject(new Error('x')))).toEqual(refused);
    expect(
      await contentDigest(c, () => {
        throw new Error('x');
      })
    ).toEqual(refused);
    expect(await contentDigest(c, async () => new Uint8Array(31))).toEqual(refused);
    expect(await contentDigest(c, async () => new Uint8Array(33))).toEqual(refused);
    expect(await contentDigest(c, async () => [1] as unknown as Uint8Array)).toEqual(refused);
    expect((await contentDigest(c, async () => new Uint8Array(32))) as unknown).toEqual({
      ok: true,
      digest: '0'.repeat(64),
    });
  });

  test('the port gets a copy of the bytes', async () => {
    const env = envelope(edit(1, 1, B2));
    const before = text(env.canonical);
    await contentDigest(env.canonical, async (b) => {
      b.fill(0);
      return new Uint8Array(32);
    });
    expect(text(env.canonical)).toBe(before);
    // A `Buffer` is a `Uint8Array` whose `slice` returns a view: the port still gets a copy.
    const view = Buffer.from(env.canonical);
    let seen: Uint8Array | null = null;
    await contentDigest(view, async (b) => {
      seen = b;
      b.fill(0);
      return new Uint8Array(32);
    });
    expect(text(view)).toBe(before);
    expect(Buffer.isBuffer(seen)).toBe(false);
  });

  test('isContentDigest', () => {
    expect(isContentDigest('a'.repeat(64))).toBe(true);
    expect(isContentDigest('A'.repeat(64))).toBe(false);
    expect(isContentDigest('g'.repeat(64))).toBe(false);
    expect(isContentDigest('a'.repeat(63))).toBe(false);
    expect(isContentDigest('a'.repeat(65))).toBe(false);
    expect(isContentDigest(1)).toBe(false);
  });
});

describe('records', () => {
  test('the exact record text, and a round trip', async () => {
    const env = envelope(edit(7, 3, B2));
    const digest = await digestOf(env);
    const r = receipt(env, digest);
    const out = encodeRecord(r, env);
    if (!out.ok) throw new Error('refused');
    expect(text(out.bytes)).toBe(
      `{"record":1,"receipt":{"requestId":7,"kind":"edit","baseRevision":3,"revision":4,"outcome":"accepted","contentDigest":"${digest}"},"command":${text(env.canonical)}}`
    );
    const back = await decodeRecord(out.bytes, nodeDigest);
    expect(back).toEqual({
      ok: true,
      record: { receipt: r, command: env.command, canonical: env.canonical },
    });
  });

  test('a no-op record keeps the revision', async () => {
    const env = envelope(edit(2, 5, B2));
    const r = receipt(env, await digestOf(env), false);
    const out = encodeRecord(r, env);
    if (!out.ok) throw new Error('refused');
    expect(text(out.bytes)).toContain('"baseRevision":5,"revision":5,"outcome":"no-op"');
    const back = await decodeRecord(out.bytes, nodeDigest);
    expect(back.ok && back.record.receipt.outcome).toBe('no-op');
  });

  test('records keep text, dates and selections exactly', async () => {
    const env = envelope(
      edit(
        1,
        1,
        [
          setValue('A1', { type: 'string', value: '\uFEFF\u0000x\u{1F600}' }),
          setValue('A2', { type: 'date', iso: '2024-03-01T00:00' }),
          setValue('A3', { type: 'boolean', value: true }),
          setValue('A4', { type: 'empty' }),
        ],
        {
          selectionBefore: oneCell(0, 0),
          selectionAfter: {
            ...oneCell(1, 0),
            range: [0, 0, 3, 0],
            ranges: [
              [0, 0, 3, 0],
              [5, 5, 6, 6],
            ],
            activeRange: 0,
          },
        }
      )
    );
    const out = encodeRecord(receipt(env, await digestOf(env)), env);
    if (!out.ok) throw new Error('refused');
    const back = await decodeRecord(out.bytes, nodeDigest);
    if (!back.ok) throw new Error(back.fault);
    expect(back.record.command).toEqual(env.command);
  });

  test('undo and redo records', async () => {
    for (const kind of ['undo', 'redo'] as const) {
      const env = envelope(history(kind, 4, 6));
      const out = encodeRecord(receipt(env, await digestOf(env)), env);
      if (!out.ok) throw new Error('refused');
      const back = await decodeRecord(out.bytes, nodeDigest);
      expect((back.ok && back.record.command) as unknown).toEqual({ kind, baseRevision: 6 });
    }
  });

  test('encodeRecord refuses a receipt that does not answer the envelope', async () => {
    const env = envelope(edit(7, 3, B2));
    const r = receipt(env, await digestOf(env));
    expect(() => encodeRecord({ ...r, requestId: 8 as RequestId }, env)).toThrow(RangeError);
    expect(() => encodeRecord({ ...r, kind: 'undo' }, env)).toThrow(RangeError);
    expect(() => encodeRecord({ ...r, baseRevision: 2 as LogicalRevision }, env)).toThrow(
      RangeError
    );
    expect(() => encodeRecord({ ...r, revision: 5 as LogicalRevision }, env)).toThrow(RangeError);
    expect(() => encodeRecord({ ...r, outcome: 'no-op' }, env)).toThrow(RangeError);
  });

  test('encodeRecord refuses a record past the limit', async () => {
    const env = envelope(edit(7, 3, B2));
    const r = receipt(env, await digestOf(env));
    const size = (encodeRecord(r, env) as { bytes: Uint8Array }).bytes.length;
    expect(
      encodeRecord(r, env, commandLimits({ maxRecordBytes: size, maxInputBytes: size })!).ok
    ).toBe(true);
    expect(
      encodeRecord(r, env, commandLimits({ maxRecordBytes: size - 1, maxInputBytes: size - 1 })!)
    ).toEqual({
      ok: false,
      code: 'too-large',
      field: 'body',
    });
    expect(recordOverheadBytes()).toBeGreaterThan(size - env.canonical.length);
  });

  test('a damaged or non-canonical record is a fault', async () => {
    const env = envelope(edit(7, 3, B2));
    const digest = await digestOf(env);
    const good = text((encodeRecord(receipt(env, digest), env) as { bytes: Uint8Array }).bytes);
    const decode = (t: string) => decodeRecord(bytes(t), nodeDigest);
    expect(await decode(good.replace('{"record":1,', '{"record":1, '))).toEqual({
      ok: false,
      fault: 'non-canonical',
    });
    expect(
      await decode(
        good.replace('"kind":"edit","baseRevision":3,"ops"', '"baseRevision":3,"kind":"edit","ops"')
      )
    ).toEqual({
      ok: false,
      fault: 'non-canonical',
    });
    expect(await decode(good.replace('"value":41', '"value":41.0'))).toEqual({
      ok: false,
      fault: 'non-canonical',
    });
    expect(await decode(good.replace('"value":41', '"value":42'))).toEqual({
      ok: false,
      fault: 'digest-mismatch',
    });
    expect(await decode(good.replace('"record":1', '"record":2'))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.replace('"revision":4', '"revision":5'))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.replace('"outcome":"accepted"', '"outcome":"no-op"'))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(
      await decode(
        good
          .replace('"baseRevision":3,"revision"', '"baseRevision":2,"revision"')
          .replace('"revision":4', '"revision":3')
      )
    ).toEqual({
      ok: false,
      fault: 'inconsistent',
    });
    expect(
      await decode(
        good.replace(
          '"kind":"edit","baseRevision":3,"revision"',
          '"kind":"undo","baseRevision":3,"revision"'
        )
      )
    ).toEqual({
      ok: false,
      fault: 'inconsistent',
    });
    expect(await decode(good.replace('"selectionBefore":null,', ''))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.replace('"protocol":1', '"protocol":2'))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.replace('"op":"setCellValue"', '"op":"setFullCalcOnLoad"'))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.replace(digest, digest.toUpperCase()))).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(await decode(good.slice(0, -1))).toEqual({ ok: false, fault: 'malformed' });
    expect(await decode(`\uFEFF${good}`)).toEqual({ ok: false, fault: 'malformed' });
    expect(await decodeRecord(bytes(good), () => Promise.reject(new Error('x')))).toEqual({
      ok: false,
      fault: 'digest-failed',
    });
    expect(
      await decodeRecord(
        bytes(good),
        nodeDigest,
        commandLimits({ maxRecordBytes: 100, maxInputBytes: 100 })!
      )
    ).toEqual({
      ok: false,
      fault: 'too-large',
    });
    expect(await decodeRecord('x' as unknown as Uint8Array)).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect((await decode(good)).ok).toBe(true);
  });

  test('a record of a command that the decoder refuses is a fault', async () => {
    const env = envelope(edit(7, 3, B2));
    const good = text(
      (encodeRecord(receipt(env, await digestOf(env)), env) as { bytes: Uint8Array }).bytes
    );
    for (const [from, to] of [
      ['"ref":"B2"', '"ref":"b2"'],
      ['"sheet":"Sheet1"', '"sheet":""'],
      ['"type":"number","value":41', '"type":"number","value":"41"'],
    ] as const)
      expect(await decodeRecord(bytes(good.replace(from, to)), nodeDigest)).toEqual({
        ok: false,
        fault: 'malformed',
      });
  });
});

describe('snapshots', () => {
  async function receipts(n: number, start = 1, base = 1): Promise<EditReceipt[]> {
    const out: EditReceipt[] = [];
    let revision = base;
    for (let id = start; id < start + n; id += 1) {
      const env = envelope(edit(id, revision, B2));
      const changed = id % 3 !== 0;
      out.push(receipt(env, await digestOf(env), changed));
      revision += changed ? 1 : 0;
    }
    return out;
  }

  test('round trip of the open snapshot and of a full one', async () => {
    const open = { revision: 1 as LogicalRevision, lastRequestId: 0, receipts: [] };
    expect(text(encodeSnapshot(open))).toBe(
      '{"snapshot":1,"revision":1,"lastRequestId":0,"receipts":[]}'
    );
    expect(decodeSnapshot(encodeSnapshot(open))).toEqual({ ok: true, snapshot: open });
    const list = await receipts(5, 11, 8);
    const snap = { revision: list[4]!.revision, lastRequestId: 15, receipts: list };
    expect(decodeSnapshot(encodeSnapshot(snap))).toEqual({ ok: true, snapshot: snap });
    const expired = { revision: 9 as LogicalRevision, lastRequestId: 40, receipts: [] };
    expect(decodeSnapshot(encodeSnapshot(expired))).toEqual({ ok: true, snapshot: expired });
  });

  test('a snapshot that does not chain is a fault', async () => {
    const list = await receipts(4, 1, 1);
    const good = { revision: list[3]!.revision, lastRequestId: 4, receipts: list };
    const t = (s: object) => decodeSnapshot(bytes(s));
    expect(t({ snapshot: 1, ...good, lastRequestId: 5 })).toEqual({ ok: false, fault: 'sequence' });
    expect(t({ snapshot: 1, ...good, lastRequestId: 3 })).toEqual({ ok: false, fault: 'sequence' });
    expect(t({ snapshot: 1, ...good, revision: good.revision + 1 })).toEqual({
      ok: false,
      fault: 'sequence',
    });
    expect(t({ snapshot: 1, ...good, receipts: [list[0], list[2], list[1], list[3]] })).toEqual({
      ok: false,
      fault: 'sequence',
    });
    expect(
      t({
        snapshot: 1,
        ...good,
        receipts: [list[0], { ...list[1]!, baseRevision: 9, revision: 10 }, list[2], list[3]],
      })
    ).toEqual({
      ok: false,
      fault: 'sequence',
    });
    expect(t({ snapshot: 1, revision: 2, lastRequestId: 0, receipts: [] })).toEqual({
      ok: false,
      fault: 'sequence',
    });
    expect(t({ snapshot: 2, ...good })).toEqual({ ok: false, fault: 'malformed' });
    expect(t({ snapshot: 1, ...good, lastRequestId: -1 })).toEqual({
      ok: false,
      fault: 'malformed',
    });
    expect(t({ snapshot: 1, ...good, revision: 0 })).toEqual({ ok: false, fault: 'malformed' });
    expect(t({ snapshot: 1, ...good, receipts: {} })).toEqual({ ok: false, fault: 'malformed' });
    expect(
      t({ snapshot: 1, ...good, receipts: [...list.slice(0, 3), { ...list[3], extra: 1 }] })
    ).toEqual({ ok: false, fault: 'malformed' });
    expect(t({ ...good, snapshot: 1 })).toEqual({ ok: false, fault: 'non-canonical' });
    expect(decodeSnapshot(encodeSnapshot(good), commandLimits({ receiptWindow: 3 })!)).toEqual({
      ok: false,
      fault: 'too-large',
    });
    expect(decodeSnapshot(encodeSnapshot(good), commandLimits({ receiptWindow: 1 })!)).toEqual({
      ok: false,
      fault: 'too-large',
    });
    expect(decodeSnapshot('x' as unknown as Uint8Array)).toEqual({ ok: false, fault: 'malformed' });
    // The byte bound runs before the parse: padding past it is too large, not merely non-canonical.
    const padded = (n: number) =>
      new Uint8Array([...encodeSnapshot(good), ...new Uint8Array(n).fill(0x20)]);
    expect(decodeSnapshot(padded(4))).toEqual({ ok: false, fault: 'non-canonical' });
    expect(decodeSnapshot(padded(128 + 1024 * 256))).toEqual({ ok: false, fault: 'too-large' });
    expect(decodeSnapshot(encodeSnapshot(good))).toEqual({ ok: true, snapshot: good });
  });
});

test('decodeCommand and decodeRecord agree on every accepted value', async () => {
  const env = envelope(
    edit(1, 1, [setValue('A1', number(Number.MIN_VALUE)), setValue('A2', number(-1.5e-300))])
  );
  const out = encodeRecord(receipt(env, await digestOf(env)), env);
  if (!out.ok) throw new Error('refused');
  expect((await decodeRecord(out.bytes, nodeDigest)).ok).toBe(true);
  expect(decodeCommand(env.canonical).ok).toBe(false);
});
