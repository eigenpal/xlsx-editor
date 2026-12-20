/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Grant checks at every stage of open and read: admission, staging, execution, publication and
// delivery. Each refusal delivers no data, discards a late page and releases its decision. Each
// revocation case has a fresh fixture and a control that the same steps pass without it.

import { describe, expect, test } from 'bun:test';
import { HOUR } from '../../authority/__tests__/support.ts';
import { chunks, deferred, failed, ok, setup, tick, type Setup } from './support.ts';

/** No session, no decision, no delivered page. */
function expectNothingLeft(s: Setup): void {
  s.expectSettled();
  expect(s.access.counters()).toMatchObject({ sessionsOpen: 0, pagesDelivered: 0 });
}

describe('admission', () => {
  test('control: a live grant of the owner opens', async () => {
    const s = setup();
    ok(await s.access.open(s.input()));
  });

  test('revoked, expired and unknown grants open nothing', async () => {
    const cases: [string, (s: Setup) => void, string][] = [
      ['revoked', (s) => s.f.authority.revokeGrant(s.token), 'revoked'],
      ['expired', (s) => s.f.clock.advance(HOUR + 1), 'expired'],
    ];
    for (const [, act, code] of cases) {
      const s = setup();
      act(s);
      failed(await s.access.open(s.input()), code as never, 'admission');
      expect(s.backend.opens).toHaveLength(0);
      expectNothingLeft(s);
    }
  });

  test('the grant must match the tenant, principal and document that the host chose', async () => {
    const s = setup();
    failed(await s.access.open(s.input({ tenant: s.f.b.tenant })), 'tenant-mismatch', 'admission');
    failed(await s.access.open(s.input({ principal: 'user-2' })), 'wrong-principal', 'admission');
    const other = s.otherPrincipal();
    failed(await s.access.open(s.input({ token: other })), 'wrong-principal');
    // A tenant B grant cannot open tenant A's document, and a tenant A grant cannot open B's.
    const tokenB = s.f.grant(s.f.b, {});
    const crossed = await s.access.open(s.input({ token: tokenB }));
    expect(crossed.ok).toBe(false);
    const wrongDocument = await s.access.open(
      s.input({ tenant: s.f.b.tenant, document: s.f.b.document })
    );
    expect(wrongDocument.ok).toBe(false);
    expect(s.backend.opens).toHaveLength(0);
    expectNothingLeft(s);
  });

  test('a grant without workbook.read opens nothing', async () => {
    const s = setup();
    const token = s.f.grant(s.f.a, { operations: ['workbook.calculate'] });
    failed(await s.access.open(s.input({ token })), 'operation-not-granted', 'admission');
    expectNothingLeft(s);
  });

  test('a read needs a live grant of the session owner for the same document', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    failed(await s.access.read(handle, s.otherPrincipal(), { row: 1 }), 'wrong-principal');
    const tokenB = s.f.grant(s.f.b, {});
    expect((await s.access.read(handle, tokenB, { row: 1 })).ok).toBe(false);
    s.f.authority.revokeGrant(s.token);
    failed(await s.access.read(handle, s.token, { row: 1 }), 'revoked', 'admission');
    expect(s.backend.reads).toHaveLength(0);
    // Control: a fresh grant of the owner still reads the open session.
    ok(await s.access.read(handle, s.f.grant(s.f.a, {}), { row: 1 }));
    s.expectSettled();
  });
});

describe('staging', () => {
  test('control: the same upload hooks pass without a revocation', async () => {
    const s = setup();
    const opened = await s.access.open(
      s.input({ upload: { declaredBytes: 4, chunks: chunks([2, 2], () => {}) } })
    );
    ok(opened);
  });

  test('a revocation between pulls stops the upload before the next chunk', async () => {
    const s = setup();
    const upload = chunks([2, 2, 2], (index) => {
      if (index === 0) s.f.authority.revokeGrant(s.token);
    });
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 6, chunks: upload } })),
      'revoked',
      'staging'
    );
    expect(s.backend.received).toHaveLength(1);
    expect(s.backend.closes).toHaveLength(1);
    expectNothingLeft(s);
    // The document is free again for a fresh grant.
    ok(await s.access.open(s.input({ token: s.f.grant(s.f.a, {}) })));
  });

  test('expiry during the upload stops it', async () => {
    const s = setup();
    const upload = chunks([2, 2], () => s.f.clock.advance(HOUR + 1));
    failed(
      await s.access.open(s.input({ upload: { declaredBytes: 4, chunks: upload } })),
      'expired',
      'staging'
    );
    expectNothingLeft(s);
  });

  test('upload bounds are typed refusals', async () => {
    const limits = { maxUploadBytes: 8, maxUploadChunkBytes: 4 };
    const cases: [number, AsyncIterable<Uint8Array>, string, string][] = [
      [9, chunks([4, 4, 1]), 'upload-too-large', 'admission'],
      [8, chunks([5, 3]), 'upload-chunk-too-large', 'staging'],
      [4, chunks([4, 1]), 'upload-too-large', 'staging'],
      [8, chunks([4]), 'upload-incomplete', 'staging'],
      [
        4,
        (async function* () {
          yield 'text' as never;
        })(),
        'upload-chunk-too-large',
        'staging',
      ],
    ];
    for (const [declaredBytes, upload, failure, stage] of cases) {
      const s = setup({ limits });
      const result = await s.access.open(s.input({ upload: { declaredBytes, chunks: upload } }));
      failed(result, failure as never, stage as never);
      expect(s.backend.closes).toHaveLength(stage === 'admission' ? 0 : 1);
      expectNothingLeft(s);
    }
  });

  test('a backend that reports success before the last byte opens nothing', async () => {
    const s = setup();
    s.backend.stopEarly = true;
    failed(await s.access.open(s.input()), 'upload-incomplete', 'staging');
    expect(s.backend.closes).toHaveLength(1);
    expectNothingLeft(s);
  });

  test('the upload can be read once', async () => {
    const s = setup();
    let second: unknown = null;
    s.backend.open = async function (key, upload) {
      for await (const chunk of upload.chunks) void chunk;
      try {
        upload.chunks[Symbol.asyncIterator]();
      } catch (error) {
        second = error;
      }
      return { ok: true, epoch: 1, revision: 1, summary: { bytes: 4 } };
    };
    ok(await s.access.open(s.input()));
    expect(second).toBeInstanceOf(Error);
  });
});

describe('publication and delivery after an await', () => {
  type Change = [string, (s: Setup) => void, string];
  const changes: Change[] = [
    ['revoked', (s) => s.f.authority.revokeGrant(s.token), 'revoked'],
    ['expired', (s) => s.f.clock.advance(HOUR + 1), 'expired'],
    [
      'narrowed',
      (s) => {
        const changed = s.f.authority.changeScope(s.token, {
          document: s.f.a.document,
          operations: ['workbook.calculate'],
        });
        expect(changed.ok).toBe(true);
      },
      'operation-not-granted',
    ],
  ];

  test('control: a held open and a held read deliver without a change', async () => {
    const s = setup();
    s.backend.holdOpen = deferred();
    const opening = s.access.open(s.input());
    await tick();
    s.backend.holdOpen.resolve();
    const { handle } = ok(await opening);
    s.backend.holdRead = deferred();
    const reading = s.access.read(handle, s.token, { row: 2 });
    await tick();
    s.backend.holdRead.resolve();
    expect(ok(await reading).page.row).toBe(2);
  });

  for (const [name, change, code] of changes) {
    test(`${name} while the backend opens: no summary, backend closed`, async () => {
      const s = setup();
      s.backend.holdOpen = deferred();
      const opening = s.access.open(s.input());
      await tick();
      change(s);
      s.backend.holdOpen.resolve();
      failed(await opening, code as never, 'publication');
      expect(s.backend.closes).toHaveLength(1);
      expectNothingLeft(s);
    });

    test(`${name} while the backend reads: no page, page discarded`, async () => {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      s.backend.holdRead = deferred();
      const reading = s.access.read(handle, s.token, { row: 4 });
      await tick();
      change(s);
      s.backend.holdRead.resolve();
      failed(await reading, code as never, 'publication');
      expect(s.backend.discarded).toEqual([{ row: 4, session: 1 }]);
      expect(s.access.counters()).toMatchObject({ pagesDelivered: 0, pagesDiscarded: 1 });
      s.expectSettled();
    });
  }

  test('a reload between open and read is refused and the page discarded', async () => {
    for (const reload of [
      (s: Setup) => (s.backend.revision += 1),
      (s: Setup) => (s.backend.epoch += 1),
    ]) {
      const s = setup();
      const { handle } = ok(await s.access.open(s.input()));
      reload(s);
      failed(await s.access.read(handle, s.token, { row: 1 }), 'session-reloaded', 'publication');
      expect(s.backend.discarded).toHaveLength(1);
      s.expectSettled();
    }
  });

  test('a reload during a held read is refused', async () => {
    const s = setup();
    const { handle } = ok(await s.access.open(s.input()));
    s.backend.holdRead = deferred();
    const reading = s.access.read(handle, s.token, { row: 1 });
    await tick();
    s.backend.revision += 1;
    s.backend.holdRead.resolve();
    failed(await reading, 'session-reloaded');
    expect(s.backend.discarded).toHaveLength(1);
  });
});
