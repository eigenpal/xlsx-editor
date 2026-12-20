// The save cases of the writer study (server-workbook-calculation task 2.4). Test-only. The copy
// checks of the exercise run over fixed synthetic copies; the record checks over fixed synthetic
// records; the event checks over the real in-process stack, with a hook that changes the
// supervisor events before the study records them. Each control changes one thing and must fail.
// No process, worker, unit or container starts, and no signal is sent.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type {
  SaveAccessResult,
  SavedCopyStatus,
} from '../../packages/server/src/workbook-access/copy-types';
import { WORKBOOK_PROFILE } from '../server-calculation/profile';
import type { CaseParts } from '../server-calculation/study-run';
import { CASE_IDS, CASE_PLAN, SAVE_CASES, SAVE_MAX_OUTPUT_BYTES, type WriterCaseId } from './cases';
import { type Gap, checkCase, checkWriterEvidence, reopenIndices } from './evidence';
import { exercise } from './exercise';
import {
  CALCULATION_OFFERS,
  type CopyRule,
  isSaveRefusal,
  keptCopy,
  readCopy,
  unchangedCopy,
} from './save-exercise';
import { runWriterCase, writerStudyRecords } from './study-run';
import {
  PINS,
  SYNTHETIC_COPY_BYTES,
  goodEvidence,
  goodRecord,
  inProcessParts,
} from './test-fixtures';

const BOUNDS = { ...WORKBOOK_PROFILE, caseDeadlineMs: 20_000 };
const codes = (gaps: readonly Gap[]) =>
  gaps.map((g) => (g.field ? `${g.code}:${g.field}` : g.code));

/** A synthetic copy of `body` with a header from `over`, and a count of its releases. */
function copyOf(
  body: Uint8Array,
  over: Partial<SavedCopyStatus> = {},
  options: { split?: boolean; refused?: boolean } = {}
) {
  let releases = 0;
  const status: SavedCopyStatus = {
    revision: 1,
    caches: 'none',
    incomplete: null,
    written: 0,
    unresolved: null,
    listed: [],
    uncached: 0,
    bytes: body.byteLength,
    sha256: createHash('sha256').update(body).digest('hex'),
    ...over,
  };
  const result: SaveAccessResult = {
    ok: true,
    value: {
      status,
      chunks: (async function* () {
        if (options.split) {
          yield body.subarray(0, 2);
          yield body.subarray(2);
        } else yield body;
      })(),
      release: async () => {
        releases++;
      },
      refusal: () => (options.refused ? { failure: 'delivery-failed', stage: 'delivery' } : null),
    },
  };
  return { result, releases: () => releases };
}

const body = new Uint8Array([80, 75, 5, 6, 0, 1, 2, 3, 4, 5]);

describe('the copy checks of the save exercise', () => {
  test('accept a copy that matches its header and its rule, and release it once', async () => {
    const c = copyOf(body);
    const got = await readCopy(c.result, unchangedCopy(1));
    expect(typeof got).toBe('object');
    if (typeof got === 'object') {
      expect([...got.bytes]).toEqual([...body]);
      expect(got.sha256).toBe(createHash('sha256').update(body).digest('hex'));
    }
    expect(c.releases()).toBe(1);
    const kept = copyOf(body, { revision: 2, caches: 'kept', incomplete: true });
    expect(typeof (await readCopy(kept.result, keptCopy(2)))).toBe('object');
  });

  const controls: readonly (readonly [string, Partial<SavedCopyStatus>, CopyRule, object?])[] = [
    ['another revision', { revision: 2 }, unchangedCopy(1)],
    ['a cache write where none is due', { caches: 'current' }, unchangedCopy(1)],
    ['kept caches where none is due', { caches: 'kept', incomplete: true }, unchangedCopy(1)],
    [
      'a stale copy that claims complete calculation',
      { caches: 'kept', incomplete: false },
      keptCopy(1),
    ],
    [
      'a stale copy with the flags of the package',
      { caches: 'kept', incomplete: null },
      keptCopy(1),
    ],
    ['written caches', { written: 1 }, unchangedCopy(1)],
    ['a count of unresolved cells', { unresolved: 0 }, unchangedCopy(1)],
    ['a listed cell', { listed: [{ sheet: 0, row: 0, col: 0 } as never] }, unchangedCopy(1)],
    ['an uncached cell', { uncached: 1 }, unchangedCopy(1)],
    ['a header one byte longer', { bytes: body.byteLength + 1 }, unchangedCopy(1)],
    ['a header one byte shorter', { bytes: body.byteLength - 1 }, unchangedCopy(1)],
    ['another digest', { sha256: '0'.repeat(64) }, unchangedCopy(1)],
    ['a digest in upper case', { sha256: 'A'.repeat(64) }, unchangedCopy(1)],
    ['a copy above its bound', { bytes: SAVE_MAX_OUTPUT_BYTES + 1 }, unchangedCopy(1)],
    ['an empty copy', { bytes: 0 }, unchangedCopy(1)],
    ['two chunks', {}, unchangedCopy(1), { split: true }],
    ['a delivery that ended refused', {}, unchangedCopy(1), { refused: true }],
  ];
  for (const [name, over, rule, options] of controls)
    test(`refuse ${name}, and still release it once`, async () => {
      const c = copyOf(body, over, options);
      expect(await readCopy(c.result, rule)).toBe('copy-mismatch');
      expect(c.releases()).toBe(1);
    });

  test('give a refused save as a refusal, never as a copy', async () => {
    const refused: SaveAccessResult = { ok: false, failure: 'revoked', stage: 'admission' };
    expect(await readCopy(refused, unchangedCopy(1))).toBe('access-refused');
  });

  test('match a refusal by failure, stage and the exact set of offers', () => {
    const r = (failure: string, stage: string, offers?: readonly string[]) =>
      ({ ok: false, failure, stage, ...(offers ? { offers } : {}) }) as SaveAccessResult;
    const need = ['calculation-required', 'execution'] as const;
    const reversed = [...CALCULATION_OFFERS].reverse();
    expect(isSaveRefusal(r(...need, reversed), ...need, CALCULATION_OFFERS)).toBe('ok');
    expect(isSaveRefusal(r(...need, ['stale-save']), ...need, CALCULATION_OFFERS)).toBe(
      'answer-mismatch'
    );
    expect(
      isSaveRefusal(r(...need, ['stale-save', 'stale-save']), ...need, CALCULATION_OFFERS)
    ).toBe('answer-mismatch');
    expect(isSaveRefusal(r(...need), ...need, CALCULATION_OFFERS)).toBe('answer-mismatch');
    expect(isSaveRefusal(r('calculation-required', 'admission'), ...need)).toBe('answer-mismatch');
    expect(isSaveRefusal(r('unattended-stale', 'admission'), 'unattended-stale', 'admission')).toBe(
      'ok'
    );
    expect(
      isSaveRefusal(
        r('unattended-stale', 'admission', ['stale-save']),
        'unattended-stale',
        'admission'
      )
    ).toBe('answer-mismatch');
    // A copy where a refusal is due fails, and is released.
    const c = copyOf(body);
    expect(isSaveRefusal(c.result, 'unattended-stale', 'admission')).toBe('answer-mismatch');
    expect(c.releases()).toBe(1);
  });
});

describe('the record checks of the save cases', () => {
  test('accept each passing save case, and only the save cases save', () => {
    for (const id of SAVE_CASES) expect(codes(checkCase(goodRecord(id)))).toEqual([]);
    expect(SAVE_CASES.length).toBeGreaterThanOrEqual(3);
    for (const id of CASE_IDS) expect(SAVE_CASES.includes(id)).toBe(CASE_PLAN[id].saves > 0);
  });

  test('refuse a reopen with the names of the workbook recovery', () => {
    const r = goodRecord('save-unchanged');
    const recovered = r.activations.map((a, i) =>
      i === 1 ? { ...a, mode: 'recover' as const } : a
    );
    expect(codes(checkCase({ ...r, activations: recovered }))).toEqual(['activation-modes']);
    const sampled = r.samples.map((s, i) => (i === 1 ? { ...s, step: 'recover' } : s));
    expect(codes(checkCase({ ...r, samples: sampled }))).toEqual(['sample-steps']);
    // A reopen open that is `restore`, or a name of neither plan, fails both ways.
    const restored = r.activations.map((a, i) =>
      i === 1 ? { ...a, mode: 'restore' as const } : a
    );
    expect(codes(checkCase({ ...r, activations: restored }))).toContain('activation-modes');
  });

  test('refuse a case whose reopen is missing', () => {
    const r = goodRecord('save-stale');
    const gaps = codes(checkCase({ ...r, activations: r.activations.slice(0, 1) }));
    expect(gaps).toContain('activation-modes');
  });

  test('refuse the open work of a reopen that is not the uploaded copy', () => {
    for (const id of SAVE_CASES.filter((c) => CASE_PLAN[c].reopens > 0)) {
      const r = goodRecord(id);
      const [i] = reopenIndices(id);
      const work = (over: Record<string, number>) =>
        r.activations.map((a, k) => (k === i ? { ...a, work: { ...a.work, ...over } } : a));
      const w = r.activations[i!]!.work;
      const shift = (k: keyof typeof w, d: number) => ({ [k]: w[k] + d });
      // The bytes of another file, with the same accounting sum.
      expect(
        codes(
          checkCase({
            ...r,
            activations: work({ ...shift('compressedBytes', 1), ...shift('temporaryBytes', 1) }),
          })
        )
      ).toEqual([`reopen-work:${i}:compressedBytes`]);
      // A copy that lost or gained a part, an XML part or a cell.
      for (const k of ['entries', 'xmlParts', 'cells'] as const)
        expect(codes(checkCase({ ...r, activations: work(shift(k, -1)) }))).toContain(
          `reopen-work:${i}:${k}`
        );
      // The accounting relations of an open.
      expect(codes(checkCase({ ...r, activations: work(shift('temporaryBytes', 1)) }))).toEqual([
        `reopen-work:${i}:temporaryBytes`,
      ]);
      expect(
        codes(
          checkCase({
            ...r,
            activations: work({
              peakXmlDecodeBytes: w.expandedBytes + 1,
              temporaryBytes: w.temporaryBytes - w.peakXmlDecodeBytes + w.expandedBytes + 1,
            }),
          })
        )
      ).toEqual([`reopen-work:${i}:peakXmlDecodeBytes`]);
      expect(
        codes(checkCase({ ...r, activations: work({ parsedElements: w.cells - 1 }) }))
      ).toEqual([`reopen-work:${i}:parsedElements`]);
      // The exact work of the input is still asked of the first open.
      const first = r.activations.map((a, k) =>
        k === 0 ? { ...a, work: { ...a.work, cells: a.work.cells + 1 } } : a
      );
      expect(codes(checkCase({ ...r, activations: first }))).toEqual([
        'open-work-mismatch:0:cells',
      ]);
    }
  });

  test('refuse copies of different lengths in a case with a reopen', () => {
    const r = goodRecord('save-unchanged');
    const counts = {
      ...r.exercise!.counts,
      copyBytes: SYNTHETIC_COPY_BYTES * 2 + 2,
      bytesDelivered: SYNTHETIC_COPY_BYTES * 2 + 2,
    };
    expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, counts } }))).toEqual([
      'copy-bytes:reopenBytes',
    ]);
    // A copy above its bound, with the facade agreeing.
    const h = goodRecord('save-history');
    const big = SAVE_MAX_OUTPUT_BYTES * 2 + 1;
    const over = { ...h.exercise!.counts, copyBytes: big, bytesDelivered: big };
    expect(codes(checkCase({ ...h, exercise: { ...h.exercise!, counts: over } }))).toEqual([
      'copy-bytes:copyBytes',
    ]);
    // Bytes of a reopen in a case without one, with the upload agreeing.
    const up = {
      ...h.exercise!.counts,
      reopenBytes: 1,
      uploadBytes: h.exercise!.counts.uploadBytes! + 1,
    };
    expect(codes(checkCase({ ...h, exercise: { ...h.exercise!, counts: up } }))).toEqual([
      'copy-bytes:reopenBytes',
    ]);
  });

  test('refuse a save event summary that does not fit the plan', () => {
    for (const id of SAVE_CASES) {
      const r = goodRecord(id);
      for (const k of ['began.save', 'residency.save-acquired', 'opened.new', 'retired.close'])
        expect(
          codes(checkCase({ ...r, telemetry: { ...r.telemetry, [k]: r.telemetry[k]! + 1 } }))
        ).toEqual([`telemetry-mismatch:${k}`]);
    }
  });
});

type Raw = Record<string, unknown>;
type Change = (e: Raw, send: (e: Raw) => void) => void;

function changed(id: WriterCaseId, change: Change): CaseParts {
  const parts = inProcessParts(id);
  return {
    ...parts,
    compose(hooks) {
      const record = hooks.onEvent as (e: SupervisorEvent) => void;
      return parts.compose({
        ...hooks,
        onEvent: (e) => change(e as unknown as Raw, (x) => record(x as unknown as SupervisorEvent)),
      });
    },
  };
}

describe('the save events in process', () => {
  test('accept the real run of every save case, and the evidence of all cases', async () => {
    const records = [];
    for (const id of CASE_IDS) {
      const r = await runWriterCase(
        id,
        changed(id, (e, send) => send(e)),
        exercise,
        BOUNDS
      );
      expect({ id, fault: r.fault, faults: r.activationFaults, gaps: codes(checkCase(r)) }).toEqual(
        { id, fault: null, faults: 0, gaps: [] }
      );
      records.push(r);
    }
    const out = writerStudyRecords(goodEvidence(), CASE_IDS, records);
    expect(out.accepted).toBe(true);
  }, 60_000);

  const controls: readonly (readonly [string, WriterCaseId, () => Change])[] = [
    [
      'save job end dropped',
      'save-unchanged',
      () => {
        let saving = false;
        return (e, send) => {
          if (e.kind === 'operation-ended' && e.command === 'save') saving = true;
          else if (e.kind === 'job-ended' && saving) return void (saving = false);
          send(e);
        };
      },
    ],
    [
      'save ended failed',
      'save-stale',
      () => (e, send) =>
        send(e.kind === 'operation-ended' && e.command === 'save' ? { ...e, end: 'failed' } : e),
    ],
    [
      'save shown as a write',
      'save-history',
      () => (e, send) => send(e.command === 'save' ? { ...e, command: 'write' } : e),
    ],
    [
      'reopen opened as a recovery',
      'save-stale',
      () => {
        let opens = 0;
        return (e, send) =>
          send(e.kind === 'workbook-opened' && ++opens === 2 ? { ...e, mode: 'recover' } : e);
      },
    ],
    [
      'first session close not retired',
      'save-unchanged',
      () => {
        let first = true;
        return (e, send) => {
          if (e.kind === 'worker-retired' && first) return void (first = false);
          send(e);
        };
      },
    ],
    [
      'first worker retired as lost',
      'save-unchanged',
      () => {
        let first = true;
        return (e, send) => {
          if (e.kind === 'worker-retired' && first) {
            first = false;
            return send({ ...e, cause: 'connection-closed' });
          }
          send(e);
        };
      },
    ],
    [
      'second save moved to the reopened worker',
      'save-unchanged',
      () => {
        let saves = 0;
        const held: Raw[] = [];
        let holding = false;
        return (e, send) => {
          if (e.kind === 'operation-began' && e.command === 'save' && ++saves === 2) holding = true;
          if (holding) {
            held.push(e);
            if (e.kind === 'job-ended') holding = false;
            return;
          }
          send(e);
          if (e.kind === 'worker-ready' && held.length > 0 && saves === 2)
            for (const x of held.splice(0))
              send({ ...x, atMs: e.atMs, ...('worker' in x ? { worker: e.worker } : {}) });
        };
      },
    ],
  ];
  for (const [name, id, make] of controls)
    test(`refuse: ${name}`, async () => {
      const r = await runWriterCase(id, changed(id, make()), exercise, BOUNDS);
      expect(r.activationFaults + codes(checkCase(r)).length).toBeGreaterThan(0);
      expect(codes(checkCase(r))).not.toEqual([]);
      const records = CASE_IDS.map((c) => (c === id ? r : goodRecord(c)));
      const out = writerStudyRecords(goodEvidence(), CASE_IDS, records);
      expect(out.accepted).toBe(false);
      expect(checkWriterEvidence(JSON.parse(JSON.stringify(out.evidence)), PINS).accepted).toBe(
        false
      );
    });
});
