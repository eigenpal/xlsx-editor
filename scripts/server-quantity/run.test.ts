// The manual quantity study against a small synthetic supervisor double (server-workbook-
// calculation tasks 3.7 and 8.3). The double keeps the quantity B2 and computes the totals from
// the acceptance plan, numbers the results of each launch, and models one planned worker loss;
// each test bends one answer. No worker, executor or store. The input is the committed fixture.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { COMMITTED_DIGESTS } from '../server-writer/exercise';
import { readZip, writeZip } from '../../packages/ooxml-core/src/zip';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { EXPECTED_METRICS, EXPECTED_SEQUENCES, readQuantityInput } from './fixture';
import { QUANTITY_PLANS, type QuantityVariant, copyQuantityRun, metricMismatches } from './metrics';
import { type QuantityOptions, type QuantityParts, runQuantity } from './run';

const GENERATION = 'ab'.repeat(16);
const TOKEN = 7;
const INPUT = readQuantityInput();
/** Build the independent expected copy directly from the pinned input. The three
 * replacements are B2 and the caches of D2 and D4 (ECMA-376 Part 1, x:c CT_Cell
 * 18.3.1.4, x:f CT_CellFormula 18.3.1.40, x:v ST_Xstring 18.3.1.96).
 * The serializer also uses short tags for the two empty elements below. */
function expectedCopy(b2: number, d: readonly number[], changeFormula = false): Uint8Array {
  const zip = readZip(INPUT!);
  if (!zip.ok) throw new Error('fixture');
  const parts = new Map(zip.entries);
  const replace = (path: string, from: string, to: string) => {
    const text = new TextDecoder().decode(parts.get(path));
    if (text.split(from).length !== 2) throw new Error('fixture content');
    parts.set(path, new TextEncoder().encode(text.replace(from, to)));
  };
  const path = '/xl/worksheets/sheet1.xml';
  replace(path, '></sheetView>', '/>');
  replace('/xl/styles.xml', '></dxfs>', '/>');
  replace(path, '<c r="B2"><v>2</v>', `<c r="B2"><v>${b2}</v>`);
  replace(path, '<f>B2*C2</f><v>10</v>', `<f>B2*C2</f><v>${d[0]}</v>`);
  replace(path, '<f>SUM(D2:D3)</f><v>31</v>', `<f>SUM(D2:D3)</f><v>${d[2]}</v>`);
  if (changeFormula) replace(path, '<f>B2*C2</f>', '<f>B2+C2</f>');
  return writeZip(parts);
}
const totals = (b2: number) => [b2 * 5, 21, b2 * 5 + 21] as const;

type Bend = (value: unknown) => unknown;

/** The supervisor members that the study uses, over one quantity B2 for each session. */
class FakeSupervisor {
  readonly sessions = new Map<
    number,
    { revision: number; b2: number; stored: readonly number[]; edited: boolean }
  >();
  readonly seen = new Set<number>();
  published: {
    revision: number;
    sequence: number;
    token: number;
    values: readonly number[];
  } | null = null;
  /** The last result sequence of the current launch. */
  sequence = 0;
  /** The writer token of the current launch of session 1. */
  token = TOKEN;
  launches = 0;
  /** The session 1 worker is gone, and the supervisor has retired it. */
  lost = false;
  /** The planned loss emits no `worker-retired` event. */
  silentLoss = false;
  onEvent: ((e: SupervisorEvent) => void) | undefined;
  /** Bends the next answers of one kind. */
  readonly bend: Partial<Record<'open' | 'view' | 'write' | 'calculate' | 'save', Bend>> = {};
  /** Overrides the counts of the calculation at a revision. */
  counts = new Map<number, { evaluations: number; reused: number; invalidated: number }>();
  /** A view of a calculated result also runs a calculation. */
  viewCalculates = false;
  /** A retry commits the edit again. */
  retryApplies = false;
  /** The next calculation never answers. */
  hangCalculate = false;
  closed = 0;

  #began(command: 'view' | 'calculate') {
    this.onEvent?.({
      kind: 'operation-began',
      atMs: 0,
      worker: 1,
      op: 1,
      job: 1,
      command,
      attempt: 1,
      waitMs: 0,
    });
  }

  /** The planned loss: the worker of session 1 ends, and its proof with it. */
  async loseWorker(): Promise<void> {
    this.lost = true;
    this.published = null;
    if (!this.silentLoss)
      queueMicrotask(() =>
        this.onEvent?.({
          kind: 'worker-retired',
          atMs: 0,
          worker: 1,
          cause: 'lost',
          attribution: 'none',
          cleanup: 'verified',
          limit: 'none',
        } as unknown as SupervisorEvent)
      );
  }

  async open(request: {
    session: number;
    input?: { chunks: AsyncIterable<Uint8Array> };
  }): Promise<unknown> {
    if (request.input === undefined) {
      // An activation of the held session: a new launch over its checkpoint and journal.
      const s = this.sessions.get(request.session)!;
      if (!this.lost) return { ok: true, value: { mode: 'resident' } };
      this.lost = false;
      this.launches += 1;
      this.token += 1;
      this.sequence = 0;
      const out = {
        ok: true,
        value: {
          mode: 'recover',
          workbook: { revision: s.revision, generation: 0, sheets: 1, evaluations: 0 },
          writerGeneration: GENERATION,
        },
      };
      return this.bend.open ? this.bend.open(out) : out;
    }
    this.launches += 1;
    const parts: Uint8Array[] = [];
    for await (const chunk of request.input!.chunks) parts.push(chunk);
    const copy = request.session === 1 ? null : { b2: 4, d: totals(4) };
    if (copy) expect(Buffer.concat(parts)).toEqual(Buffer.from(expectedCopy(4, copy.d)));
    this.sessions.set(request.session, {
      revision: 1,
      b2: copy?.b2 ?? 2,
      stored: copy?.d ?? totals(2),
      edited: false,
    });
    const out = {
      ok: true,
      value: {
        mode: 'new',
        workbook: { revision: 1, generation: 0, sheets: 1, evaluations: 0 },
        writerGeneration: request.session === 1 ? GENERATION : 'cd'.repeat(16),
      },
    };
    return this.bend.open ? this.bend.open(out) : out;
  }

  submit(input: {
    session: number;
    revision: number;
    query: { generation: number; writerToken?: number };
    sink: { view?(page: unknown): void; ended(end: { cause: string }): void };
  }) {
    const s = this.sessions.get(input.session)!;
    const { generation, writerToken } = input.query;
    this.#began('view');
    if (generation > 0 && this.viewCalculates) this.#began('calculate');
    const cell = (row: number, col: number, value: number, formula: boolean, proven: boolean) => ({
      row,
      col,
      value: { kind: 'number', value },
      formula,
      stale: formula && !proven && s.edited,
      origin: proven ? 'proven' : 'stored',
    });
    let page: unknown;
    const p = this.published;
    if (generation === 0) {
      page = {
        ok: true,
        revision: s.revision,
        generation: 0,
        sheet: 0,
        sequence: 0,
        cells: [
          cell(1, 1, s.b2, false, false),
          ...s.stored.map((v, i) => cell(1 + i, 3, v, true, false)),
        ],
        next: null,
      };
    } else if (
      p !== null &&
      p.revision === input.revision &&
      p.sequence === generation &&
      writerToken === this.token
    ) {
      page = {
        ok: true,
        revision: input.revision,
        generation,
        writerToken: this.token,
        sheet: 0,
        sequence: 0,
        cells: [
          cell(1, 1, s.b2, false, false),
          ...p.values.map((v, i) => cell(1 + i, 3, v, true, true)),
        ],
        next: null,
      };
    } else page = { ok: false, refusal: 'stale-generation', revision: input.revision };
    const bent = this.bend.view ? this.bend.view(page) : page;
    queueMicrotask(() => {
      input.sink.view?.(bent);
      input.sink.ended({ cause: 'completed' });
    });
    return { ok: true, outcome: 'queued', intake: 'open' };
  }

  async write(input: { session: number; bytes: Uint8Array }): Promise<unknown> {
    const s = this.sessions.get(input.session)!;
    const c = JSON.parse(new TextDecoder().decode(input.bytes)) as {
      requestId: number;
      kind: 'edit' | 'undo' | 'redo';
      baseRevision: number;
    };
    const receipt = (revision: number) => ({
      requestId: c.requestId,
      kind: c.kind,
      baseRevision: c.baseRevision,
      revision,
      outcome: 'accepted',
      contentDigest: COMMITTED_DIGESTS[c.kind],
    });
    const summary = () => ({ revision: s.revision, generation: 0, evaluations: 0 });
    let out: unknown;
    if (this.seen.has(c.requestId) && !this.retryApplies) {
      out = {
        ok: true,
        answer: { kind: 'duplicate', receipt: receipt(s.revision) },
        summary: summary(),
      };
    } else {
      this.seen.add(c.requestId);
      s.revision += 1;
      s.b2 = c.kind === 'undo' ? 2 : 4;
      s.edited = true;
      out = {
        ok: true,
        answer: { kind: 'committed', receipt: receipt(s.revision) },
        summary: summary(),
      };
    }
    return this.bend.write ? this.bend.write(out) : out;
  }

  async calculate(input: {
    session: number;
    generation: string;
    calculation: { revision: number };
  }): Promise<unknown> {
    if (this.hangCalculate) return new Promise(() => undefined);
    this.#began('calculate');
    const s = this.sessions.get(input.session)!;
    const revision = input.calculation.revision;
    const p = this.published;
    // No work left at the same revision: the launch reuses its publication and its sequence.
    const repeat = p !== null && p.revision === revision;
    const c =
      this.counts.get(revision) ??
      (repeat
        ? { evaluations: 0, reused: 3, invalidated: 0 }
        : p === null
          ? { evaluations: 3, reused: 0, invalidated: this.launches > 1 ? 3 : 0 }
          : { evaluations: 2, reused: 1, invalidated: 2 });
    if (!repeat) this.sequence += 1;
    this.published = {
      revision,
      sequence: this.sequence,
      token: this.token,
      values: totals(s.b2),
    };
    const out = {
      ok: true,
      writerToken: this.token,
      joined: false,
      reply: {
        ok: true,
        revision,
        resultSequence: this.sequence,
        generation: input.generation,
        writerToken: this.token,
        contentDigest: 'ef'.repeat(32),
        run: 'dirty',
        counts: {
          current: 3,
          errors: 0,
          unsupported: 0,
          missing: 0,
          participants: 0,
          evaluations: c.evaluations,
          passes: repeat ? 0 : 1,
          steps: repeat ? 0 : 4,
          visits: repeat ? 0 : 6,
          invalidated: c.invalidated,
          reused: c.reused,
          held: 0,
        },
        diagnostic: null,
      },
    };
    return this.bend.calculate ? this.bend.calculate(out) : out;
  }

  async save(input: { session: number; revision: number }): Promise<unknown> {
    const s = this.sessions.get(input.session)!;
    const bytes = expectedCopy(s.b2, this.published!.values);
    const out = {
      ok: true,
      header: {
        ok: true,
        revision: input.revision,
        caches: 'current',
        bytes: bytes.length,
        sha256: createHash('sha256').update(bytes).digest('hex'),
      },
      delivery: {
        chunks: (async function* () {
          yield bytes;
        })(),
        release: async () => undefined,
      },
    };
    return this.bend.save ? this.bend.save(out) : out;
  }

  async closeSession() {
    return { ok: true, value: undefined };
  }

  async close() {
    this.closed += 1;
    return {};
  }
}

function setup(variant: QuantityVariant = 'normal') {
  const fake = new FakeSupervisor();
  let now = 0;
  let composed = 0;
  const parts: QuantityParts = {
    compose(hooks) {
      composed += 1;
      fake.onEvent = hooks.onEvent;
      return { ok: true, value: fake as unknown as WorkbookSupervisor };
    },
    now: () => (now += 10),
    launches: () => fake.launches,
    loseWorker: () => fake.loseWorker(),
  };
  if (INPUT === null) throw new Error('fixture');
  const recover = variant === 'recover';
  return {
    fake,
    parts,
    composed: () => composed,
    run: (signal?: AbortSignal, options: QuantityOptions = {}) =>
      runQuantity(parts, INPUT, { recover, ...options, ...(signal ? { signal } : {}) }),
  };
}

/** The steps of a run up to and with the first one that is not `ok`. */
const lastStep = (run: Awaited<ReturnType<typeof runQuantity>>) => run.steps[run.steps.length - 1];

describe('runQuantity', () => {
  for (const variant of ['normal', 'recover'] as const)
    test(`control: the ${variant} plan passes with every fixed count`, async () => {
      const s = setup(variant);
      const run = await s.run();
      expect(run.variant).toBe(variant);
      expect(run.steps.map((x) => x.step)).toEqual([...QUANTITY_PLANS[variant]]);
      expect(run.steps.every((x) => x.outcome === 'ok')).toBe(true);
      expect(run.metrics).toMatchObject(EXPECTED_METRICS[variant]);
      expect(run.metrics.resultSequences).toEqual([...EXPECTED_SEQUENCES[variant]]);
      expect(run.pass).toBe(true);
      expect(s.fake.closed).toBe(1);
      expect(Object.isFrozen(run.metrics)).toBe(true);
    });

  test('an answer that is not of its type is refused, and nothing after it runs', async () => {
    const cases: [keyof FakeSupervisor['bend'], Bend, string][] = [
      ['calculate', () => ({ weird: 1 }), 'calculate-initial'],
      ['calculate', (x) => ({ ...(x as object), joined: true }), 'calculate-initial'],
      ['calculate', (x) => ({ ...(x as object), writerToken: TOKEN + 1 }), 'calculate-initial'],
      [
        'calculate',
        (x) => {
          const o = x as { reply: { counts: object } };
          return { ...o, reply: { ...o.reply, counts: { ...o.reply.counts, errors: 9 } } };
        },
        'calculate-initial',
      ],
      [
        'calculate',
        (x) => {
          const o = x as { reply: object };
          return { ...o, reply: { ...o.reply, generation: '0f'.repeat(16) } };
        },
        'calculate-initial',
      ],
      [
        'calculate',
        () =>
          Object.defineProperty({}, 'ok', {
            get() {
              throw new Error('getter');
            },
          }),
        'calculate-initial',
      ],
      ['view', (x) => ({ ...(x as object), cells: 'none' }), 'page-stored'],
      ['view', () => 7, 'page-stored'],
      ['write', () => ({ ok: true, answer: { kind: 'mystery' } }), 'edit'],
      ['open', () => ({ ok: true, value: { workbook: { revision: 1 } } }), 'open'],
      ['save', () => ({ ok: true, header: { ok: true }, delivery: {} }), 'save'],
    ];
    for (const [kind, bend, at] of cases) {
      const s = setup();
      s.fake.bend[kind] = bend;
      const run = await s.run();
      expect(lastStep(run)).toEqual({ step: at as never, outcome: 'bad-reply' });
      expect(run.pass).toBe(false);
      expect(s.fake.closed).toBe(1);
    }
  });

  test('a repeated D3 evaluation, a second application of a retry and a reader run fail', async () => {
    const extra = setup();
    extra.fake.counts.set(2, { evaluations: 3, reused: 0, invalidated: 2 });
    expect(lastStep(await extra.run())).toEqual({
      step: 'calculate-edit',
      outcome: 'count-mismatch',
    });

    const twice = setup();
    twice.fake.retryApplies = true;
    expect(lastStep(await twice.run())).toEqual({ step: 'retry', outcome: 'count-mismatch' });

    const reader = setup();
    reader.fake.viewCalculates = true;
    const run = await reader.run();
    // The first read of a calculated result that runs a calculation fails there.
    expect(lastStep(run)).toEqual({ step: 'page-initial', outcome: 'count-mismatch' });
    expect(run.metrics.calculateOperations).toBe(2);
  });

  test('a stored open with evaluations, a repeated sequence and a kept cache fail', async () => {
    const evaluated = setup();
    evaluated.fake.bend.open = (x) => {
      const o = x as { value: { workbook: object } };
      return { ...o, value: { ...o.value, workbook: { ...o.value.workbook, evaluations: 1 } } };
    };
    expect(lastStep(await evaluated.run())).toEqual({ step: 'open', outcome: 'count-mismatch' });

    const repeated = setup();
    let calls = 0;
    repeated.fake.bend.calculate = (x) => {
      const o = x as { reply: { resultSequence: number } };
      calls += 1;
      return calls === 2 ? { ...o, reply: { ...o.reply, resultSequence: 1 } } : o;
    };
    expect(lastStep(await repeated.run())).toEqual({
      step: 'calculate-edit',
      outcome: 'sequence-mismatch',
    });

    const kept = setup();
    kept.fake.bend.save = (x) => {
      const o = x as { header: object };
      return { ...o, header: { ...o.header, caches: 'kept' } };
    };
    expect(lastStep(await kept.run())).toEqual({ step: 'save', outcome: 'copy-mismatch' });

    const torn = setup();
    torn.fake.bend.save = (x) => {
      const o = x as { header: object };
      return { ...o, header: { ...o.header, sha256: '0'.repeat(64) } };
    };
    expect(lastStep(await torn.run())).toEqual({ step: 'save', outcome: 'copy-mismatch' });
  });

  test('a different formula fails even when the value and delivery digest agree', async () => {
    const s = setup();
    s.fake.bend.save = (x) => {
      const o = x as { header: object; delivery: object };
      const bytes = expectedCopy(4, totals(4), true);
      return {
        ...o,
        header: {
          ...o.header,
          bytes: bytes.length,
          sha256: createHash('sha256').update(bytes).digest('hex'),
        },
        delivery: {
          ...o.delivery,
          chunks: (async function* () {
            yield bytes;
          })(),
        },
      };
    };
    expect(lastStep(await s.run())).toEqual({ step: 'save', outcome: 'copy-mismatch' });
  });

  for (const variant of ['normal', 'recover'] as const) {
    test(`the ${variant} retry and redo must identify their exact commands`, async () => {
      for (const change of [
        { requestId: 90 },
        { kind: 'undo' },
        { baseRevision: 0 },
        { contentDigest: 'ab'.repeat(32) },
        { outcome: 'no-op' },
      ]) {
        for (const step of ['retry', 'redo'] as const) {
          const s = setup(variant);
          s.fake.bend.write = (x) => {
            const o = x as { answer: { kind: string; receipt: { kind: string } } };
            if (step === 'retry' ? o.answer.kind !== 'duplicate' : o.answer.receipt.kind !== 'redo')
              return x;
            return { ...o, answer: { ...o.answer, receipt: { ...o.answer.receipt, ...change } } };
          };
          expect(lastStep(await s.run())).toEqual({ step, outcome: 'bad-reply' });
        }
      }
    });
  }

  test('pages must be complete, ordered and bound to the proven publication', async () => {
    for (const change of [
      { writerToken: TOKEN + 1 },
      { sequence: 1 },
      { next: 1 },
      { badD3: true },
      { repeat: true },
      { badInput: true },
    ]) {
      const s = setup();
      s.fake.bend.view = (x) => {
        const page = x as { generation: number; cells: object[] };
        if (!page.generation) return page;
        const cells = page.cells.slice();
        if ('badD3' in change) cells[2] = { ...cells[2], stale: true };
        if ('repeat' in change) cells.push(cells[1]!);
        if ('badInput' in change) cells[0] = { ...cells[0], origin: 'proven' };
        return { ...page, ...change, cells };
      };
      const run = await s.run();
      expect(run.pass).toBe(false);
      expect(lastStep(run)?.outcome).toBe(
        'badD3' in change || 'badInput' in change ? 'value-mismatch' : 'bad-reply'
      );
    }
  });

  test('an abort stops a step that never answers, and a refused composition runs nothing', async () => {
    const s = setup();
    s.fake.hangCalculate = true;
    const controller = new AbortController();
    const running = s.run(controller.signal);
    await new Promise((resolve) => setTimeout(resolve, 5));
    controller.abort();
    const run = await running;
    expect(lastStep(run)).toEqual({ step: 'calculate-initial', outcome: 'aborted' });
    expect(s.fake.closed).toBe(1);

    const refused = await runQuantity(
      {
        compose: () => ({ ok: false, reason: 'store' }),
        now: () => 0,
        launches: () => 0,
        loseWorker: async () => undefined,
      },
      INPUT
    );
    expect(refused.steps.at(-1)).toEqual({ step: 'compose', outcome: 'refused' });
  });

  test('an input that is not the fixture, or a launch count that is not a count, runs nothing', async () => {
    for (const input of [null, new Uint8Array(1), INPUT!.slice(1)]) {
      const s = setup();
      const run = await runQuantity(s.parts, input);
      expect(run.steps).toEqual([{ step: 'input', outcome: 'refused' }]);
      expect(s.composed()).toBe(0);
      expect(s.fake.closed).toBe(0);
    }
    for (const bad of [-1, 1.5, 'one', () => 0]) {
      const s = setup();
      const run = await runQuantity({ ...s.parts, launches: () => bad as never }, INPUT);
      expect(run.steps.at(-1)).toEqual({ step: 'compose', outcome: 'bad-reply' });
      expect(s.composed()).toBe(0);
    }
    // A count that moves backwards later is not a count of this case either.
    const back = setup();
    const run = await runQuantity({ ...back.parts, launches: () => 1 - back.fake.launches }, INPUT);
    expect(run.steps.at(-1)).toEqual({ step: 'open', outcome: 'bad-reply' });
    expect(run.metrics.launches).toBe(0);
    expect(back.fake.closed).toBe(1);
  });

  test('a second calculation of the settled revision must reuse its result exactly', async () => {
    const work = setup();
    work.fake.counts.set(2, { evaluations: 2, reused: 1, invalidated: 2 });
    // Both calculations at revision 2 now evaluate: the second one is no reuse.
    expect(lastStep(await work.run())).toEqual({
      step: 'calculate-again',
      outcome: 'count-mismatch',
    });

    const moved = setup();
    let calls = 0;
    moved.fake.bend.calculate = (x) => {
      const o = x as { reply: { resultSequence: number } };
      calls += 1;
      return calls === 3 ? { ...o, reply: { ...o.reply, resultSequence: 3 } } : o;
    };
    const run = await moved.run();
    expect(lastStep(run)).toEqual({ step: 'calculate-again', outcome: 'sequence-mismatch' });
    expect(run.metrics.againSameSequence).toBe(0);

    // Another writer token in one launch is not the same publication.
    const relaunched = setup();
    let n = 0;
    relaunched.fake.bend.calculate = (x) => {
      n += 1;
      if (n !== 2) return x;
      const o = x as { writerToken: number; reply: object };
      return { ...o, writerToken: 99, reply: { ...o.reply, writerToken: 99 } };
    };
    expect(lastStep(await relaunched.run())).toEqual({
      step: 'calculate-edit',
      outcome: 'sequence-mismatch',
    });
  });
});

describe('runQuantity, recover', () => {
  test('a refused loss, a loss that the supervisor never sees, and an abort stop at the loss', async () => {
    const refused = setup('recover');
    refused.parts.loseWorker = () => Promise.reject(new Error('loss-case'));
    const run = await refused.run();
    expect(lastStep(run)).toEqual({ step: 'worker-lost', outcome: 'refused' });
    expect(run.metrics).toMatchObject({ launches: 1, workerLosses: 0, recoveries: 0 });
    expect(refused.fake.closed).toBe(1);

    const silent = setup('recover');
    silent.fake.silentLoss = true;
    const controller = new AbortController();
    const running = silent.run(controller.signal);
    await new Promise((resolve) => setTimeout(resolve, 5));
    controller.abort();
    expect(lastStep(await running)).toEqual({ step: 'worker-lost', outcome: 'aborted' });
    expect(silent.fake.closed).toBe(1);
  });

  test('an activation that is not a recovery of the same session is refused', async () => {
    type Opened = { ok: true; value: Record<string, unknown> };
    const value = (o: Opened, change: Record<string, unknown>) => ({
      ...o,
      value: { ...o.value, ...change },
    });
    const bends: [(o: Opened) => unknown, string][] = [
      [(o) => value(o, { mode: 'restore' }), 'refused'],
      [(o) => value(o, { writerGeneration: 'ef'.repeat(16) }), 'bad-reply'],
      [(o) => value(o, { workbook: { revision: 1, evaluations: 0 } }), 'bad-reply'],
      [(o) => value(o, { workbook: { revision: 2, evaluations: 1 } }), 'count-mismatch'],
      [(o) => value(o, { mode: 'other' }), 'bad-reply'],
      [() => ({ ok: false, reason: 'residency' }), 'refused'],
    ];
    for (const [bend, outcome] of bends) {
      const s = setup('recover');
      s.fake.bend.open = (x) => {
        const o = x as { value: { mode: string } };
        return o.value?.mode === 'recover' ? bend(o as unknown as Opened) : x;
      };
      const run = await s.run();
      expect(lastStep(run)).toEqual({ step: 'recover', outcome: outcome as never });
      expect(run.pass).toBe(false);
    }
    // A recovery that started no worker is not a new launch.
    const noLaunch = setup('recover');
    const launches = noLaunch.parts.launches;
    let recovered = false;
    noLaunch.fake.bend.open = (x) => {
      if ((x as { value: { mode: string } }).value.mode === 'recover') recovered = true;
      return x;
    };
    noLaunch.parts.launches = () => (launches() as number) - (recovered ? 1 : 0);
    expect(lastStep(await noLaunch.run())).toEqual({
      step: 'recover',
      outcome: 'count-mismatch',
    });
  });

  test('a retry that applies again, a warm calculation and a read of the lost result fail', async () => {
    const twice = setup('recover');
    twice.fake.retryApplies = true;
    expect(lastStep(await twice.run())).toEqual({ step: 'retry', outcome: 'count-mismatch' });

    // The new worker claims to reuse D3: no proof survives the loss.
    const warm = setup('recover');
    warm.fake.counts.set(2, { evaluations: 2, reused: 1, invalidated: 2 });
    expect(lastStep(await warm.run())).toEqual({
      step: 'calculate-edit',
      outcome: 'count-mismatch',
    });

    // The new worker serves the result of the lost one: the old result must be refused.
    const served = setup('recover');
    served.fake.bend.view = (x) => {
      const o = x as { ok: boolean; refusal?: string };
      return o.ok === false
        ? { ok: true, revision: 2, generation: 1, cells: [], sheet: 0, sequence: 0, next: null }
        : x;
    };
    expect(lastStep(await served.run())).toEqual({
      step: 'page-old-generation',
      outcome: 'value-mismatch',
    });

    // The page after the recovery must show the stored totals as stale.
    const fresh = setup('recover');
    fresh.fake.bend.view = (x) => {
      const o = x as { ok: boolean; generation?: number; cells?: { stale: boolean }[] };
      if (o.ok !== true || o.generation !== 0 || !fresh.fake.sessions.get(1)?.edited) return x;
      return { ...o, cells: o.cells!.map((c) => ({ ...c, stale: false })) };
    };
    expect(lastStep(await fresh.run())).toEqual({
      step: 'page-recovered',
      outcome: 'value-mismatch',
    });
  });
});

describe('copyQuantityRun', () => {
  test('keeps only contract codes and bounded counts, and computes the verdict again', async () => {
    const run = await setup().run();
    const copy = copyQuantityRun(JSON.parse(JSON.stringify({ ...run, pass: false })));
    expect(copy).toEqual(run);
    const metrics = run.metrics;
    const recovered = await setup('recover').run();
    expect(copyQuantityRun(JSON.parse(JSON.stringify(recovered)))).toEqual(recovered);
    // A recover step in a normal run, an unknown variant and a variant swap are refused or fail.
    expect(copyQuantityRun({ ...run, steps: [{ step: 'worker-lost', outcome: 'ok' }] })).toBeNull();
    expect(copyQuantityRun({ ...run, variant: 'other' })).toBeNull();
    expect(copyQuantityRun({ ...run, variant: undefined })).toBeNull();
    expect(copyQuantityRun({ ...recovered, variant: 'normal' })).toBeNull();
    expect(copyQuantityRun({ ...run, variant: 'recover' })).toBeNull();
    // The common first steps of a normal run fit the recover plan, but they do not pass it.
    const prefix = { ...run, variant: 'recover', steps: run.steps.slice(0, 7) };
    expect(copyQuantityRun(prefix)?.pass).toBe(false);
    expect(metricMismatches('recover', run.metrics)).toEqual([
      'editEvaluations',
      'editReused',
      'editInvalidated',
      'launches',
      'workerLosses',
      'recoveries',
      'resultSequences',
    ]);
    expect(copyQuantityRun({ ...run, steps: [{ step: 'other', outcome: 'ok' }] })).toBeNull();
    expect(copyQuantityRun({ ...run, steps: [{ step: 'open', outcome: 'fine' }] })).toBeNull();
    expect(copyQuantityRun({ ...run, metrics: { ...metrics, savedBytes: -1 } })).toBeNull();
    expect(copyQuantityRun({ ...run, metrics: { ...metrics, savedBytes: 2 ** 40 } })).toBeNull();
    expect(
      copyQuantityRun({ ...run, metrics: { ...metrics, resultSequences: [1, 2, 2, 3, 4, 5] } })
    ).toBeNull();
    expect(copyQuantityRun({ ...run, metrics: { ...metrics, launches: undefined } })).toBeNull();
    expect(copyQuantityRun(null)).toBeNull();
    expect(metricMismatches('normal', { ...metrics, editEvaluations: 3 })).toEqual([
      'editEvaluations',
    ]);
    expect(metricMismatches('normal', { ...metrics, resultSequences: [1, 2, 3] })).toEqual([
      'resultSequences',
    ]);
    expect(metricMismatches('normal', { ...metrics, savedCurrent: 0, launches: 3 })).toEqual([
      'launches',
      'savedCurrent',
    ]);
  });
});
