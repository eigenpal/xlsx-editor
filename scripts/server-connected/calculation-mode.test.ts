// The Items workbook of the connected example in automatic calculation mode. The mode of a
// workbook is x:calcPr/@calcMode (CT_CalcPr, ECMA-376 Part 1, 18.2.2). ST_CalcMode (18.18.4)
// says that `auto` calculates "when cell values change", and a workbook with no calcMode is
// `auto` too. `autoNoTable` leaves only data tables out, and this workbook has none. The server
// does not start that work: it has no approval. These tests keep the boundary and show that an
// explicit request already gives the correct totals in each mode. The mode of the file reaches
// the host in the open summary, and the connected host names it in each request.
//
// The supervisor, the access checks and the writer are the production modules. The executor and
// the clock are in memory: no worker process, socket or browser runs. The expected values are
// written here.
import { describe, expect, test } from 'bun:test';
import { readZip } from '../../packages/ooxml-core/src/zip';
import { writeZipEntriesSteps } from '../../packages/ooxml-core/src/zip-write';
import { fixture } from '../../packages/server/src/authority/__tests__/support';
import type { DocumentOperation } from '../../packages/server/src/authority/types';
import { calculationWriterHost } from '../../packages/server/src/supervisor/__tests__/calculation-writer-host';
import { editCommand, input } from '../../packages/server/src/supervisor/__tests__/writer-host';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits';
import { connectedInput, isConnectedInput } from './items';
import { memoryHost } from './transport/__tests__/memory';

const BOOK = '/xl/workbook.xml';
const SHEET = '/xl/worksheets/sheet1.xml';

type Mode = 'manual' | 'auto' | 'autoNoTable';
interface Variant {
  readonly name: string;
  /** The attribute in the file. */
  readonly stored: string;
  /** The mode that the attribute, or its default, gives. */
  readonly mode: Mode;
}
const MANUAL: Variant = { name: 'manual', stored: ' calcMode="manual"', mode: 'manual' };
const AUTOMATIC: readonly Variant[] = [
  { name: 'explicit automatic', stored: ' calcMode="auto"', mode: 'auto' },
  { name: 'omitted', stored: '', mode: 'auto' },
  { name: 'automatic without tables', stored: ' calcMode="autoNoTable"', mode: 'autoNoTable' },
];
const VARIANTS = [MANUAL, ...AUTOMATIC];

function parts(bytes: Uint8Array): Map<string, string> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  return new Map([...zip.entries].map(([name, data]) => [name, new TextDecoder().decode(data)]));
}

const CALC_PR = '<calcPr calcId="191029" calcMode="manual"/>';

/** The pinned workbook with another stored mode. Every other part keeps its text. */
const itemsIn = ({ stored }: Variant) => itemsWith(CALC_PR.replace(MANUAL.stored, stored));

/** The pinned workbook with `calcPr` in place of its `x:calcPr`. */
function itemsWith(calcPr: string): Uint8Array {
  const built = parts(connectedInput()!);
  const book = built.get(BOOK)!;
  if (book.split(CALC_PR).length !== 2) throw new Error('one calcPr expected');
  built.set(BOOK, book.replace(CALC_PR, calcPr));
  const entries = new Map(
    [...built].map(([name, text]) => [name.slice(1), new TextEncoder().encode(text)])
  );
  const steps = writeZipEntriesSteps(entries, new Date(1980, 0, 2, 12));
  let step = steps.next();
  while (!step.done) step = steps.next();
  return step.value;
}

/** Two `x:calcPr` in markup-compatibility branches (Part 3, 9.3): a reader can see either one. */
const branches = (choice: string, fallback: string) =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  `<mc:Choice xmlns:v="urn:example:calc" Requires="v"><calcPr${choice}/></mc:Choice>` +
  `<mc:Fallback><calcPr${fallback}/></mc:Fallback></mc:AlternateContent>`;

const OPERATIONS: readonly DocumentOperation[] = [
  'workbook.read',
  'workbook.edit',
  'workbook.calculate',
  'output.deliver',
];

async function start(bytes: Uint8Array, operations = OPERATIONS) {
  // Each calculation that reaches the writer, whoever asked for it.
  let runs = 0;
  const host = calculationWriterHost({
    extra: (writer) => ({
      calculate: (context) => {
        runs++;
        return writer.calculate(context);
      },
    }),
  });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, { operations: [...operations] });
  const opened = await host.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(bytes),
    })
  );
  if (!opened.ok) {
    await host.settle(access.dispose());
    await host.settle(host.supervisor.close());
    throw new Error(opened.failure);
  }
  const { handle, summary } = opened.value;
  let { revision } = opened.value;
  let requestId = 0;
  /** The published result that a read names. An edit leaves none for its revision. */
  let result: { generation: number; writerToken?: number } = { generation: 0 };
  const save = (unattended = false) =>
    host.settle(
      access.save(handle, token, {
        kind: 'plain',
        unattended,
        revision,
        maxOutputBytes: 4096,
        signal: new AbortController().signal,
      })
    );
  /** The production loopback host of this session, with a record of each request it binds. */
  function connect() {
    const requests: unknown[] = [];
    const loopback = memoryHost(undefined, {
      session: {
        handle,
        revision,
        summary,
        grant: () => token,
        edits: {
          read: (...args) => access.read(...args),
          write: (...args) => access.write(...args),
          save: (...args) => access.save(...args),
          calculate: (...args) => {
            const { signal: _signal, ...request } = args[2] as Record<string, unknown>;
            requests.push(request);
            return access.calculate(...args);
          },
        },
      },
    });
    let channel = 0;
    let sent = 0;
    let taken = 0;
    return {
      requests,
      async open() {
        await loopback.attach();
        channel = await loopback.channel();
        await this.send({ kind: 'hello', generation: handle.generation, revision });
      },
      async send(message: object) {
        const url = `/send?channel=${channel}&seq=${++sent}`;
        expect((await loopback.request('POST', url, message)).status).toBe(200);
        await host.advance(2_000);
      },
      /** The calculation states that the client gets for one explicit request. */
      async calculate() {
        await this.send({
          kind: 'calculate',
          generation: handle.generation,
          revision,
          scope: { kind: 'workbook' },
        });
        const url = `/receive?channel=${channel}&after=${taken}`;
        const { messages } = (await loopback.request('GET', url)).json() as {
          messages: { seq: number; message: { kind: string; state?: string; reason?: string } }[];
        };
        taken = messages.at(-1)?.seq ?? taken;
        return messages.flatMap(({ message: m }) =>
          m.kind === 'calculation' ? [m.reason ? `${m.state}:${m.reason}` : m.state] : []
        );
      },
      close: () => host.settle(loopback.host.close()),
    };
  }
  return {
    summary,
    connect,
    runs: () => runs,
    /** Moves the test clock. Work that a timer or a queue holds back would start here. */
    wait: () => host.advance(5_000),
    async edit(ref: string, value: number) {
      const written = await host.settle(
        access.write(
          handle,
          token,
          editCommand({
            generation: handle.generation,
            requestId: ++requestId,
            baseRevision: revision,
            sheet: 'Items',
            cells: [[ref, value]],
          })
        )
      );
      if (!written.ok) throw new Error(written.failure);
      ({ revision } = written.value);
      result = { generation: 0 };
      // The summary of the confirmed edit comes from the worker again.
      return written.value.summary;
    },
    async calculate(job: 'explicit' | 'automatic', mode: Mode) {
      const answer = await host.settle(
        access.calculate(handle, token, { revision, job, mode, scope: { kind: 'workbook' } })
      );
      if (answer.ok)
        result = {
          generation: answer.value.resultSequence,
          writerToken: answer.value.writerToken,
        };
      return answer;
    },
    /** B2 and the formula cells: the value, where it comes from, and whether it is stale. */
    async cells() {
      const read = await host.settle(
        access.read(handle, token, {
          revision,
          ...result,
          sheet: 0,
          area: { r0: 1, c0: 1, r1: 3, c1: 3 },
          maxCells: 16,
          after: null,
        })
      );
      if (!read.ok || !read.value.page.ok) throw new Error(JSON.stringify(read));
      const at = new Map(
        read.value.page.cells.map((c) => [
          'ABCD'[c.col]! + (c.row + 1),
          ['value' in c.value ? c.value.value : null, c.origin, c.stale ? 'stale' : 'fresh'],
        ])
      );
      return Object.fromEntries(['B2', 'D2', 'D3', 'D4'].map((ref) => [ref, at.get(ref)]));
    },
    save,
    async saved() {
      const copy = await save();
      if (!copy.ok) throw new Error(copy.failure);
      const chunks: Uint8Array[] = [];
      for await (const chunk of copy.value.chunks) chunks.push(chunk.slice());
      return {
        bytes: new Uint8Array(Buffer.concat(chunks)),
        incomplete: copy.value.status.incomplete,
      };
    },
    async end() {
      await host.settle(access.dispose());
      await host.settle(host.supervisor.close());
      expect(f.authority.counters().activeDecisions).toBe(0);
    },
  };
}

type Session = Awaited<ReturnType<typeof start>>;
async function within(
  bytes: Uint8Array,
  check: (session: Session) => Promise<void>,
  operations = OPERATIONS
) {
  const session = await start(bytes, operations);
  try {
    await check(session);
  } finally {
    await session.end();
  }
}

const STORED = {
  B2: [2, 'stored', 'fresh'],
  D2: [10, 'stored', 'fresh'],
  D3: [21, 'stored', 'fresh'],
  D4: [31, 'stored', 'fresh'],
};

/** Nothing but an explicit request starts a run or gives a copy of the pending revision. */
async function staysPending(s: Session, mode: Mode) {
  const runs = s.runs();
  const before = await s.cells();
  await s.wait();
  expect(await s.calculate('automatic', mode)).toEqual({
    ok: false,
    failure: 'calculation-refused',
    stage: 'admission',
    calculation: 'automatic-not-approved',
  });
  // The workbook has no calcOnSave, so its default applies: calculate on save (18.2.2).
  expect(await s.save()).toMatchObject({
    ok: false,
    failure: 'calculation-required',
    offers: ['calculate-and-save', 'stale-save'],
  });
  expect(await s.save(true)).toMatchObject({
    ok: false,
    failure: 'calculation-required',
    offers: ['calculate-and-save'],
  });
  await s.wait();
  expect(s.runs()).toBe(runs);
  expect(await s.cells()).toEqual(before);
}

test('each variant changes only the stored mode, and the example accepts none', () => {
  const pinned = parts(connectedInput()!);
  expect(pinned.get(BOOK)).not.toContain('calcOnSave');
  for (const variant of AUTOMATIC) {
    const bytes = itemsIn(variant);
    expect(isConnectedInput(bytes)).toBe(false);
    const built = parts(bytes);
    expect(built.get(BOOK)).toContain(`<calcPr calcId="191029"${variant.stored}/>`);
    built.set(BOOK, pinned.get(BOOK)!);
    expect(built).toEqual(pinned);
  }
});

describe.each(VARIANTS)('Items with calculation mode: $name', (variant) => {
  const { mode } = variant;

  test('opening shows the stored total and calculates nothing', () =>
    within(itemsIn(variant), async (s) => {
      expect(s.summary).toMatchObject({
        calcMode: mode,
        evaluations: 0,
        workbookStale: false,
        staleSheets: 0,
      });
      await s.wait();
      expect(await s.cells()).toEqual(STORED);
      expect(s.runs()).toBe(0);
    }));

  test('an edit waits for an explicit calculation, and the next one reuses D3', () =>
    within(itemsIn(variant), async (s) => {
      await s.edit('B2', 4);
      expect(await s.cells()).toMatchObject({
        B2: [4, 'stored', 'fresh'],
        D2: [10, 'stored', 'stale'],
        D4: [31, 'stored', 'stale'],
      });
      await staysPending(s, mode);
      expect(await s.calculate('explicit', mode)).toMatchObject({
        ok: true,
        value: { counts: { current: 3, errors: 0, evaluations: 3, reused: 0 } },
      });
      expect(await s.cells()).toEqual({
        B2: [4, 'stored', 'fresh'],
        D2: [20, 'proven', 'fresh'],
        D3: [21, 'proven', 'fresh'],
        D4: [41, 'proven', 'fresh'],
      });

      // The second edit changes the inputs of D2 and D4 only.
      await s.edit('B2', 6);
      // A result of an older revision proves nothing now. The view gives the value in the file.
      expect(await s.cells()).toMatchObject({
        B2: [6, 'stored', 'fresh'],
        D2: [10, 'stored', 'stale'],
        D4: [31, 'stored', 'stale'],
      });
      await staysPending(s, mode);
      expect(await s.calculate('explicit', mode)).toMatchObject({
        ok: true,
        value: { counts: { current: 3, errors: 0, evaluations: 2, reused: 1 } },
      });
      expect(await s.cells()).toEqual({
        B2: [6, 'stored', 'fresh'],
        D2: [30, 'proven', 'fresh'],
        D3: [21, 'proven', 'fresh'],
        D4: [51, 'proven', 'fresh'],
      });
      expect(s.runs()).toBe(2);
    }));

  test('the saved copy has the input, the results and the original mode, and opens as saved', () =>
    within(itemsIn(variant), async (s) => {
      await s.edit('B2', 4);
      await s.calculate('explicit', mode);
      const { bytes, incomplete } = await s.saved();
      expect(incomplete).toBe(false);
      const before = parts(itemsIn(variant));
      const after = parts(bytes);
      const sheet = after.get(SHEET)!;
      expect(sheet).toContain('<c r="B2"><v>4</v></c>');
      expect(sheet).toContain('<f>B2*C2</f><v>20</v>');
      expect(sheet).toContain('<f>B3*C3</f><v>21</v>');
      expect(sheet).toContain('<f>SUM(D2:D3)</f><v>41</v>');
      expect(after.get(BOOK)).toBe(before.get(BOOK)!);
      await within(bytes, async (reopened) => {
        expect(reopened.summary.calcMode).toBe(mode);
        expect(await reopened.cells()).toEqual({
          B2: [4, 'stored', 'fresh'],
          D2: [20, 'stored', 'fresh'],
          D3: [21, 'stored', 'fresh'],
          D4: [41, 'stored', 'fresh'],
        });
        expect(reopened.runs()).toBe(0);
      });
    }));

  test('the connected host names the mode of the file in an explicit request, and only then', () =>
    within(itemsIn(variant), async (s) => {
      expect((await s.edit('B2', 4)).calcMode).toBe(mode);
      const c = s.connect();
      try {
        await c.open();
        await s.wait();
        // Opening, connecting and waiting ask for nothing, in automatic mode too.
        expect(c.requests).toEqual([]);
        expect(s.runs()).toBe(0);
        expect(await c.calculate()).toEqual(['queued', 'calculating', 'current']);
        expect(c.requests).toEqual([
          { revision: 2, job: 'explicit', mode, scope: { kind: 'workbook' } },
        ]);
        expect(s.runs()).toBe(1);
      } finally {
        await c.close();
      }
    }));

  // The writer compares the mode of the request with the mode in the file. A host that always
  // sends `manual` cannot calculate a workbook in automatic mode, even on request.
  test('an explicit request with the other mode is refused and publishes nothing', () =>
    within(itemsIn(variant), async (s) => {
      await s.edit('B2', 4);
      const pending = await s.cells();
      expect(await s.calculate('explicit', mode === 'auto' ? 'manual' : 'auto')).toEqual({
        ok: false,
        failure: 'calculation-refused',
        stage: 'execution',
        calculation: 'mode-changed',
      });
      expect(await s.cells()).toEqual(pending);
      expect(await s.calculate('explicit', mode)).toMatchObject({ ok: true });
      expect(await s.cells()).toMatchObject({ D4: [41, 'proven', 'fresh'] });
    }));
});

test('a workbook with no x:calcPr is automatic, after an edit too', () =>
  within(itemsWith(''), async (s) => {
    expect(s.summary.calcMode).toBe('auto');
    expect((await s.edit('B2', 4)).calcMode).toBe('auto');
    expect(await s.calculate('explicit', 'auto')).toMatchObject({ ok: true });
    expect(await s.cells()).toMatchObject({ D4: [41, 'proven', 'fresh'] });
  }));

describe.each([
  // `ST_CalcMode` is an `xsd:string` enumeration: case and white space count (18.18.4).
  ['another case', '<calcPr calcMode="Manual"/>', ['mode-unknown']],
  ['white space', '<calcPr calcMode=" auto "/>', ['mode-unknown']],
  ['no text', '<calcPr calcMode=""/>', ['mode-unknown']],
  ['a word outside the type', '<calcPr calcMode="semiautomatic"/>', ['mode-unknown']],
  ['branches that disagree', branches(' calcMode="auto"', ' calcMode="manual"'), ['mode-unknown']],
  ['a branch without the mode', branches('', ' calcMode="manual"'), ['mode-unknown']],
  // Equal branches pass the mode check of the writer. The run then refuses their placement.
  [
    'branches that agree',
    branches(' calcMode="auto"', ' calcMode="auto"'),
    ['mode-changed', 'settings-conflict'],
  ],
])('Items with an unsupported calculation mode: %s', (_name, calcPr, codes) => {
  test('opens for reads, connects to no host, and every request is refused', () =>
    within(itemsWith(calcPr), async (s) => {
      expect(s.summary.calcMode).toBeNull();
      expect(await s.cells()).toEqual(STORED);
      expect(() => s.connect()).toThrow('connected calculation mode');
      expect((await s.edit('B2', 4)).calcMode).toBeNull();
      const pending = await s.cells();
      for (const mode of ['manual', 'auto', 'autoNoTable'] as const)
        expect(await s.calculate('explicit', mode)).toEqual({
          ok: false,
          failure: 'calculation-refused',
          stage: 'execution',
          calculation: expect.stringMatching(new RegExp(`^(${codes.join('|')})$`)),
        });
      expect(await s.cells()).toEqual(pending);
    }));
});

describe('the mode grants nothing', () => {
  test('a session without the calculate operation is refused before the worker', () =>
    within(
      itemsIn(AUTOMATIC[0]!),
      async (s) => {
        expect(s.summary.calcMode).toBe('auto');
        await s.edit('B2', 4);
        expect(await s.calculate('explicit', 'auto')).toMatchObject({
          ok: false,
          stage: 'admission',
        });
        const c = s.connect();
        try {
          await c.open();
          expect((await c.calculate()).at(-1)).toMatch(/^failed:/);
        } finally {
          await c.close();
        }
        expect(s.runs()).toBe(0);
      },
      ['workbook.read', 'workbook.edit']
    ));

  test('an open without the read operation gives no summary', async () => {
    await expect(start(itemsIn(MANUAL), ['workbook.edit'])).rejects.toThrow('operation');
  });
});
