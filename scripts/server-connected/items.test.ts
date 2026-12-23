// The workbook of the connected example: its pin, its view flags, and the copy that the writer
// saves after an edit and a calculation. No worker process, socket or browser runs. The expected
// values are written here. The checks read the stored parts and calculate nothing again.
import { afterEach, expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import {
  ManualScheduler,
  opened,
} from '../../packages/core/src/editor/connection/__tests__/harness';
import { mountConnected } from '../../packages/core/src/editor/__tests__/connected-mount';
import {
  connectEditor,
  type ClientMessage,
  type XlsxEditorInstance,
} from '../../packages/core/src/editor/index';
import { readZip } from '../../packages/ooxml-core/src/zip';
import { fixture } from '../../packages/server/src/authority/__tests__/support';
import { calculationWriterHost } from '../../packages/server/src/supervisor/__tests__/calculation-writer-host';
import { editCommand, input } from '../../packages/server/src/supervisor/__tests__/writer-host';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits';
import { readQuantityInput } from '../server-quantity/fixture';
import { CONNECTED_INPUT, buildConnectedInput, connectedInput, isConnectedInput } from './items';

const SHEET = '/xl/worksheets/sheet1.xml';
const SHOWN = 'showGridLines="1" showRowColHeaders="1"';
const PRINTED = 'gridLines="1" headings="1"';

function parts(bytes: Uint8Array): Map<string, string> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  return new Map([...zip.entries].map(([name, data]) => [name, new TextDecoder().decode(data)]));
}

/** The committed item workbook, which hides the headings and gridlines. */
const committed = () =>
  readQuantityInput(
    fileURLToPath(new URL('../../fixtures/items/items-manual.xlsx', import.meta.url))
  )!;

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const viewer of viewers.splice(0)) viewer.destroy();
});

test('only the pinned workbook is accepted, and each call gives a new copy', () => {
  const bytes = connectedInput()!;
  expect(isConnectedInput(bytes)).toBe(true);
  bytes[bytes.length - 1]! ^= 1;
  expect(isConnectedInput(bytes)).toBe(false);
  expect(isConnectedInput(connectedInput())).toBe(true);
  expect(isConnectedInput(committed())).toBe(false);
  expect(isConnectedInput(new Uint8Array(CONNECTED_INPUT.maxBytes + 1))).toBe(false);
  expect(isConnectedInput([...connectedInput()!])).toBe(false);
});

// The test runner uses UTC. A host can use another time zone, so each build has its own process.
test.each(['UTC', 'Pacific/Kiritimati', 'America/Los_Angeles', 'Asia/Kolkata'])(
  'the build has the pinned digest in %s',
  (TZ) => {
    const module = fileURLToPath(new URL('./items.ts', import.meta.url));
    const script = `
      import { createHash } from 'node:crypto';
      import { buildConnectedInput } from ${JSON.stringify(module)};
      const digest = createHash('sha256').update(buildConnectedInput()).digest('hex');
      process.stdout.write(new Date(0).getTimezoneOffset() + ' ' + digest);
    `;
    const [offset, digest] = execFileSync(process.execPath, ['-e', script], {
      env: { ...process.env, TZ },
      encoding: 'utf8',
    }).split(' ');
    expect(offset === '0').toBe(TZ === 'UTC');
    expect(digest).toBe(CONNECTED_INPUT.sha256);
  }
);

test('only the view and print flags differ from the committed workbook', () => {
  const built = parts(buildConnectedInput());
  const sheet = built.get(SHEET)!;
  expect(sheet).toContain(SHOWN);
  expect(sheet).toContain(PRINTED);
  expect(sheet).toContain('<c r="D4"><f>SUM(D2:D3)</f><v>31</v></c>');
  expect(built.get('/xl/workbook.xml')).toContain('calcMode="manual"');
  built.set(
    SHEET,
    sheet.replace(SHOWN, SHOWN.replaceAll('1', '0')).replace(PRINTED, PRINTED.replaceAll('1', '0'))
  );
  expect(built).toEqual(parts(committed()));
});

test('the editor shows the headings, and the session refuses each heading command', async () => {
  const { viewer, scroller } = await mountConnected(viewers, connectedInput()!);
  const heads = (axis: string) => scroller.querySelector(`.xlsx-${axis}-heads`)?.textContent ?? '';
  expect(heads('column')).toContain('ABCD');
  expect(heads('row')).toContain('1234');
  const sent: ClientMessage[] = [];
  const made = connectEditor(viewer, {
    transport: { send: (message) => sent.push(message) },
    scheduler: new ManualScheduler(),
  });
  if (!made.ok) throw new Error(made.code);
  made.connection.receive(opened(1));
  const { revision } = viewer.snapshot();
  const before = sent.length;
  for (const run of [
    () => viewer.setColumnWidth(1, 1, 20),
    () => viewer.setRowHeight(1, 1, 30),
    () => viewer.insertRows(),
    () => viewer.deleteColumns(),
  ])
    expect(run()).toMatchObject({ ok: false, refusal: { detail: 'connected-unsupported' } });
  expect(sent).toHaveLength(before);
  expect(viewer.snapshot().revision).toBe(revision);
});

test('the saved copy keeps the view and holds the new total of 41', async () => {
  const host = calculationWriterHost({
    extra: (writer) => ({ calculate: (context) => writer.calculate(context) }),
  });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, host.supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.read', 'workbook.edit', 'workbook.calculate', 'output.deliver'],
  });
  const open = await host.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(connectedInput()!),
    })
  );
  if (!open.ok) throw new Error(open.failure);
  const { handle, revision } = open.value;
  const edit = editCommand({
    generation: handle.generation,
    requestId: 1,
    baseRevision: revision,
    sheet: 'Items',
    cells: [['B2', 4]],
  });
  const written = await host.settle(access.write(handle, token, edit));
  if (!written.ok) throw new Error(written.failure);
  const at = written.value.revision;
  const run = await host.settle(
    access.calculate(handle, token, {
      revision: at,
      job: 'explicit',
      mode: 'manual',
      scope: { kind: 'workbook' },
    })
  );
  expect(run).toMatchObject({ ok: true, value: { counts: { current: 3, errors: 0 } } });
  const saved = await host.settle(
    access.save(handle, token, {
      kind: 'plain',
      unattended: false,
      revision: at,
      // The save slot of the test host. The live session keeps its bound of 64 KiB.
      maxOutputBytes: 4096,
      signal: new AbortController().signal,
    })
  );
  if (!saved.ok) throw new Error(saved.failure);
  expect(saved.value.status.incomplete).toBe(false);
  const chunks: Uint8Array[] = [];
  for await (const chunk of saved.value.chunks) chunks.push(chunk.slice());
  const after = parts(new Uint8Array(Buffer.concat(chunks)));
  const before = parts(connectedInput()!);
  // Only B2 and the results of D2 and D4 change. The view and print flags stay. The writer uses
  // the short form of the empty x:sheetView.
  before.set(
    SHEET,
    before
      .get(SHEET)!
      .replace('></sheetView>', '/>')
      .replace('<c r="B2"><v>2</v></c>', '<c r="B2"><v>4</v></c>')
      .replace('<f>B2*C2</f><v>10</v>', '<f>B2*C2</f><v>20</v>')
      .replace('<f>SUM(D2:D3)</f><v>31</v>', '<f>SUM(D2:D3)</f><v>41</v>')
  );
  expect(after.get(SHEET)).toBe(before.get(SHEET)!);
  expect([...after.keys()].sort()).toEqual([...before.keys()].sort());
  await host.settle(access.dispose());
  await host.settle(host.supervisor.close());
  expect(f.authority.counters().activeDecisions).toBe(0);
});
