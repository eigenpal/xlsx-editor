/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save header counts each value of the plan that the file does not hold (server task 2.4;
// design section 5): one that no cell can hold, and one whose cell write core refused, such as a
// cell (`x:c`, CT_Cell, ECMA-376 Part 1, 18.3.1.4) whose `x:v` (ST_Xstring, 18.3.1.96) holds markup
// compatibility content. Such a cell keeps its prior cache and markup.
import { expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { replayBody } from '../../supervisor/replay-body';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import {
  calculate,
  edit,
  ledgerOf,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import type { SuppliedResult } from '../../workbook-results/types';
import { SAVE_HEADER_BYTES, decodeSaveHeader, encodeSaveCommand } from '../../workbook-wire/save';
import type { WriterHandlers } from '../handlers';
import { GEN_HEX, Supervisor, command } from './harness';
import { openForSave } from './open-for-save';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const note = `<u:note xmlns:mc="${MC}" xmlns:u="urn:synthetic:test" mc:Ignorable="u">keep</u:note>`;
const book = (markup: boolean | 'cell') =>
  buildXlsx({
    sheets: [
      {
        name: 'Inputs',
        rows: row(1, [
          '<c r="A1"><v>2</v></c>',
          `<c r="B1"><f>A3+1</f><v>1${markup === true ? note : ''}</v>${markup === 'cell' ? note : ''}</c>`,
        ]),
      },
    ],
  });
const b1: SuppliedResult = {
  sheet: 'Inputs',
  row: 0,
  col: 1,
  formula: 'A3+1',
  result: { kind: 'number', value: 5 },
};

/** The header of a plain save of a session over `bytes` after one edit and one run. */
async function header(bytes: Uint8Array, value: SuppliedResult = b1) {
  const s = await Supervisor.create(bytes);
  await openForSave(s, { ledgerMade: (ledger) => void calculate(ledger, [value]) });
  const edited = await s.write(
    command(1, 1, {
      kind: 'edit',
      ops: [
        { op: 'setCellValue', sheet: 'Inputs', ref: 'A3', value: { type: 'number', value: 4 } },
      ],
    })
  );
  expect(edited.confirm).toMatchObject({ kind: 'confirmed' });
  const cmd = encodeSaveCommand({
    revision: 2,
    generation: GEN_HEX,
    writerToken: 7,
    maxOutputBytes: 64_000,
    kind: 'plain',
    unattended: false,
    calculated: false,
  });
  if (!cmd) throw new Error('command');
  const reply = await (s.worker as WriterHandlers).save({
    revision: 2,
    body: replayBody('job', new Uint8Array(28), [cmd]),
    signal: new AbortController().signal,
    limitBytes: SAVE_HEADER_BYTES + 64_000,
  });
  if (!reply.ok || reply.body instanceof Uint8Array) throw new Error('reply');
  const chunks: Uint8Array[] = [];
  for await (const chunk of reply.body.chunks) chunks.push(chunk);
  s.worker!.close();
  return decodeSaveHeader(chunks[0]!);
}

/** The same save, made directly. */
function direct(bytes: Uint8Array) {
  const w = writerOf(bytes);
  const l = ledgerOf(w);
  calculate(l, [b1]);
  edit(w, 'A3', { type: 'number', value: 4 });
  l.observe(w.view()!);
  calculate(l, [b1]);
  return saveWorkbookCopy(w, l, { kind: 'plain', unattended: false });
}

test('a refused cell write counts as uncached in the header', async () => {
  expect(direct(book(true))).toMatchObject({
    ok: true,
    uncached: [],
    refused: [{ sheet: 'Inputs', ref: 'B1', code: 'cell-alternate-content' }],
  });
  expect(await header(book(true))).toMatchObject({
    ok: true,
    incomplete: true,
    written: 0,
    uncached: 1,
  });
});

test('control: a written cell counts as no uncached value', async () => {
  expect(direct(book(false))).toMatchObject({ ok: true, uncached: [], refused: [] });
  expect(await header(book(false))).toMatchObject({
    ok: true,
    incomplete: false,
    written: 1,
    uncached: 0,
  });
});
test('a refused clear of an oversized result counts the value only once', async () => {
  for (const markup of [false, 'cell'] as const) {
    const value: SuppliedResult = { ...b1, result: { kind: 'string', text: 'a'.repeat(32768) } };
    expect(await header(book(markup), value)).toMatchObject({
      ok: true,
      incomplete: true,
      written: 0,
      uncached: 1,
    });
  }
});
