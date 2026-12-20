// A fresh process hosts one adapter. Capture real dialog reads, including
// warm lookups. Only the small generated workbook has instrumented maps.
import { spyOn } from 'bun:test';
import * as format from '@xlsx-editor.dev/core/editor';
import * as cells from '../../../../packages/core/src/store/store/cells.ts';
import { sheetIndex, styleLists, xmlPartOf } from '../../../../packages/core/src/store/index.ts';
import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import { countProperty } from '../connection-reads/case.ts';
import { book } from './book.ts';
import { mount, openDialog, settle, dialogState } from '../cell-text/probe.ts';
import type { Host } from '../cell-text/subjects.ts';

async function observe(host: Host, array: boolean, decimal: 3 | 4) {
  const root = await mount(host, book(array, decimal));
  if (!root) throw new Error('mount');
  const e = root.editor()!;
  const binding = format.connectEditor(e, { transport: { send() {} } });
  if (!binding.ok || !e.enterValue('9', { row: 2, col: 1 }).ok) throw new Error('pending');
  await settle(e);
  const target = editingOf(e)?.target;
  const part = target && xmlPartOf(target.pkg, target.entry.partName);
  if (!target || !part) throw new Error('part');
  const original = format.previewNumberFormat;
  const list = format.workbookNumberFormatCodes;
  const intersects = cells.arrayFormulaIn;
  let reader: 'preview' | 'list' | null = null;
  let active = true;
  const hits = { sheet: 0, array: 0, styles: 0, list: 0 };
  const idle = { preview: 0, list: 0 };
  const restoreCells = countProperty(sheetIndex(part), 'cells', () => {
    if (reader === 'preview') hits.sheet++;
  });
  const restoreStyles = countProperty(styleLists(target.pkg, target.index), 'numFmts', () => {
    if (reader === 'preview') hits.styles++;
    if (reader === 'list') hits.list++;
  });
  const a = spyOn(cells, 'arrayFormulaIn').mockImplementation((p, ...args) => {
    if (reader === 'preview' && p === part) hits.array++;
    return intersects(p, ...args);
  });
  const previews = spyOn(format, 'previewNumberFormat').mockImplementation((editor, code) => {
    if (!active) idle.preview++;
    reader = 'preview';
    try {
      return original(editor, code);
    } finally {
      reader = null;
    }
  });
  const codes = spyOn(format, 'workbookNumberFormatCodes').mockImplementation((editor) => {
    if (!active) idle.list++;
    reader = 'list';
    try {
      return list(editor);
    } finally {
      reader = null;
    }
  });
  try {
    if (!(await openDialog(e, 1))) throw new Error('closed');
    const listed = document.querySelector<HTMLSelectElement>('.xlsx-dialog__list')!;
    const before = dialogState();
    const code = listed.options[0]!.value;
    listed.value = code;
    listed.dispatchEvent(new Event('change', { bubbles: true }));
    await settle(e);
    const opened = { before, after: dialogState(), code, hits: { ...hits } };
    // A harness fault repeats both readers before closure, without sending an edit.
    format.previewNumberFormat(e, code);
    format.workbookNumberFormatCodes(e);
    const repeated = { ...hits };
    binding.connection.disconnect();
    const loaded = await e.load(book(!array, decimal === 3 ? 4 : 3));
    if (loaded.status !== 'ready') throw new Error('replacement');
    await settle(e);
    active = false;
    if (!e.select({ row: 2, col: 0 })) throw new Error('selection');
    await settle(e);
    const closed = { ...dialogState(), idle: { ...idle } };
    format.previewNumberFormat(e, code);
    format.workbookNumberFormatCodes(e);
    return { opened, closed, repeated, extra: { ...idle } };
  } finally {
    previews.mockRestore();
    codes.mockRestore();
    a.mockRestore();
    restoreStyles();
    restoreCells();
    root.unmount();
    document.body.replaceChildren();
  }
}

if (import.meta.main) {
  const host = process.argv[2];
  if (host !== 'react' && host !== 'vue') throw new Error('host');
  const data: Awaited<ReturnType<typeof observe>>[] = [];
  for (const array of [true, false])
    for (const decimal of [3, 4] as const) data.push(await observe(host, array, decimal));
  await new Promise((resolve) =>
    process.stdout.write(JSON.stringify(data) + '\n', () => resolve(null))
  );
  process.exit(0);
}
