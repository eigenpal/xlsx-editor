/** @jsxImportSource react */
// The mounted editor in happy-dom (`bun run test:dom` preloads it) tells its listeners of the open
// edit before it goes, for a host that destroys the editor directly and for the unmount, which
// detaches the surface first: the `change` of the commit, with the workbook still open so that the
// listener saves it, or the `edit-dropped` refusal while an input method composes. Then the
// snapshot is the empty one. A load or a picked file that runs at the destroy opens nothing.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { cleanup, render, waitFor } from '@testing-library/react';
import {
  createXlsxEditor,
  emptySnapshotOf,
  openPickedWorkbook,
} from '@xlsx-editor.dev/core/editor';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type FontSource, type XlsxEditorInstance } from '../index.ts';

const fontsDir = join(
  dirname(
    Bun.resolveSync('@docx-editor.dev/fonts/package.json', join(import.meta.dir, '../../../core'))
  ),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

afterEach(cleanup);

/** One worksheet `name` with A1 = `value` (ECMA-376 Part 1, 18.2.19 `CT_Sheet`, 18.3.1.4 `CT_Cell`). */
const book = (name: string, value: number) =>
  buildXlsx({ sheets: [{ name, rows: row(1, [c('A1', value)]) }] });

async function open() {
  let viewer: XlsxEditorInstance | null = null;
  const view = render(
    <div style={{ height: 400 }}>
      <XlsxEditor document={book('Old', 1)} fonts={FONTS} onReady={(v) => (viewer = v)} />
    </div>
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  return { editor: viewer! as XlsxEditorInstance, unmount: () => view.unmount() };
}

/** What the listeners hear, and the bytes that a `change` listener saves for an edit. */
function listen(editor: XlsxEditorInstance) {
  const log: unknown[][] = [];
  const saved: Uint8Array[] = [];
  const read = () => {
    const s = editor.snapshot();
    return [s.status, s.activeCell?.content ?? null, s.revision];
  };
  editor.on('change', (change) => {
    log.push(['change', change, ...read()]);
    const bytes = change.source ? null : editor.save();
    if (bytes) saved.push(bytes);
  });
  editor.on('rejection', (r) => log.push(['rejection', r.code, ...read()]));
  return { log, saved };
}

async function cellA1(bytes: Uint8Array) {
  const s = await createXlsxEditor({ fonts: FONTS, translate: (k) => k }).load(bytes);
  return s.activeCell?.content ?? null;
}

describe('XlsxEditor: a destroy tells the last edit first', () => {
  for (const way of ['destroy', 'unmount'] as const) {
    test(`${way}: the change of the commit comes while the workbook is open`, async () => {
      const { editor, unmount } = await open();
      expect(editor.setEditText('7').ok).toBe(true);
      const { log, saved } = listen(editor);
      if (way === 'destroy') editor.destroy();
      else unmount();
      expect(log).toEqual([['change', { revision: 1 }, 'ready', '7', 1]]);
      expect(saved).toHaveLength(1);
      expect(await cellA1(saved[0]!)).toBe('7');
      expect(editor.snapshot()).toEqual(emptySnapshotOf('edit'));
    });

    test(`${way}: an edit that an input method composes is dropped with edit-dropped`, async () => {
      const { editor, unmount } = await open();
      expect(editor.setEditText('7', { composing: true }).ok).toBe(true);
      const { log, saved } = listen(editor);
      if (way === 'destroy') editor.destroy();
      else unmount();
      expect(log).toEqual([['rejection', 'edit-dropped', 'ready', '1', 0]]);
      expect(saved).toHaveLength(0);
      expect(editor.snapshot()).toEqual(emptySnapshotOf('edit'));
    });
  }

  for (const via of ['load', 'picked'] as const) {
    test(`${via}: a destroy at each step of the load opens nothing`, async () => {
      let loading = 0;
      for (let turns = 0; turns < 8; turns++) {
        const { editor, unmount } = await open();
        const bytes = book('Next', 2);
        const running = via === 'load' ? editor.load(bytes) : openPickedWorkbook(editor, bytes);
        for (let i = 0; i < turns; i++) await Promise.resolve();
        const before = editor.snapshot().status;
        if (before === 'loading') loading += 1;
        editor.destroy();
        const cleared = editor.snapshot();
        expect(cleared).toEqual(emptySnapshotOf('edit'));
        const answer = await running;
        if (before === 'loading') expect(answer).toBe(cleared);
        expect(editor.snapshot()).toBe(cleared);
        unmount();
      }
      expect(loading).toBeGreaterThanOrEqual(3);
    });
  }
});
