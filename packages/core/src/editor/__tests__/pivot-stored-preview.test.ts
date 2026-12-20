// The stored output of a pivot table in the editor (change `workbook-pivot-tables`, task 1.4;
// requirement "Stored preview", scenario "Missing cache records"): the grid shows the stored
// cells through the same layout and paint as every cell, with no fetch, no refresh, and no
// calculation. A refresh preference in the file starts nothing, and a save keeps every part.

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { readZip } from '@eigenpal/ooxml-core';
import {
  PIVOT_REPORT_CASES,
  type PivotReportCase,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';
import { pivotWorkTestRecorder } from '../../store/pivot/pivot-work.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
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

let viewers: XlsxEditorInstance[] = [];
const realFetch = globalThis.fetch;
let requests = 0;
beforeEach(() => {
  requests = 0;
  globalThis.fetch = (() => {
    requests += 1;
    return Promise.reject(new Error('no network'));
  }) as unknown as typeof fetch;
});
afterEach(() => {
  globalThis.fetch = realFetch;
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function mount(bytes: Uint8Array) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(bytes);
  flushEditor(viewer);
  return { viewer, host };
}

const zipEntries = (bytes: Uint8Array) => {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return zip.entries;
};

/** The worked case output of report `Sales` (design, "Local acceptance"), by cell. */
const SALES_CELLS: readonly [string, string][] = [
  ['A5', 'East'],
  ['B5', '10'],
  ['C5', '30'],
  ['D5', '40'],
  ['A6', 'West'],
  ['B6', '20'],
  ['D7', '60'],
];

describe('stored pivot table output in the editor', () => {
  for (const name of ['missing-records', 'external', 'refresh-on-open'] as PivotReportCase[])
    test(`${name}: the grid shows the stored cells, with no request and no stale mark`, async () => {
      const work = pivotWorkTestRecorder();
      work.reset();
      const bytes = PIVOT_REPORT_CASES[name]();
      const { viewer, host } = await mount(bytes);
      expect(viewer.setActiveSheet(1)).toBe(true);
      flushEditor(viewer);
      for (const [ref, text] of SALES_CELLS) {
        const cell = host.querySelector(`[data-cell="${ref}"]`);
        expect(cell?.textContent).toContain(text);
        expect(cell?.hasAttribute('data-stale')).toBe(false);
      }
      // The missing West/B combination stays empty: nothing infers it.
      expect(host.querySelector('[data-cell="C6"]')?.textContent ?? '').toBe('');
      expect(viewer.snapshot().stale).toBe(false);
      expect(requests).toBe(0);
      // Opening the workbook reads no records: nothing regroups or refreshes the cache.
      expect(work.snapshot().recordsPartsRead).toBe(0);
      // A save with no edit keeps every pivot and connection part byte for byte.
      const saved = zipEntries(viewer.save()!);
      for (const [part, data] of zipEntries(bytes))
        if (/pivot|connections/.test(part)) expect(saved.get(part)).toEqual(data);
    });
});
