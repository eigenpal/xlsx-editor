// Check the layout of status messages at desktop, tablet and phone widths. The editor
// supplies the text, priority and order. A second full message must fit on its own line
// when the strip wraps. The connected paste tests check the workbook transitions.

import type { Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { escapeXml } from '@eigenpal/ooxml-core';
import { statusSlice, statusView } from '../packages/core/src/editor/chrome-status.ts';
import { EMPTY_SNAPSHOT } from '../packages/core/src/editor/editor-model.ts';
import { englishText } from '../packages/core/src/editor/english.ts';

const CSS = join(import.meta.dir, '../packages/core/src/styles/editor.css');
const WIDTHS = [1280, 950, 620, 390];

type Slice = ReturnType<typeof statusSlice>;
const PASTED: Partial<Slice> = {
  status: 'ready',
  resultsWithheld: true,
  pasteBelowTable: { table: 'WasteLog', range: 'A5:J29', count: 1 },
  conditionalHidden: true,
};
const REPLACED: Partial<Slice> = {
  replacedCount: 1,
  replacedRef: 'I26',
  replacedColumn: 'Waste cost',
  replacedCanUndo: true,
};
/** Text that looks like a number, in one paste with data below a table, and its longest form. */
const TEXT = { ref: 'B4', kind: 'number', others: 2, atLeast: false, again: false } as const;
const LONG_TEXT = { ...TEXT, ref: 'XFD1048576', others: 999, atLeast: true };
const FILTERED: Partial<Slice> = { filterTable: 'WasteLog', filterTables: 1 };
/** Each case, with the notices that show, in order, and the one that shows its full text. */
const CASES: Record<string, { slice: Partial<Slice>; full: string; shown: readonly string[] }> = {
  'pasted text that is not a number': {
    slice: { ...PASTED, textEntry: TEXT },
    full: 'pasteBelowTable',
    shown: ['pasteBelowTable', 'textEntry', 'conditionalHidden'],
  },
  'pasted text at the limit, calculation needed': {
    slice: { ...PASTED, textEntry: LONG_TEXT, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    shown: ['connection', 'pasteBelowTable', 'textEntry', 'conditionalHidden'],
  },
  'calculation needed': {
    slice: { ...PASTED, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    shown: ['connection', 'pasteBelowTable', 'conditionalHidden'],
  },
  'must reconnect': {
    slice: { ...PASTED, connectionNotice: 'retry' },
    full: 'connection',
    shown: ['connection', 'pasteBelowTable', 'conditionalHidden'],
  },
  'must reconnect after a refusal': {
    slice: { ...PASTED, connectionNotice: 'retry', refusal: { code: 'bad-value' } },
    full: 'connection',
    shown: ['connection', 'pasteBelowTable', 'conditionalHidden'],
  },
  'replaced formula': {
    slice: { ...PASTED, ...REPLACED, pasteBelowTable: null, connectionNotice: 'stale' },
    full: 'formulaReplaced',
    shown: ['connection', 'formulaReplaced', 'conditionalHidden'],
  },
  'replaced formula and pasted data below the table': {
    slice: { ...PASTED, ...REPLACED, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    shown: ['connection', 'pasteBelowTable', 'formulaReplaced', 'conditionalHidden'],
  },
  'text, a replaced formula and data below the table in one paste': {
    slice: { ...PASTED, ...REPLACED, textEntry: LONG_TEXT, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    shown: ['connection', 'pasteBelowTable', 'formulaReplaced', 'textEntry', 'conditionalHidden'],
  },
  'offline after both': {
    slice: { ...PASTED, ...REPLACED, replacedCanUndo: false, connectionNotice: 'offline' },
    full: 'connection',
    shown: ['connection', 'pasteBelowTable', 'formulaReplaced', 'conditionalHidden'],
  },
  'active filter on a protected sheet': {
    slice: { status: 'ready', ...FILTERED, protected: true, conditionalHidden: true },
    full: 'filter',
    shown: ['filter', 'protected', 'conditionalHidden'],
  },
  'results out of date with an active filter': {
    slice: { status: 'ready', ...FILTERED, stale: true, protected: true },
    full: 'stale',
    shown: ['stale', 'filter', 'protected'],
  },
  'edits of a filtered table': {
    slice: { ...PASTED, ...REPLACED, ...FILTERED, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    shown: ['connection', 'pasteBelowTable', 'formulaReplaced', 'filter', 'conditionalHidden'],
  },
};

/** The strip of `slice`, with the elements that the adapters render. */
function stripHtml(slice: Partial<Slice>): string {
  const view = statusView({ ...statusSlice(EMPTY_SNAPSHOT), ...slice }, false, englishText);
  if (view.kind !== 'strip') throw new Error(`the view is a ${view.kind}`);
  const notices = view.notices.map((n) => {
    const attrs = `data-id="${n.id}"${n.on && n.tone ? ` data-tone="${n.tone}"` : ''}`;
    if (!n.on) return `<div class="xlsx-notice" role="status" ${attrs}></div>`;
    return (
      `<div class="xlsx-notice" role="status" ${attrs}${n.short ? ' data-short=""' : ''}>` +
      `<span class="xlsx-notice-full">${escapeXml(n.text)}</span>` +
      `<span class="xlsx-notice-brief" aria-hidden="true">${escapeXml(n.brief)}</span></div>`
    );
  });
  const refusal = view.refusal ? `<div class="xlsx-refusal">${escapeXml(view.refusal)}</div>` : '';
  return (
    '<div class="xlsx-editor xlsx-editor-viewport">' +
    `<div class="xlsx-status-strip">${refusal}${notices.join('')}</div></div>`
  );
}

/** What the page lays out for each shown notice: its box, and the lines of its drawn text. */
function layout(page: Page) {
  return page.evaluate(() => {
    const strip = document.querySelector('.xlsx-status-strip')!.getBoundingClientRect();
    return [...document.querySelectorAll<HTMLElement>('.xlsx-notice:not(:empty)')].map((node) => {
      const short = node.hasAttribute('data-short');
      const text = node.querySelector(short ? '.xlsx-notice-brief' : '.xlsx-notice-full')!;
      const range = document.createRange();
      range.selectNodeContents(text);
      const lines = [...range.getClientRects()];
      const box = node.getBoundingClientRect();
      const inside = (r: DOMRect, outer: DOMRect) =>
        r.left >= outer.left - 1 &&
        r.right <= outer.right + 1 &&
        r.top >= outer.top - 1 &&
        r.bottom <= outer.bottom + 1;
      return {
        id: node.dataset.id!,
        short,
        lines: lines.length,
        cut: !inside(box, strip) || lines.length === 0 || !lines.every((r) => inside(r, box)),
      };
    });
  });
}

export async function verifyNoticeLayout(page: Page): Promise<void> {
  const css = readFileSync(CSS, 'utf8');
  for (const width of WIDTHS)
    for (const [name, { slice, full, shown: order }] of Object.entries(CASES)) {
      await page.setViewportSize({ width, height: 800 });
      await page.setContent(
        `<!doctype html><style>body{margin:0}${css}</style>${stripHtml(slice)}`
      );
      const shown = await layout(page);
      const problems = shown.flatMap((n) => [
        ...(n.cut ? [`${n.id} is cut`] : []),
        ...(n.short === (n.id === full)
          ? [`${n.id} shows its ${n.short ? 'short' : 'full'} text`]
          : []),
        // A short text takes one line. The text of a cell and a count can wrap at phone width.
        ...(n.short && n.lines > (n.id === 'textEntry' && width < 600 ? 2 : 1)
          ? [`${n.id} takes ${n.lines} lines`]
          : []),
      ]);
      const ids = shown.map((n) => n.id).join(', ');
      if (ids !== order.join(', '))
        problems.push(`expected the notices ${order.join(', ')} and found ${ids || 'none'}`);
      if (problems.length) throw new Error(`${name}, ${width} px, ${problems.join(', ')}`);
    }
}
