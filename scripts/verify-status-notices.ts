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
/** Each case, with the notice that shows its full text, and the number of notices if not three. */
const CASES: Record<string, { slice: Partial<Slice>; full: string; count?: number }> = {
  'calculation needed': {
    slice: { ...PASTED, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
  },
  'must reconnect': { slice: { ...PASTED, connectionNotice: 'retry' }, full: 'connection' },
  'must reconnect after a refusal': {
    slice: { ...PASTED, connectionNotice: 'retry', refusal: { code: 'bad-value' } },
    full: 'connection',
  },
  'replaced formula': {
    slice: { ...PASTED, ...REPLACED, pasteBelowTable: null, connectionNotice: 'stale' },
    full: 'formulaReplaced',
  },
  'replaced formula and pasted data below the table': {
    slice: { ...PASTED, ...REPLACED, connectionNotice: 'stale' },
    full: 'pasteBelowTable',
    count: 4,
  },
  'offline after both': {
    slice: { ...PASTED, ...REPLACED, replacedCanUndo: false, connectionNotice: 'offline' },
    full: 'connection',
    count: 4,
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
    for (const [name, { slice, full, count = 3 }] of Object.entries(CASES)) {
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
        ...(n.short && n.lines !== 1 ? [`${n.id} takes ${n.lines} lines`] : []),
      ]);
      if (shown.length !== count)
        problems.push(`Expected ${count} notices and found ${shown.length}`);
      if (problems.length) throw new Error(`${name}, ${width} px, ${problems.join(', ')}`);
    }
}
