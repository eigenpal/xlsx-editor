// Check the layout of status messages at desktop, tablet and phone widths. The editor
// supplies the text, priority and order. A second full message must fit on its own line
// when the strip wraps. Directly after the grid, the strip keeps one height for every message. The
// start of a refusal and of each other full message shows there, and so does the first sentence of
// each warning about old results or the connection, with the button that core shows and with no
// button. The connected paste tests check the workbook transitions.

import type { Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { escapeXml } from '@eigenpal/ooxml-core';
import { statusSlice, statusView } from '../packages/core/src/editor/chrome-status.ts';
import { EMPTY_SNAPSHOT } from '../packages/core/src/editor/editor-model.ts';
import { englishText } from '../packages/core/src/editor/english.ts';
import { markCut } from '../packages/core/src/editor/strip-details.ts';

const CSS = join(import.meta.dir, '../packages/core/src/styles/editor.css');
const WIDTHS = [1280, 950, 620, 390];
/**
 * The widths of the strip directly after the grid: both sides of each limit in the stylesheet, two
 * phones, and a window of 1280 pixels at a zoom of 200% (640), 300% (427), and 400% (320).
 */
const KEPT_WIDTHS = [1280, 950, 900, 899, 640, 600, 599, 427, 390, 320];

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
/** A refused paste: its text is the longest one that the outcome of an edit gives. */
const REFUSED_PASTE: Partial<Slice> = {
  refusedEdits: {
    cells: 24,
    first: { sheet: 'Waste log for the north region', ref: 'A4' },
    steps: 1,
    advice: 'fewer',
    repeated: false,
  },
};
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
  'refused edits': {
    slice: { ...PASTED, ...REFUSED_PASTE },
    full: 'refused',
    shown: ['refused', 'pasteBelowTable', 'conditionalHidden'],
  },
  'refused edits, a replaced formula and pasted data below the table': {
    slice: { ...PASTED, ...REFUSED_PASTE, ...REPLACED, connectionNotice: 'waiting' },
    full: 'refused',
    shown: ['refused', 'connection', 'pasteBelowTable', 'formulaReplaced', 'conditionalHidden'],
  },
  'refused edits, text that is not a number and pasted data below the table': {
    slice: { ...PASTED, ...REFUSED_PASTE, textEntry: TEXT, connectionNotice: 'waiting' },
    full: 'refused',
    shown: ['refused', 'connection', 'pasteBelowTable', 'textEntry', 'conditionalHidden'],
  },
  'refused edits and must reconnect': {
    slice: { ...PASTED, ...REFUSED_PASTE, pasteBelowTable: null, connectionNotice: 'retry' },
    full: 'connection',
    shown: ['refused', 'connection', 'conditionalHidden'],
  },
};

/** A refusal of two lines or more at phone width, and one that is longer than the widest strip. */
const REFUSED = { code: 'cell-alternate-content', subject: 'B4' } as const;
const LONG_REFUSED = { code: 'structure-blocked', subject: 'W'.repeat(64) } as const;
const EVERY: Partial<Slice> = {
  ...PASTED,
  ...REPLACED,
  textEntry: LONG_TEXT,
  protected: true,
  resultsWithheld: false,
  stale: true,
};
/**
 * More cases for the strip directly after the grid: the slice, and the number of its warnings.
 * `fits` has the widths where every full text shows, so no button shows. `full` has the widths where
 * the button shows for the short text of another notice only, so each warning keeps its full text.
 */
const KEPT_CASES: Record<
  string,
  { slice: Partial<Slice>; warnings: number; fits?: readonly number[]; full?: readonly number[] }
> = {
  'old results': { slice: { status: 'ready', stale: true }, warnings: 1, fits: [1280, 950] },
  'old results on a protected sheet': {
    slice: { status: 'ready', stale: true, protected: true },
    warnings: 1,
    full: [1280],
  },
  'old results and a refusal': {
    slice: { status: 'ready', stale: true, refusal: REFUSED },
    warnings: 1,
  },
  'old results and a long refusal': {
    slice: { status: 'ready', stale: true, refusal: LONG_REFUSED },
    warnings: 1,
  },
  'must reconnect after a short refusal': {
    slice: {
      status: 'ready',
      resultsWithheld: true,
      connectionNotice: 'retry',
      refusal: { code: 'bad-value' },
    },
    warnings: 1,
    fits: [1280, 950, 900, 899, 640, 600, 599],
  },
  'offline after a short refusal': {
    slice: {
      status: 'ready',
      resultsWithheld: true,
      connectionNotice: 'offline',
      refusal: { code: 'bad-value' },
    },
    warnings: 1,
    fits: [1280, 950, 900, 899, 640, 600, 599, 427, 390],
  },
  'must reconnect after a long refusal': {
    slice: {
      status: 'ready',
      resultsWithheld: true,
      connectionNotice: 'retry',
      refusal: LONG_REFUSED,
    },
    warnings: 1,
  },
  'must reconnect, with old results': {
    slice: { status: 'ready', resultsWithheld: false, stale: true, connectionNotice: 'retry' },
    warnings: 2,
  },
  'must reconnect, with old results and a long refusal': {
    slice: {
      status: 'ready',
      resultsWithheld: false,
      stale: true,
      connectionNotice: 'retry',
      refusal: LONG_REFUSED,
    },
    warnings: 2,
  },
  'calculation stopped, with every other notice': {
    slice: { ...EVERY, connectionNotice: 'cancelled' },
    warnings: 2,
  },
  'must reconnect, with every other notice and a long refusal': {
    slice: { ...EVERY, connectionNotice: 'retry', refusal: LONG_REFUSED },
    warnings: 2,
  },
  'old results, with every other notice and a long refusal': {
    slice: { ...EVERY, refusal: LONG_REFUSED },
    warnings: 1,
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
      `<div class="xlsx-notice" role="status" ${attrs}${n.short ? ' data-short=""' : ''}` +
      `${n.pinned ? ` data-pinned="${n.id}"` : ''}>` +
      `<span class="xlsx-notice-full">${escapeXml(n.text)}</span>` +
      `<span class="xlsx-notice-brief" aria-hidden="true">${escapeXml(n.brief)}</span></div>`
    );
  });
  const refusal = view.refusal ? `<div class="xlsx-refusal">${escapeXml(view.refusal)}</div>` : '';
  return (
    '<div class="xlsx-editor xlsx-editor-viewport">' +
    `<div class="xlsx-status-strip">${refusal}${notices.join('')}` +
    '<button class="xlsx-status-more" hidden></button></div></div>'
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

/**
 * What a reader does not see in the strip directly after the grid of `page`: the first 25 characters
 * of a refusal and of each full text, and the first sentence of each warning.
 * `verify-demo-status-strip.ts` asks the same of the strip of a demo.
 */
export function hiddenMessages(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const strip = document.querySelector<HTMLElement>('.xlsx-status-strip')!;
    const more = strip.querySelector<HTMLElement>('.xlsx-status-more');
    const outer = strip.getBoundingClientRect();
    const button = more && !more.hidden ? more.getBoundingClientRect().width : 0;
    const hidden: string[] = [];
    for (const el of strip.querySelectorAll<HTMLElement>('.xlsx-refusal, .xlsx-notice')) {
      if (el.textContent === '') continue;
      const pinned = el.hasAttribute('data-pinned');
      const brief = el.querySelector<HTMLElement>('.xlsx-notice-brief');
      const short = !!brief && getComputedStyle(brief).display !== 'none';
      // A short text of another notice can be out of view: the button shows it.
      if (short && !pinned) continue;
      const text = short ? brief : (el.querySelector('.xlsx-notice-full') ?? el);
      const node = document.createTreeWalker(text, NodeFilter.SHOW_TEXT).nextNode()!;
      const all = node.nodeValue!;
      const range = document.createRange();
      range.setStart(node, 0);
      const end =
        pinned && short
          ? all.length
          : pinned
            ? all.indexOf('.') + 1 || all.length
            : Math.min(25, all.length);
      range.setEnd(node, end);
      const box = el.getBoundingClientRect();
      const style = getComputedStyle(el);
      // The mark of a cut line covers the last characters before the padding.
      const mark = el.scrollWidth > el.clientWidth + 1 ? parseFloat(style.fontSize) : 0;
      const room = {
        left: Math.max(box.left, outer.left),
        right: Math.min(box.right - parseFloat(style.paddingRight) - mark, outer.right - button),
        top: Math.max(box.top, outer.top),
        bottom: Math.min(box.bottom, outer.bottom),
      };
      const rects = [...range.getClientRects()];
      const seen = rects.every(
        (r) =>
          r.left >= room.left - 1 &&
          r.right <= room.right + 1 &&
          r.top >= room.top - 1 &&
          r.bottom <= room.bottom + 1
      );
      if (rects.length === 0 || !seen) hidden.push(all.slice(0, end));
    }
    return hidden;
  });
}

/** The warnings of the strip that show their short text, or an end mark in place of their last words. */
const cutWarnings = (page: Page): Promise<string[]> =>
  page.$$eval('.xlsx-notice[data-pinned]', (warnings) =>
    warnings
      .filter((el) => {
        const brief = el.querySelector('.xlsx-notice-brief')!;
        return getComputedStyle(brief).display !== 'none' || el.scrollWidth > el.clientWidth + 1;
      })
      .map((el) => el.querySelector('.xlsx-notice-full')!.textContent!)
  );

/**
 * The warnings on one line that lose their last words while another notice still has room to give.
 * A lost part of a pixel already draws the end mark, so the widths are not rounded.
 */
const squeezedWarnings = (page: Page): Promise<string[]> =>
  page.$$eval('.xlsx-notice:not(:empty)', (notices) => {
    const room = (el: Element): number => {
      const { paddingLeft, paddingRight, borderLeftWidth } = getComputedStyle(el);
      const edges = [paddingLeft, paddingRight, borderLeftWidth].map(parseFloat);
      return edges.reduce((left, edge) => left - edge, el.getBoundingClientRect().width);
    };
    if (!notices.some((el) => !el.hasAttribute('data-pinned') && room(el) > 1)) return [];
    return notices
      .filter((el) => el.hasAttribute('data-pinned'))
      .map((el) => {
        const brief = el.querySelector('.xlsx-notice-brief')!;
        const short = getComputedStyle(brief).display !== 'none';
        return { el, text: short ? brief : el.querySelector('.xlsx-notice-full')! };
      })
      .filter(({ el, text }) => {
        const range = document.createRange();
        range.selectNodeContents(text);
        return range.getBoundingClientRect().width > room(el) + 0.05;
      })
      .map(({ text }) => text.textContent!);
  });

/** Puts an empty grid before the strip, so the strip keeps its height. */
const keepStrip = (page: Page) =>
  page.evaluate(() => {
    const grid = document.createElement('div');
    grid.className = 'xlsx-canvas';
    document.querySelector('.xlsx-status-strip')!.before(grid);
  });

/**
 * Checks the strip directly after the grid, as core shows it: with the button when a text is cut
 * or short, and else with no button. `fits` says that there must be no button, and `full` that the
 * button must show beside the full text of each warning.
 */
async function keptProblems(
  page: Page,
  width: number,
  warnings: number | null,
  fits: boolean,
  full: boolean
): Promise<string[]> {
  const problems: string[] = [];
  await keepStrip(page);
  const pinned = await page.locator('.xlsx-notice[data-pinned]').count();
  if (warnings !== null && pinned !== warnings)
    problems.push(`expected ${warnings} warnings and found ${pinned}`);
  const cut = await page.$eval<boolean, HTMLElement>('.xlsx-status-strip', markCut);
  if (cut && fits) problems.push('a text is cut');
  if (!cut && full) problems.push('no button shows for a short text');
  const height = await page.$eval<number, boolean, HTMLElement>(
    '.xlsx-status-strip',
    (strip, on) => {
      strip.querySelector<HTMLElement>('.xlsx-status-more')!.hidden = !on;
      return strip.getBoundingClientRect().height;
    },
    cut
  );
  const when = `after the grid, with ${cut ? 'the' : 'no'} button`;
  const want = width < 900 ? 47 : 29;
  if (height !== want) problems.push(`${when}, the strip is ${height} px high, not ${want}`);
  if (width >= 900)
    for (const text of await squeezedWarnings(page))
      problems.push(`${when}, a warning gives its room before another notice: "${text}"`);
  if (fits || full)
    for (const text of await cutWarnings(page))
      problems.push(`${when}, the full warning does not show: "${text}"`);
  for (const text of await hiddenMessages(page))
    problems.push(`${when}, a reader does not see "${text}"`);
  return problems;
}

export async function verifyNoticeLayout(page: Page): Promise<void> {
  const css = readFileSync(CSS, 'utf8');
  const show = async (width: number, slice: Partial<Slice>) => {
    await page.setViewportSize({ width, height: 800 });
    await page.setContent(`<!doctype html><style>body{margin:0}${css}</style>${stripHtml(slice)}`);
  };
  const check = (name: string, width: number, problems: readonly string[]) => {
    if (problems.length) throw new Error(`${name}, ${width} px, ${problems.join(', ')}`);
  };
  for (const width of WIDTHS)
    for (const [name, { slice, full, shown: order }] of Object.entries(CASES)) {
      await show(width, slice);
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
      check(name, width, problems);
    }
  for (const width of KEPT_WIDTHS) {
    for (const [name, { slice }] of Object.entries(CASES)) {
      await show(width, slice);
      check(name, width, await keptProblems(page, width, null, false, false));
    }
    for (const [name, { slice, warnings, fits = [], full = [] }] of Object.entries(KEPT_CASES)) {
      await show(width, slice);
      const [fit, whole] = [fits.includes(width), full.includes(width)];
      check(name, width, await keptProblems(page, width, warnings, fit, whole));
    }
  }
}
