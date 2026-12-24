// The warnings of the strip directly after the grid (`data-pinned`, `editor.css`). A refused edit and
// a warning about old results or the connection show together at each width. The stored results stay
// as the file has them until an application calculates (`x:calcPr/@fullCalcOnLoad`, `CT_CalcPr`,
// ECMA-376 Part 1, 18.2.2), so a hidden warning would let a user trust an old value. The standard does
// not describe a status message. happy-dom lays nothing out: this file runs the cascade of the
// stylesheet at a width, and `scripts/verify-status-notices.ts` measures the real layout.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Window } from 'happy-dom';
import type { ConnectionNotice } from '../connection/types.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { EMPTY_SNAPSHOT } from '../editor-model.ts';
import { englishText } from '../english.ts';

const CSS = readFileSync(join(import.meta.dir, '../../styles/editor.css'), 'utf8');
type Slice = ReturnType<typeof statusSlice>;

/** The notices of `slice` that show, and whether each one is a warning that keeps its place. */
function pinnedOf(slice: Partial<Slice>): Record<string, boolean> {
  const view = statusView(
    { ...statusSlice(EMPTY_SNAPSHOT), status: 'ready', ...slice },
    false,
    englishText
  );
  if (view.kind !== 'strip') throw new Error(view.kind);
  return Object.fromEntries(view.notices.filter((n) => n.on).map((n) => [n.id, !!n.pinned]));
}

describe('which notices are warnings that keep their place', () => {
  test('old results are one, and the state of the sheet is not', () => {
    expect(pinnedOf({ stale: true, protected: true, conditionalHidden: true })).toEqual({
      stale: true,
      protected: false,
      conditionalHidden: false,
    });
    expect(pinnedOf({ stale: true, resultsWithheld: false, connectionNotice: 'retry' })).toEqual({
      connection: true,
      stale: true,
    });
  });

  const codes: Record<ConnectionNotice, boolean> = {
    waiting: false,
    calculating: false,
    receiving: false,
    visible: false,
    current: false,
    stale: true,
    unconfirmed: true,
    incomplete: true,
    limited: true,
    textConversion: true,
    error: true,
    cancelled: true,
    failed: true,
    limitReached: true,
    offline: true,
    unauthorized: true,
    retry: true,
  };
  for (const [code, pinned] of Object.entries(codes) as [ConnectionNotice, boolean][])
    test(`the connection notice ${code} is ${pinned ? 'one' : 'progress, so it is not'}`, () => {
      expect(pinnedOf({ resultsWithheld: true, connectionNotice: code })).toEqual({
        connection: pinned,
      });
    });
});

/**
 * The stylesheet at an editor width: each container block that applies there, without its condition.
 * happy-dom reads no line break inside a selector and drops `-webkit-line-clamp`, so
 * the line breaks go and the clamp gets the name of a custom property.
 */
const cssAt = (width: number) =>
  CSS.replace(/\/\*[\s\S]*?\*\//g, '')
    .replace(
      /\n@container xlsx-editor \(max-width: (\d+)px\) \{([\s\S]*?)\n\}/g,
      (_, max: string, body: string) => (width <= Number(max) ? body : '')
    )
    .replace(/\s+/g, ' ')
    .replace(/\( /g, '(')
    .replace(/ \)/g, ')')
    .replaceAll('-webkit-line-clamp', '--clamp');

/**
 * The strip after a grid at `width`, with `messages`: `refusal`, the warnings `connection` and
 * `stale`, or `other`. `~` marks a notice with its short text. `cut` gives it the button of core,
 * and `short` is the mark of core when every text fits beside that button.
 */
function strip(width: number, messages: readonly string[], cut: boolean | 'short' = true) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  doc.head.innerHTML = `<style>${cssAt(width)}</style>`;
  const html = messages.map((m) => {
    // happy-dom takes an element with only text for an empty one, so the reason is in an element.
    if (m === 'refusal') return '<div class="xlsx-refusal"><span>Reason</span></div>';
    const name = m.replace('~', '');
    const marks =
      (name === 'other' ? '' : ` data-pinned="${name}"`) + (name === m ? '' : ' data-short');
    return (
      `<div class="xlsx-notice" role="status"${marks}><span class="xlsx-notice-full">Full</span>` +
      '<span class="xlsx-notice-brief" aria-hidden="true">Short</span></div>'
    );
  });
  doc.body.innerHTML =
    '<div class="xlsx-editor xlsx-editor-viewport"><div class="xlsx-canvas"></div>' +
    `<div class="xlsx-status-strip"${cut ? ` data-cut="${cut === 'short' ? cut : ''}"` : ''}>${html.join('')}</div></div>`;
  const style = (el: Element) => win.getComputedStyle(el as never);
  const all = [...doc.querySelectorAll('.xlsx-refusal, .xlsx-notice')];
  return {
    height: style(doc.querySelector('.xlsx-status-strip')!).height,
    order: all.map((el) => style(el).order || '0'),
    line: all.map((el) => style(el).lineHeight),
    /** The lines that the first message can take. */
    clamp: style(all[0]!).getPropertyValue('--clamp'),
    /** Whether each notice draws its short text. */
    short: [...doc.querySelectorAll('.xlsx-notice-brief')].map(
      (el) => style(el).display !== 'none'
    ),
    full: [...doc.querySelectorAll('.xlsx-notice-full')].map((el) => style(el).position),
  };
}

describe('the room of a refusal and the warnings', () => {
  const lines = (n: number, px: string) => Array.from({ length: n }, () => px);
  const ONE = ['refusal', '~other', '~stale'];
  const BOTH = ['refusal', 'connection', '~other', '~stale'];

  for (const width of [320, 390, 599])
    test(`at ${width} pixels, they share three lines in the height of the strip`, () => {
      const one = strip(width, ONE);
      expect([one.height, one.clamp, ...one.line]).toEqual(['47px', '2', ...lines(3, '15px')]);
      expect(one.order).toEqual(['-2', '0', '-1']);
      const both = strip(width, BOTH);
      expect([both.height, both.clamp, ...both.line]).toEqual(['47px', '1', ...lines(4, '15px')]);
      expect(both.order).toEqual(['-2', '-1', '0', '-1']);
      // With no refusal, both warnings and another full text take the three lines too.
      expect(strip(width, ['~connection', 'other', '~stale']).line).toEqual(lines(3, '15px'));
      expect(strip(width, ['~connection', '~stale']).line).toEqual(lines(2, '23px'));
    });

  for (const width of [600, 899])
    test(`at ${width} pixels, the refusal has the first of two lines`, () => {
      const [one, both] = [strip(width, ONE), strip(width, BOTH)];
      expect([one.height, one.clamp, ...one.line]).toEqual(['47px', '1', ...lines(3, '23px')]);
      expect([both.height, both.clamp, ...both.line]).toEqual(['47px', '1', ...lines(4, '23px')]);
      expect([one.order, both.order]).toEqual([
        ['-2', '0', '-1'],
        ['-2', '-1', '0', '-1'],
      ]);
    });

  test('a refusal alone keeps both lines', () => {
    for (const width of [320, 899]) {
      const { clamp, line } = strip(width, ['refusal']);
      expect([clamp, ...line]).toEqual(['2', '23px']);
    }
  });

  test('a warning draws its short text beside a message only when a text does not fit', () => {
    for (const width of [320, 899, 1280]) {
      // The full text stays in the live node, hidden from view only.
      const beside = strip(width, ['refusal', 'connection', '~other']);
      expect([beside.short, beside.full]).toEqual([
        [true, true],
        ['absolute', 'absolute'],
      ]);
      expect(strip(width, ['refusal', 'connection'], false).short).toEqual([false]);
      expect(strip(width, ['stale']).short).toEqual([false]);
      // The button shows for the short text of the other notice only.
      const fits = strip(width, ['stale', '~other'], 'short');
      expect([fits.short, fits.full[0]]).toEqual([[false, true], '']);
      // Another notice keeps its full text.
      expect(strip(width, ['other', '~stale']).short).toEqual([false, true]);
    }
  });
});
