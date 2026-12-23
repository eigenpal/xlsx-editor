// The layout of a smaller grid window (`layoutWindow`), with no page: which cell it keeps in a
// connected session, and how many layouts it takes. `window-keep.test.ts` has the page tests.

import { expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import { substituteMeasurer } from '../../layout/__tests__/test-fonts.ts';
import { zoomProfile } from '../../layout/index.ts';
import { readXlsx } from '../../store/index.ts';
import { selectCell } from '../selection.ts';
import { layoutWindow, openingView } from '../surface-render.ts';

/** A sheet with a formula in I26, so it shows at 1280 by 640 with no scroll. */
const DATA: FixtureSheet = {
  name: 'S',
  rows: row(1, [c('A1', 1)]) + row(26, [c('I26', 12, { f: 'A1*12' })]) + row(60, [c('Z60', 1)]),
};

test('a session keeps the active cell of a typed range before its far corner', async () => {
  const rows = Array.from({ length: 60 }, (_, i) => row(i + 1, [c(`A${i + 1}`, i)])).join('');
  const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
  if (!read.ok) throw new Error('read');
  const measurer = await substituteMeasurer();
  /** The scroll after the window of A1:A27 gets shorter, when the editor last showed `row`. */
  const scrollAfter = (row: number): number => {
    const active = { row: 0, col: 0 };
    const focus = { row: 26, col: 0 };
    const selection = { ...selectCell(0, active, []), range: { start: active, end: focus } };
    const opening = { zoom: 1, active, topLeft: active, headings: false, ranges: [] };
    const view = openingView({ ...opening, activeRange: undefined }, selection);
    Object.assign(view, { focus, revealed: { row, col: 0 } });
    let last: ReturnType<typeof layoutWindow> = null;
    for (const height of [557, 524])
      last = layoutWindow(view, {
        pkg: read.pkg,
        sheetName: 'S',
        previous: last?.layout ?? null,
        connectedBox: last?.box ?? null,
        headWidth: undefined,
        width: 390,
        height,
        active: { start: active, end: active },
        measurer,
        profile: zoomProfile(1),
        locale: EN_US,
      });
    return view.scrollY;
  };
  expect(scrollAfter(0)).toBe(0);
  expect(scrollAfter(26)).toBeGreaterThan(0);
});

test('a smaller window that moves the scroll lays out once', async () => {
  const read = readXlsx(buildXlsx({ sheets: [DATA] }));
  if (!read.ok) throw new Error('read');
  const measurer = await substituteMeasurer();
  const selection = selectCell(0, { row: 25, col: 8 }, []);
  const view = openingView(
    {
      zoom: 1,
      active: selection.active,
      topLeft: { row: 0, col: 0 },
      headings: false,
      ranges: [],
      activeRange: undefined,
    },
    selection
  );
  let previous: Parameters<typeof layoutWindow>[1]['previous'] = null;
  /** The count of layouts of one paint: each layout reads the locale once. */
  const layouts = (width: number, height: number): number => {
    let count = 0;
    const done = layoutWindow(view, {
      pkg: read.pkg,
      sheetName: 'S',
      previous,
      headWidth: undefined,
      width,
      height,
      active: selection.range,
      measurer,
      profile: zoomProfile(1),
      get locale() {
        count += 1;
        return EN_US;
      },
    });
    previous = done!.layout;
    return count;
  };
  expect(layouts(1280, 640)).toBe(1);
  expect(layouts(390, 300)).toBe(1);
  expect(view.scrollX).toBeGreaterThan(0);
  expect(view.scrollY).toBeGreaterThan(0);
  expect(layouts(390, 300)).toBe(1);
});
