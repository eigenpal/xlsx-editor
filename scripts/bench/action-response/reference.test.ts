// Tests of the fresh-view checks on synthetic frames and DOM facts. A fresh view that shows the
// wrong state would make a wrong frame match, so each fault of the fresh view must be a gap:
// a blank grid, a missing formula bar or name box, the wrong zoom, and the wrong content.

import { describe, expect, test } from 'bun:test';
import { unzipSync } from 'fflate';
import type { ViewSpec } from './cases.ts';
import { responseWorkbook, RESPONSE_ROWS } from './fixture.ts';
import type { Image, Rect, Rgb } from './pixels.ts';
import { expectedContent, expectedShown, viewFromFrame, zoomText } from './reference.ts';
import type { DomFacts } from './session.ts';

const WHITE: Rgb = { r: 255, g: 255, b: 255 };
const BLUE: Rgb = { r: 26, g: 115, b: 232 };
const INK: Rgb = { r: 27, g: 26, b: 25 };

const blank = (width: number, height: number): Image => ({
  width,
  height,
  data: new Uint8Array(width * height * 4).fill(255),
});

function fill(img: Image, rect: Rect, c: Rgb): void {
  for (let y = rect.y; y < rect.y + rect.height; y += 1)
    for (let x = rect.x; x < rect.x + rect.width; x += 1) {
      const i = (y * img.width + x) * 4;
      img.data[i] = c.r;
      img.data[i + 1] = c.g;
      img.data[i + 2] = c.b;
      img.data[i + 3] = 255;
    }
}

const GRID: Rect = { x: 0, y: 0, width: 220, height: 100 };
const NAME_BOX: Rect = { x: 0, y: 110, width: 40, height: 14 };
const FORMULA_BAR: Rect = { x: 50, y: 110, width: 160, height: 14 };
const BOX: Rect = { x: 40, y: 30, width: 120, height: 24 };
const LINE = { top: 34, bottom: 50 };
const CARET = 82;

/** "Text" of 6 px rows in each 20 px band of the grid, a name, and an optional formula text. */
function page(opts: { gridText?: boolean; name?: boolean; formula?: boolean } = {}): Image {
  const img = blank(220, 130);
  if (opts.gridText ?? true)
    for (let y = 2; y < GRID.height; y += 20) fill(img, { x: 4, y, width: 20, height: 6 }, INK);
  if (opts.name ?? true) fill(img, { x: 4, y: 114, width: 12, height: 6 }, INK);
  if (opts.formula ?? true) fill(img, { x: 54, y: 114, width: 30, height: 6 }, INK);
  return img;
}

/** The page with an open editor: its border, glyphs left and right of the caret, and the caret. */
function draftPage(opts: { glyphs?: boolean } = {}): Image {
  const img = page();
  fill(img, { ...BOX, height: 2 }, BLUE);
  fill(img, { ...BOX, y: BOX.y + BOX.height - 2, height: 2 }, BLUE);
  fill(img, { ...BOX, width: 2 }, BLUE);
  fill(img, { ...BOX, x: BOX.x + BOX.width - 2, width: 2 }, BLUE);
  if (opts.glyphs ?? true)
    for (const x of [46, 53, 60, 67, 74, 88, 95]) fill(img, { x, y: 38, width: 5, height: 8 }, INK);
  fill(img, { x: CARET, y: LINE.top, width: 1, height: LINE.bottom - LINE.top }, INK);
  return img;
}

const gridSpec: ViewSpec = { kind: 'grid', active: 'B2', cells: { B2: 7123.5 }, zoom: 110 };

const gridFacts = (over: Partial<DomFacts> = {}): DomFacts => ({
  editor: null,
  grid: GRID,
  formulaBar: FORMULA_BAR,
  nameBox: NAME_BOX,
  nameValue: 'B2',
  formulaValue: '7123.5',
  gridFocused: true,
  zoomLabel: '110%',
  ...over,
});

const draftSpec: ViewSpec = { kind: 'draft', cell: 'B2', text: 'alpha-omega', caret: 5, zoom: 100 };

const draftFacts = (over: Partial<DomFacts> = {}): DomFacts => ({
  editor: {
    rect: BOX,
    stage: GRID,
    borderWidth: 2,
    border: 'rgb(26, 115, 232)',
    background: 'rgb(255, 255, 255)',
    caretX: CARET,
    lineTop: LINE.top,
    lineBottom: LINE.bottom,
    value: 'alpha-omega',
    selection: [5, 5],
  },
  grid: GRID,
  formulaBar: FORMULA_BAR,
  nameBox: NAME_BOX,
  nameValue: 'B2',
  formulaValue: 'alpha-omega',
  gridFocused: false,
  zoomLabel: '100%',
  ...over,
});

const gapOf = (spec: ViewSpec, frame: Image, facts: DomFacts) => {
  const ref = viewFromFrame(spec, frame, facts);
  return ref.ok ? 'ok' : ref.gap;
};

describe('the shown text of a cell', () => {
  test('column C shows format 4, #,##0.00, and the formula bar shows the stored number', () => {
    expect(expectedShown({ C3: 7123.5 }, 'C3')).toBe('7,123.50');
    expect(expectedShown({ C3: -1234567.125 }, 'C3')).toBe('-1,234,567.13');
    expect(expectedShown({ C3: 0 }, 'C3')).toBe('0.00');
    expect(expectedContent({ C3: 7123.5 }, 'C3')).toBe('7123.5');
  });

  test('a text shows as it is, a whole number in General as its digits, others are unpredicted', () => {
    expect(expectedShown({ D2: 'v1' }, 'D2')).toBe('v1');
    expect(expectedShown({}, 'A7')).toBe('7');
    expect(expectedShown({}, 'B2')).toBe('alpha-omega');
    expect(expectedShown({ D2: 0.1 }, 'D2')).toBeNull();
    expect(expectedShown({}, 'c3')).toBeNull();
  });
});

describe('the content of the formula bar', () => {
  test('a committed cell, a generated cell and an empty cell', () => {
    expect(expectedContent({ B2: 7123.5 }, 'B2')).toBe('7123.5');
    expect(expectedContent({ D2: 'v1' }, 'D2')).toBe('v1');
    expect(expectedContent({}, 'B2')).toBe('alpha-omega');
    expect(expectedContent({}, 'B3')).toBe('t3');
    expect(expectedContent({}, 'A7')).toBe('7');
    expect(expectedContent({}, 'C4')).toBe('');
  });

  test('a text that would show with an apostrophe cannot be predicted', () => {
    expect(expectedContent({ B2: '-x' }, 'B2')).toBeNull();
    expect(expectedContent({ B2: '12' }, 'B2')).toBeNull();
    expect(expectedContent({ B2: 'true' }, 'B2')).toBeNull();
    expect(expectedContent({}, 'b2')).toBeNull();
  });

  test('the generated values agree with the workbook that the fixture builds', () => {
    const files = unzipSync(responseWorkbook());
    const sheet = Object.entries(files).find(([name]) => /worksheets\/sheet1\.xml$/.test(name));
    expect(sheet).toBeDefined();
    const xml = new TextDecoder().decode(sheet![1]);
    const stored = new Map<string, string>();
    for (const m of xml.matchAll(/<c r="([A-Z]+[0-9]+)"[^>]*>(.*?)<\/c>/g)) {
      const text = /<t[^>]*>(.*?)<\/t>/.exec(m[2]!) ?? /<v>(.*?)<\/v>/.exec(m[2]!);
      stored.set(m[1]!, text ? text[1]! : '');
    }
    for (let r = 1; r <= RESPONSE_ROWS; r += 1)
      for (const col of ['A', 'B', 'C', 'D']) {
        const ref = `${col}${r}`;
        expect(expectedContent({}, ref)).toBe(stored.get(ref) ?? '');
      }
  });
});

describe('a fresh grid view', () => {
  test('the expected chrome and a painted grid make a reference', () => {
    expect(gapOf(gridSpec, page(), gridFacts())).toBe('ok');
    expect(zoomText(110)).toBe('110%');
  });

  test('an all-white grid is a gap', () => {
    expect(gapOf(gridSpec, page({ gridText: false }), gridFacts())).toBe('reference-state');
    expect(gapOf(gridSpec, blank(220, 130), gridFacts())).toBe('reference-state');
  });

  test('a missing formula bar or name box is a gap', () => {
    expect(gapOf(gridSpec, page(), gridFacts({ formulaBar: null }))).toBe('reference-state');
    expect(gapOf(gridSpec, page(), gridFacts({ nameBox: null }))).toBe('reference-state');
    expect(gapOf(gridSpec, page({ name: false }), gridFacts())).toBe('reference-state');
    expect(gapOf(gridSpec, page({ formula: false }), gridFacts())).toBe('reference-state');
  });

  test('the wrong zoom is a gap', () => {
    expect(gapOf(gridSpec, page(), gridFacts({ zoomLabel: '100%' }))).toBe('reference-state');
    expect(gapOf(gridSpec, page(), gridFacts({ zoomLabel: null }))).toBe('reference-state');
  });

  test('the wrong content or the wrong cell is a gap', () => {
    for (const formulaValue of ['bad', '7,123.50', ''])
      expect(gapOf(gridSpec, page(), gridFacts({ formulaValue }))).toBe('reference-state');
    expect(gapOf(gridSpec, page(), gridFacts({ nameValue: 'B3' }))).toBe('reference-state');
  });

  test('an empty active cell needs no formula text', () => {
    const empty: ViewSpec = { kind: 'grid', active: 'C4', cells: { C3: 7123.5 }, zoom: 100 };
    const facts = gridFacts({ nameValue: 'C4', formulaValue: '', zoomLabel: '100%' });
    expect(gapOf(empty, page({ formula: false }), facts)).toBe('ok');
    expect(gapOf(empty, page(), { ...facts, formulaValue: '7123.5' })).toBe('reference-state');
  });
});

describe('a fresh draft view', () => {
  test('the expected chrome, the draft text and the caret make a reference', () => {
    const ref = viewFromFrame(draftSpec, draftPage(), draftFacts());
    expect(ref.ok).toBe(true);
    if (ref.ok && ref.view.kind === 'draft') expect(ref.view.box).toEqual(BOX);
  });

  test('an editor that shows only its caret is a gap', () => {
    expect(gapOf(draftSpec, draftPage({ glyphs: false }), draftFacts())).toBe('reference-editor');
  });

  test('the wrong zoom, formula bar or name box is a gap', () => {
    for (const over of [
      { zoomLabel: '110%' },
      { formulaValue: 'alpha' },
      { formulaBar: null },
      { nameBox: null },
      { nameValue: 'B3' },
    ] satisfies Partial<DomFacts>[])
      expect(gapOf(draftSpec, draftPage(), draftFacts(over))).toBe('reference-state');
  });

  test('an all-white grid around the editor is a gap', () => {
    const img = draftPage();
    fill(img, { x: 0, y: 0, width: 30, height: GRID.height }, WHITE);
    fill(img, { x: 0, y: 0, width: GRID.width, height: BOX.y }, WHITE);
    fill(img, { x: 0, y: BOX.y + BOX.height, width: GRID.width, height: 46 }, WHITE);
    expect(gapOf(draftSpec, img, draftFacts())).toBe('reference-state');
  });
});
