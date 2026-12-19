// The synthetic texts and the independent font table reader of the browser cache calibration. The
// advances are pinned from the `hmtx` tables of the packaged open faces. The browser run compares
// the measurer's answers with this reader (`measurer.*` checks of `run.ts`).

import { describe, expect, test } from 'bun:test';
import { fontBytes } from './session.ts';
import {
  advancesFromFont,
  fontAdvances,
  MAX_TEXT_INDEX,
  syntheticText,
  TEXT_CHARACTERS,
} from './texts.ts';

describe('syntheticText', () => {
  test('gives the same text for the same numbers, and another text for another index', () => {
    expect(syntheticText(7, 0, 32)).toBe(syntheticText(7, 0, 32));
    expect(syntheticText(7, 0, 32)).toHaveLength(32);
    const set = new Set(Array.from({ length: 2_000 }, (_, i) => syntheticText(7, i, 8)));
    expect(set.size).toBe(2_000);
    expect(syntheticText(7, 1, 32)).not.toBe(syntheticText(8, 1, 32));
  });

  test('uses only the characters that the font reader reads', () => {
    for (let i = 0; i < 200; i += 1)
      for (const c of syntheticText(3, i, 64)) expect(TEXT_CHARACTERS).toContain(c);
  });

  test('refuses numbers outside its bounds', () => {
    expect(() => syntheticText(-1, 0, 32)).toThrow('seed');
    expect(() => syntheticText(1.5, 0, 32)).toThrow('seed');
    expect(() => syntheticText(1, MAX_TEXT_INDEX + 1, 32)).toThrow('index');
    expect(() => syntheticText(1, 0, 7)).toThrow('length');
    expect(() => syntheticText(1, 0, 257)).toThrow('length');
  });
});

describe('fontAdvances', () => {
  test('reads the advances of the proportional face from its tables', () => {
    const font = fontAdvances(fontBytes('LiberationSans-Regular.ttf'));
    expect(font.unitsPerEm).toBe(2048);
    expect(font.byChar.get('i')).toBe(455 / 2048);
    expect(font.byChar.get('W')).toBe(1933 / 2048);
    expect(font.byChar.get('-')).toBe(682 / 2048);
    for (const digit of '0123456789') expect(font.byChar.get(digit)).toBe(1139 / 2048);
    expect(advancesFromFont(font, 'iW')).toEqual([455 / 2048, 1933 / 2048]);
  });

  test('reads one advance for every character of the monospaced face', () => {
    const font = fontAdvances(fontBytes('LiberationMono-Regular.ttf'));
    for (const c of TEXT_CHARACTERS) expect(font.byChar.get(c)).toBe(1229 / 2048);
  });

  test('refuses bytes that are not a complete font', () => {
    const bytes = fontBytes('LiberationSans-Regular.ttf');
    expect(() => fontAdvances(bytes.subarray(0, 8))).toThrow('too short');
    expect(() => fontAdvances(bytes.subarray(0, 200))).toThrow('past the end');
    const font = fontAdvances(bytes);
    expect(() => advancesFromFont(font, 'a b')).toThrow('outside the alphabet');
  });
});
