// CI's half of the save check (design D5a): every fixture has a record whose copy hashes match
// the copies the writer emits now, and both copies opened with no repair prompt.

import { describe, expect, test } from 'bun:test';
import { readdirSync } from 'node:fs';
import { join } from 'node:path';
import { FIXTURES, fixtureFile } from '../fixtures/catalog.ts';
import { SAVE_FIXTURES, fixtureSource } from '../fixtures/save-catalog.ts';
import { fixtureCopies, readRecords, recordProblems } from './records.ts';

/** The folders of the save fixtures that are not rendered. */
const SAVE_FOLDERS = ['files', 'pivot', 'drawing', 'items'];

describe('save-verified records', () => {
  test('every fixture is save-verified by a current record', () => {
    expect(SAVE_FIXTURES.flatMap((f) => recordProblems(f.name))).toEqual([]);
  });

  test('no record names a fixture that does not exist', () => {
    const names = new Set(SAVE_FIXTURES.map((f) => f.name));
    expect(names.size).toBe(SAVE_FIXTURES.length);
    expect(Object.keys(readRecords()).filter((n) => !names.has(n))).toEqual([]);
  });

  test('every workbook in fixtures/ is in the catalog', () => {
    const names = new Set(FIXTURES.map((f) => fixtureFile(f.name)));
    const files = readdirSync(join(import.meta.dir, '..', '..', 'fixtures')).filter((f) =>
      /\.xls[xm]$/.test(f)
    );
    expect(files.filter((f) => !names.has(f))).toEqual([]);
  });

  test('every calculation workbook has a save check', () => {
    const names = new Set(SAVE_FIXTURES.map((f) => fixtureSource(f.name)));
    const dir = join('fixtures', 'calc');
    const files = readdirSync(join(import.meta.dir, '..', '..', dir)).filter((f) =>
      /\.xls[xm]$/.test(f)
    );
    expect(files.filter((f) => !names.has(join(dir, f)))).toEqual([]);
  });

  test.each(SAVE_FOLDERS)('every workbook in fixtures/%s has a save check', (folder) => {
    const names = new Set(SAVE_FIXTURES.map((f) => fixtureSource(f.name)));
    const dir = join('fixtures', folder);
    const files = readdirSync(join(import.meta.dir, '..', '..', dir)).filter((f) =>
      /\.xls[xm]$/.test(f)
    );
    expect(files.length).toBeGreaterThan(0);
    expect(files.filter((f) => !names.has(join(dir, f)))).toEqual([]);
  });

  test('a missing, stale, or failed record is reported', () => {
    expect(recordProblems('basic-values', {})).toEqual(['basic-values: no save-check record']);
    const stale = {
      saved: { sha256: '0', result: 'verified' },
      edited: { sha256: '0', result: 'repair-prompt' },
    } as const;
    expect(recordProblems('basic-values', { 'basic-values': stale })).toHaveLength(3);
  });

  test('the copies are deterministic', () => {
    const fixture = FIXTURES[0]!;
    expect(fixtureCopies(fixture).edited).toEqual(fixtureCopies(fixture).edited);
  });
});
