// The measured record of the calculation fixture (design D7 of the change `workbook-formulas`,
// task 1.2): the calculated `x:v` (`ST_Xstring`, ECMA-376 Part 1, 18.3.1.96) and `x:c/@t`
// (`ST_CellType`, 18.18.11) of each formula cell of `fixtures/calc/formula-calc.xlsx`, with the
// SHA-256 of the fixture that was measured, the locale, and the `now` of the calculation. A
// maintainer records it through `record` below, as `scripts/fixtures/measured.ts` records
// `fixtures/measured.json`. Tests compare the engine with these values, and a stale record fails
// and names the fixture.
//
//   bun scripts/fixtures/calculated.ts refs                                 list `sheet<TAB>ref`
//   bun scripts/fixtures/calculated.ts record --now <serial> --locale en-US < tsv
//
// The input of `record` has one line for each formula cell: sheet, ref, `t`, and the text of
// `x:v`. The record holds the text as the measurement wrote it, never a value that it computed.
// `now` is the serial date-time (18.17.4.1, local time) of the measured `NOW()` cell
// `CALC_NOW_CELL`.

import { createHash } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { CALC_FIXTURE, CALC_FIXTURE_PATH, calcFormulaCells } from './calc-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
export const CALCULATED = join(ROOT, 'fixtures', 'calculated.json');

/** The measured `NOW()` cell whose value is the `now` of the record. */
export const CALC_NOW_CELL = { sheet: 'Time', ref: 'A1' } as const;

/** The cell types that a calculated formula cell can have (`ST_CellType`). */
export type CalculatedType = 'n' | 'b' | 'e' | 'str';

/** The measured result of one formula cell: its `t` and the text of its `x:v`. */
export interface CalculatedCell {
  readonly t: CalculatedType;
  readonly v: string;
}

/** The record of one fixture. */
export interface CalculatedRecord {
  /** The SHA-256 of the fixture that was measured. */
  readonly workbook: string;
  /** The locale of the calculation, as a BCP 47 tag. */
  readonly locale: string;
  /** The serial date-time of the calculation (local time). */
  readonly now: number;
  /** The cells, by sheet name, then by A1 reference. */
  readonly cells: ReadonlyMap<string, ReadonlyMap<string, CalculatedCell>>;
}

/** The error values of 18.17.3 that a measured cell can hold. */
const ERRORS = new Set([
  '#DIV/0!',
  '#GETTING_DATA',
  '#N/A',
  '#NAME?',
  '#NULL!',
  '#NUM!',
  '#REF!',
  '#VALUE!',
]);
/** The lexical form of a number of 18.17.5.3, as a measured `x:v` writes it. */
const NUMBER = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
const LOCALE = /^[a-z]{2,3}(?:-[A-Z]{2})?$/;

/** The problem of one measured cell, or undefined when it is well-formed. */
export function cellProblem(t: string, v: string): string | undefined {
  if (t === 'n') return NUMBER.test(v) && Number.isFinite(Number(v)) ? undefined : 'bad number';
  if (t === 'b') return v === '0' || v === '1' ? undefined : 'bad logical value';
  if (t === 'e') return ERRORS.has(v) ? undefined : 'bad error value';
  if (t === 'str') return undefined;
  return `bad type ${JSON.stringify(t)}`;
}

const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
/** The SHA-256 of the committed calculation fixture. */
export const calcWorkbookHash = (): string =>
  sha256(new Uint8Array(readFileSync(join(ROOT, CALC_FIXTURE_PATH))));

/** The `sheet!ref` keys that a record of the fixture must hold, in catalog order. */
const expectedKeys = (): string[] => calcFormulaCells().map((c) => `${c.sheet}!${c.ref}`);

/**
 * Read a record from parsed JSON, or throw. File keys go into `Map`s, never object keys. The
 * cells must be exactly the formula cells of the catalog.
 */
export function parseRecord(name: string, json: unknown): CalculatedRecord {
  const fail = (why: string): never => {
    throw new Error(`${name}: ${why} in fixtures/calculated.json`);
  };
  if (!json || typeof json !== 'object') fail('no record');
  const record = json as Record<string, unknown>;
  const { workbook, locale, now, cells } = record;
  if (typeof workbook !== 'string' || !/^[0-9a-f]{64}$/.test(workbook)) fail('bad workbook hash');
  if (typeof locale !== 'string' || !LOCALE.test(locale)) fail('bad locale');
  if (typeof now !== 'number' || !Number.isFinite(now)) fail('bad now');
  if (!cells || typeof cells !== 'object') fail('no cells');
  const sheets = new Map<string, Map<string, CalculatedCell>>();
  const missing = new Set(expectedKeys());
  const extra: string[] = [];
  for (const [sheet, refs] of Object.entries(cells as object)) {
    if (!refs || typeof refs !== 'object') fail(`bad sheet ${sheet}`);
    const map = new Map<string, CalculatedCell>();
    for (const [ref, cell] of Object.entries(refs as object)) {
      const { t, v } = (cell ?? {}) as { t?: unknown; v?: unknown };
      const problem =
        typeof t === 'string' && typeof v === 'string' ? cellProblem(t, v) : 'bad cell';
      if (problem) fail(`${problem} at ${sheet}!${ref}`);
      map.set(ref, { t: t as CalculatedType, v: v as string });
      const key = `${sheet}!${ref}`;
      if (!missing.delete(key)) extra.push(key);
    }
    sheets.set(sheet, map);
  }
  if (missing.size) fail(`no measured value for ${[...missing].join(', ')}`);
  if (extra.length)
    fail(`a measured value for a cell that is not a formula cell: ${extra.join(', ')}`);
  const clock = sheets.get(CALC_NOW_CELL.sheet)?.get(CALC_NOW_CELL.ref);
  if (clock?.t !== 'n' || Number(clock.v) !== now) {
    fail(`now must be the measured value of ${CALC_NOW_CELL.sheet}!${CALC_NOW_CELL.ref}`);
  }
  return {
    workbook: workbook as string,
    locale: locale as string,
    now: now as number,
    cells: sheets,
  };
}

/** The raw records of `fixtures/calculated.json`, by fixture name. */
export function parseMeasurements(text: string): Map<string, unknown> {
  const json = JSON.parse(text) as { version?: unknown; fixtures?: object } | null;
  if (json?.version !== 1)
    throw new Error(`${CALC_FIXTURE}: unsupported version in fixtures/calculated.json`);
  return new Map(Object.entries(json.fixtures ?? {}));
}

/**
 * The record of the calculation fixture, or an error that names the fixture when the record is
 * missing, malformed, or stale: measured on other bytes than the committed fixture.
 */
export function calculatedRecord(hash = calcWorkbookHash()): CalculatedRecord {
  const raw = existsSync(CALCULATED)
    ? parseMeasurements(readFileSync(CALCULATED, 'utf8')).get(CALC_FIXTURE)
    : undefined;
  if (raw === undefined) throw new Error(`${CALC_FIXTURE}: no record in fixtures/calculated.json`);
  const record = parseRecord(CALC_FIXTURE, raw);
  if (record.workbook !== hash)
    throw new Error(`${CALC_FIXTURE}: the fixture changed since it was measured (stale)`);
  return record;
}

/** The measured cell `sheet!ref` of a record, or an error. */
export function calculatedCell(record: CalculatedRecord, sheet: string, ref: string) {
  const cell = record.cells.get(sheet)?.get(ref);
  if (!cell) throw new Error(`${CALC_FIXTURE}: no measured value for ${sheet}!${ref}`);
  return cell;
}

/** The JSON of a record, with the sheets and cells in catalog order. */
export function recordJson(record: CalculatedRecord): object {
  const cells: Record<string, Record<string, CalculatedCell>> = Object.create(null);
  for (const { sheet, ref } of calcFormulaCells()) {
    const cell = calculatedCell(record, sheet, ref);
    (cells[sheet] ??= Object.create(null) as Record<string, CalculatedCell>)[ref] = {
      t: cell.t,
      v: cell.v,
    };
  }
  return { workbook: record.workbook, locale: record.locale, now: record.now, cells };
}

/** Read the `record` input: one `sheet<TAB>ref<TAB>t<TAB>v` line for each formula cell. */
export function recordFromLines(text: string, now: number, locale: string): CalculatedRecord {
  const cells: Record<string, Record<string, { t: string; v: string }>> = Object.create(null);
  for (const line of text.split('\n')) {
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length !== 4) throw new Error(`bad line: ${line}`);
    const [sheet, ref, t, v] = parts as [string, string, string, string];
    const refs = (cells[sheet] ??= Object.create(null) as Record<string, { t: string; v: string }>);
    if (Object.hasOwn(refs, ref)) throw new Error(`${sheet}!${ref} twice`);
    refs[ref] = { t, v };
  }
  return parseRecord(CALC_FIXTURE, {
    workbook: calcWorkbookHash(),
    locale,
    now,
    cells,
  });
}

if (import.meta.main) {
  const args = process.argv.slice(2);
  const flag = (name: string) => {
    const i = args.indexOf(`--${name}`);
    return i >= 0 ? args[i + 1] : undefined;
  };
  if (args[0] === 'refs') {
    for (const { sheet, ref } of calcFormulaCells()) console.log(`${sheet}\t${ref}`);
  } else if (args[0] === 'record') {
    const record = recordFromLines(
      readFileSync(0, 'utf8'),
      Number(flag('now')),
      flag('locale') ?? ''
    );
    const out = { version: 1, fixtures: { [CALC_FIXTURE]: recordJson(record) } };
    writeFileSync(CALCULATED, `${JSON.stringify(out, null, 2)}\n`);
    console.log(`recorded ${CALC_FIXTURE}: ${expectedKeys().length} cells`);
  } else {
    console.error('usage: refs | record --now <serial> --locale <tag> < measured.tsv');
    process.exit(1);
  }
}
