// The checked read of pivot cache records (change `workbook-pivot-tables`, task 1.3; design,
// "Report lifecycle", step 1: validate actual record lengths and shared item indices, and never
// allocate from declared counts). The preview never calls it.

import { beforeEach, describe, expect, test } from 'bun:test';
import {
  buildPivotWorkbook,
  PIVOT_REPORT_CASES,
  type PivotCacheSpec,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, type XlsxPackage } from '../index.ts';
import { pivotTablePreview } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

function records(cache: PivotCacheSpec, limits?: Parameters<typeof readPivotCacheRecords>[2]) {
  const pkg = open(buildPivotWorkbook({ cache }));
  const definition = pivotTablePreview(pkg).caches[0]!.definition!;
  return readPivotCacheRecords(pkg, definition.partName, limits);
}

const s = (value: string) => ({ kind: 'string', value }) as const;
const n = (value: number) => ({ kind: 'number', value }) as const;

describe('readPivotCacheRecords', () => {
  test('the worked case: shared item indexes resolve to their typed items', () => {
    expect(records({})).toEqual({
      ok: true,
      records: [
        [s('East'), s('A'), n(10)],
        [s('East'), s('B'), n(30)],
        [s('West'), s('A'), n(20)],
      ],
    });
    expect(work.snapshot()).toMatchObject({ recordsPartsRead: 1, recordsRead: 3 });
  });

  test('every inline value type', () => {
    const fields =
      '<cacheField name="A"><sharedItems/></cacheField><cacheField name="B"><sharedItems/></cacheField>' +
      '<cacheField name="C"><sharedItems/></cacheField><cacheField name="D"><sharedItems/></cacheField>' +
      '<cacheField name="E"><sharedItems/></cacheField><cacheField name="F"><sharedItems/></cacheField>';
    const got = records({
      fieldsXml: fields,
      recordsXml:
        '<r><m/><n v="-1.5E2"/><b v="1"/><e v="#N/A"/><s v="x"/><d v="2026-01-02T00:00:00"/></r><r><m/><n v="bad"/><b v="yes"/><e v="#DIV/0!"/><s/><d v="2026-01-03T00:00:00"/></r>',
    });
    expect(got).toEqual({
      ok: true,
      records: [
        [
          { kind: 'missing' },
          n(-150),
          { kind: 'boolean', value: true },
          { kind: 'error', value: '#N/A' },
          s('x'),
          { kind: 'date', value: '2026-01-02T00:00:00' },
        ],
        [
          { kind: 'missing' },
          { kind: 'invalid' },
          { kind: 'invalid' },
          { kind: 'error', value: '#DIV/0!' },
          { kind: 'invalid' },
          { kind: 'date', value: '2026-01-03T00:00:00' },
        ],
      ],
    });
  });

  test('a shared item index past its field, and a short record, are refused', () => {
    const pkg = open(PIVOT_REPORT_CASES['bad-records']());
    const definition = pivotTablePreview(pkg).caches[0]!.definition!;
    expect(readPivotCacheRecords(pkg, definition.partName)).toEqual({
      ok: false,
      reason: 'shared-index',
      record: 0,
      field: 1,
    });
    expect(records({ recordsXml: '<r><x v="1"/><n v="20"/></r>' })).toEqual({
      ok: false,
      reason: 'record-length',
      record: 0,
    });
    // A field with no shared items has no index to name.
    expect(records({ recordsXml: '<r><x v="0"/><x v="0"/><x v="0"/></r>' })).toEqual({
      ok: false,
      reason: 'shared-index',
      record: 0,
      field: 2,
    });
    expect(records({ recordsXml: '<r><x v="0"/><x v="-1"/><n v="1"/></r>' })).toMatchObject({
      ok: false,
      reason: 'shared-index',
    });
    expect(records({ recordsXml: '<r><x v="0"/><x v="0"/><v v="1"/></r>' })).toMatchObject({
      ok: false,
      reason: 'unknown-value',
    });
  });

  test('a stated count is never trusted, and too many records are refused before a tree is kept', () => {
    // The part states 4294967295 records and holds 3.
    expect(records({ attrs: 'recordCount="4294967295"' })).toMatchObject({ ok: true });
    const many = '<r><x v="0"/><x v="0"/><n v="1"/></r>'.repeat(50);
    expect(records({ recordsXml: many }, { maxRecords: 10, maxBytes: 1 << 20 })).toEqual({
      ok: false,
      reason: 'past-limit',
    });
    // A part inside the element budget with more records than the limit is still refused.
    expect(
      records({ recordsXml: '<r/>'.repeat(11) }, { maxRecords: 10, maxBytes: 1 << 20 })
    ).toEqual({ ok: false, reason: 'too-many-records' });
    expect(work.snapshot().recordsRead).toBe(3);
    expect(records({}, { maxRecords: 10, maxBytes: 16 })).toEqual({
      ok: false,
      reason: 'past-limit',
    });
    expect(records({}, { maxRecords: 0, maxBytes: 16 })).toEqual({
      ok: false,
      reason: 'invalid-limits',
    });
    expect(records({}, { maxRecords: Number.NaN, maxBytes: 16 })).toEqual({
      ok: false,
      reason: 'invalid-limits',
    });
  });

  test('a cache without stored records is refused, not regrouped', () => {
    for (const name of ['missing-records', 'dangling-records', 'external'] as const) {
      const pkg = open(PIVOT_REPORT_CASES[name]());
      const definition = pivotTablePreview(pkg).caches[0]!.definition!;
      expect(readPivotCacheRecords(pkg, definition.partName)).toEqual({
        ok: false,
        reason: 'not-stored',
      });
    }
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });
});
