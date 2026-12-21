// The refusal of content that a drawing links to and that the editor cannot check (change
// `workbook-diagrams`, task 1.4; `structure/drawing-links.ts`). A Drawings part (ECMA-376 Part 1,
// 12.3.8) can relate to a part of any type. When that part is not text, or a target is missing,
// the scan cannot tell whether it holds a reference, so the edit stays refused. The refusal says
// that the editor cannot check the content: it does not claim a shape that takes its text from a
// cell, a range of sheets, or a reference to change, and it does not call an add a move.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { readXlsx, type PackagePart, type XlsxPackage } from '../../store/package/package.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import type { WorkbookOp } from '../../store/store/ops.ts';
import { opaqueLink, type LinkScan } from '../../store/structure/drawing-links.ts';
import { refusalText } from '../cell-input.ts';
import { englishText } from '../english.ts';

const ROOT = join(dirname(new URL(import.meta.url).pathname), '../../../../..');
const BIN = '/xl/custom/item1.bin';
const CHART = '/xl/charts/chart1.xml';
const UNCHECKED =
  'The editor blocked this edit. It cannot check references in content linked from sheet Data.';

/** The committed fixture whose drawing relates to `item1.bin`, five bytes that are not text. */
function fixture(): XlsxPackage {
  const bytes = readFileSync(join(ROOT, 'fixtures/drawing/drawing-unknown-extension.xlsx'));
  const read = readXlsx(new Uint8Array(bytes));
  if (!read.ok) throw new Error('the fixture does not open');
  expect([...(read.pkg.parts.get(BIN) as { bytes: Uint8Array }).bytes]).toEqual([0, 1, 2, 3, 0xff]);
  return read.pkg;
}

/** A store of `pkg` with the sheet `Second` added at the end, so a position between sheets exists. */
function withSecond(pkg: XlsxPackage): WorkbookDocumentStore {
  const store = new WorkbookDocumentStore(pkg);
  expect(store.transact([{ op: 'addSheet', name: 'Second', index: 1 }]).ok).toBe(true);
  return store;
}

const OPS: readonly WorkbookOp[] = [
  { op: 'addSheet', name: 'Aux', index: 1 },
  { op: 'moveSheet', sheet: 'Data', index: 1 },
];

/** The refusal of `op`, and whether the store kept its package, revision, and undo step. */
function refused(store: WorkbookDocumentStore, op: WorkbookOp) {
  const pkg = store.package;
  const revision = store.revision;
  const result = store.transact([op]);
  if (result.ok) throw new Error(`${op.op} was applied`);
  expect(store.package).toBe(pkg);
  expect(store.revision).toBe(revision);
  return result.rejection;
}

describe('content that a drawing links to and that the editor cannot check', () => {
  test('refuses a sheet add and a sheet move, in neutral words, and changes nothing', () => {
    const store = withSecond(fixture());
    for (const op of OPS) {
      const rejection = refused(store, op);
      expect({ op: op.op, code: rejection.code, about: rejection.about }).toEqual({
        op: op.op,
        code: 'sheet-range-blocked',
        about: { kind: 'unchecked-link', name: 'Data' },
      });
      // The detail for logs keeps the path, and does not claim a link either.
      expect(rejection.subject).toBe(`${BIN} (/xl/drawings/drawing1.xml)`);
      expect(rejection.detail).toContain('cannot check');
      const text = refusalText(rejection, englishText);
      expect(text).toBe(UNCHECKED);
      for (const claim of ['moved or deleted', 'takes its text', 'range of sheets', 'Change that'])
        expect(text).not.toContain(claim);
    }
    // The store still takes an edit that the content cannot change.
    expect(store.transact([{ op: 'addSheet', name: 'Last', index: 2 }]).ok).toBe(true);
  });

  test('a rename of the added sheet is refused only while the linked bytes cannot be checked', () => {
    // The chart names only `Data`, so the rule for an added sheet (`addedSheetBlocker`) lets the
    // rename pass. The drawing of `Data` relates to `item1.bin`, which can name `Second`. Its five
    // bytes are not text, so no scan can show that they do not. Text without the name proves it.
    const rename: WorkbookOp = { op: 'renameSheet', sheet: 'Second', name: 'Other' };
    const store = withSecond(fixture());
    const rejection = refused(store, rename);
    expect({ code: rejection.code, about: rejection.about }).toEqual({
      code: 'structure-blocked',
      about: { kind: 'unchecked-link', name: 'Data' },
    });
    expect(refusalText(rejection, englishText)).toBe(UNCHECKED);
    const named = (text: string | undefined) => {
      const parts = new Map(fixture().parts);
      if (text === undefined) parts.delete(BIN);
      else
        parts.set(BIN, {
          kind: 'binary',
          partName: BIN,
          bytes: new TextEncoder().encode(text),
        } as PackagePart);
      return withSecond({ parts }).transact([rename]);
    };
    expect(named('<x>plain</x>').ok).toBe(true);
    const missing = named(undefined);
    expect(missing.ok ? undefined : missing.rejection.about).toEqual({
      kind: 'unchecked-link',
      name: 'Data',
    });
    const naming = named('<x>Second!A1</x>');
    expect(naming.ok ? undefined : naming.rejection.about).toEqual({
      kind: 'linked-content',
      name: 'Data',
    });
  });

  test('a part that names a range of sheets as text still says so', () => {
    const pkg = fixture();
    const parts = new Map(pkg.parts);
    const bytes = new TextEncoder().encode('<x>Data:Second!A1</x>');
    parts.set(BIN, { kind: 'binary', partName: BIN, bytes } as PackagePart);
    const store = withSecond({ parts });
    for (const op of OPS) {
      const rejection = refused(store, op);
      expect(rejection.about).toEqual({ kind: 'linked-content', name: 'Data' });
      // Linked content, not a shape that takes its text from a cell, and the words of any edit.
      expect(refusalText(rejection, englishText)).toBe(
        'The editor blocked this edit because content linked from sheet Data refers to a range of sheets that the edit can change. Change that reference first.'
      );
    }
  });

  /** The fixture with harmless text in `item1.bin`, and `bytes` as its chart part. */
  function withChart(bytes: Uint8Array): WorkbookDocumentStore {
    const parts = new Map(fixture().parts);
    const binary = (partName: string, b: Uint8Array) => ({ kind: 'binary', partName, bytes: b });
    parts.set(BIN, binary(BIN, new TextEncoder().encode('<x/>')) as PackagePart);
    parts.set(CHART, binary(CHART, bytes) as PackagePart);
    return withSecond({ parts });
  }

  test('a chart that cannot be read refuses each command, and names no range', () => {
    const store = withChart(new Uint8Array([0, 1, 2, 3, 0xff]));
    for (const op of OPS) {
      const rejection = refused(store, op);
      expect(rejection).toMatchObject({
        code: 'sheet-range-blocked',
        subject: CHART,
        about: { kind: 'chart' },
        causeUnreadable: true,
      });
      expect(refusalText(rejection, englishText)).toBe(
        'The editor blocked this edit. It cannot check references in a chart.'
      );
    }
  });

  test('a chart that names a range of sheets says so, in the words of any edit', () => {
    const store = withChart(new TextEncoder().encode('<x>Data:Second!A1</x>'));
    for (const op of OPS) {
      const rejection = refused(store, op);
      expect(rejection.causeUnreadable).toBeUndefined();
      expect(refusalText(rejection, englishText)).toBe(
        'The editor blocked this edit because a chart refers to a range of sheets that the edit can change. Change that reference first.'
      );
    }
  });

  test('new words have no colon or semicolon outside a reference', () => {
    const texts = [
      UNCHECKED,
      refusalText({ code: 'sheet-range-blocked' }, englishText),
      refusalText(
        { code: 'sheet-range-blocked', about: { kind: 'chart' }, causeUnreadable: true },
        englishText
      ),
      refusalText(
        { code: 'sheet-range-blocked', about: { kind: 'linked-content', name: 'Data' } },
        englishText
      ),
    ];
    expect(texts[1]).toBe(
      'The editor blocked this edit because a reference to a range of sheets can change. Change that reference first.'
    );
    for (const text of texts) expect(text).not.toMatch(/[:;]/);
  });

  test('the words name no sheet when the refusal has none', () => {
    expect(
      refusalText({ code: 'structure-blocked', about: { kind: 'unchecked-link' } }, englishText)
    ).toBe(
      'The editor blocked this edit. It cannot check references in content linked from this workbook.'
    );
  });
});

describe('what the scan of linked content found', () => {
  const enc = (t: string) => new TextEncoder().encode(t);
  // A strict scan as `blockers.ts` builds it, reduced: bytes that start with NUL are not text.
  const scan: LinkScan = {
    part: (p) =>
      p.kind === 'binary' && (p.bytes[0] === 0 || /Data!/.test(new TextDecoder().decode(p.bytes))),
    text: (t) => t.includes('Data!'),
    unchecked: (p) => p.kind === 'binary' && p.bytes[0] === 0,
  };
  test('confirms text that names the sheet, and marks other content as unchecked', () => {
    const fx = fixture();
    const parts = (bytes: Uint8Array | undefined) => {
      const out = new Map(fx.parts);
      if (bytes) out.set(BIN, { kind: 'binary', partName: BIN, bytes } as PackagePart);
      else out.delete(BIN);
      return { parts: out };
    };
    const at = '/xl/drawings/drawing1.xml';
    expect(opaqueLink(parts(enc('<x>Data!A1</x>')), at, scan)).toEqual({
      subject: `${BIN} (${at})`,
      confirmed: true,
    });
    expect(opaqueLink(parts(new Uint8Array([0, 1, 2, 3, 0xff])), at, scan)).toEqual({
      subject: `${BIN} (${at})`,
      confirmed: false,
    });
    expect(opaqueLink(parts(undefined), at, scan)?.confirmed).toBe(false);
    expect(opaqueLink(parts(enc('<x/>')), at, scan)).toBeUndefined();
  });
});
