// The inventory of file variants before an edit (change `workbook-everyday-editing`, task 1.1):
// each variant that opens, the content that a save keeps without support, and the typed refusal
// of each file that does not open. A no-op save of each accepted variant keeps every part.

import { describe, expect, test } from 'bun:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import {
  COMPOUND_SCAN_BYTES,
  inspectWorkbookFile,
  packageFingerprints,
  readXlsx,
  saveXlsx,
  type WorkbookFileInventory,
} from '../index.ts';
import {
  OPAQUE,
  TYPES,
  compoundFile,
  editPackage,
  keptContentPackage,
  macroPackage,
  plainWorkbook,
  protectedTemplate,
  signedPackage,
  strictPackage,
  withMainType,
} from './file-variants.ts';

const inventory = (bytes: Uint8Array): WorkbookFileInventory => {
  const r = inspectWorkbookFile(bytes);
  if (!r.ok) throw new Error(`refused: ${r.code} ${r.detail ?? ''}`);
  return r;
};

describe('accepted variants', () => {
  test.each([
    ['workbook', plainWorkbook()],
    ['template', withMainType(plainWorkbook(), TYPES.template)],
    ['macroWorkbook', macroPackage(TYPES.macroWorkbook)],
    ['macroTemplate', macroPackage(TYPES.macroTemplate)],
  ] as const)('%s', (variant, bytes) => {
    const found = inventory(bytes);
    expect(found.variant).toBe(variant);
    expect(found.saveRefusal).toBeNull();
    const macros = found.features.find((f) => f.feature === 'macros');
    expect(macros ? macros.handling : null).toBe(variant.startsWith('macro') ? 'inert' : null);
  });

  test('an ArrayBuffer of the bytes gives the same inventory', () => {
    const bytes = plainWorkbook();
    expect(inspectWorkbookFile(bytes.slice().buffer)).toEqual(inspectWorkbookFile(bytes));
  });

  test('content that a save keeps without support is listed with its handling', () => {
    const found = inventory(keptContentPackage());
    expect(found.features.map((f) => [f.feature, f.handling, f.count])).toEqual([
      ['external-links', 'inert', 1],
      ['data-connections', 'inert', 1],
      ['query-tables', 'inert', 1],
      ['embedded-objects', 'inert', 1],
      ['controls', 'inert', 1],
      ['custom-xml', 'inert', 1],
      ['tables', 'kept', 1],
      ['pivot-tables', 'kept', 1],
      ['charts', 'kept', 1],
      ['comments', 'kept', 1],
    ]);
    expect(found.partsKeptAsBytes).toBeGreaterThanOrEqual(10);
  });

  test('a signed package lists the signature and refuses a save over it', () => {
    const found = inventory(signedPackage());
    expect(found.features).toContainEqual({
      feature: 'digital-signature',
      handling: 'breaks',
      count: 1,
    });
    expect(found.saveRefusal).toBe('signed-package');
  });

  test('an origin part with no signature relationship signs nothing', () => {
    // Part 2, 10.4.2: the origin part only points to the signatures; the signature
    // relationship from the origin (10.4.3) is what signs the package.
    const unsigned = editPackage(signedPackage(), (files) => {
      delete files['_xmlsignatures/_rels/origin.sigs.rels'];
    });
    const found = inventory(unsigned);
    expect(found.features.some((f) => f.feature === 'digital-signature')).toBe(false);
    expect(found.saveRefusal).toBeNull();
  });

  test('a protected template is a template with no refusal', () => {
    const found = inventory(protectedTemplate());
    expect(found.variant).toBe('template');
    expect(found.saveRefusal).toBeNull();
  });
});

describe('no-op save of each accepted variant', () => {
  test.each([
    ['workbook', plainWorkbook()],
    ['macro template', macroPackage(TYPES.macroTemplate)],
    ['kept content', keptContentPackage()],
    ['protected template', protectedTemplate()],
  ] as const)('%s keeps every part and reopens with the same inventory', (_, bytes) => {
    const read = readXlsx(bytes);
    if (!read.ok) throw new Error('read');
    const saved = saveXlsx(read.pkg);
    const reopened = readXlsx(saved);
    if (!reopened.ok) throw new Error('reopen');
    expect([...reopened.pkg.parts.keys()].sort()).toEqual([...read.pkg.parts.keys()].sort());
    expect(packageFingerprints(reopened.pkg)).toEqual(packageFingerprints(read.pkg));
    for (const [name, part] of read.pkg.parts)
      if (part.kind === 'binary') {
        const again = reopened.pkg.parts.get(name)!;
        expect(again.kind === 'binary' && again.bytes).toEqual(part.bytes);
      }
    expect(inspectWorkbookFile(saved)).toEqual(inspectWorkbookFile(bytes));
  });
});

describe('refused files', () => {
  test('an encrypted package in a compound file', () => {
    expect(inspectWorkbookFile(compoundFile(1024))).toEqual({
      ok: false,
      code: 'encrypted-package',
    });
  });

  test('another compound file, such as an older binary workbook', () => {
    expect(inspectWorkbookFile(compoundFile())).toEqual({ ok: false, code: 'compound-file' });
  });

  test('the encrypted stream check reads no more than its cap', () => {
    const far = compoundFile(COMPOUND_SCAN_BYTES + 16);
    expect(inspectWorkbookFile(far)).toEqual({ ok: false, code: 'compound-file' });
  });

  test('delimited text and empty input are not packages', () => {
    expect(inspectWorkbookFile(strToU8('id,name\n000123,=1+1\n'))).toEqual({
      ok: false,
      code: 'not-a-package',
    });
    expect(inspectWorkbookFile(new Uint8Array(0))).toEqual({ ok: false, code: 'not-a-package' });
  });

  test('a truncated archive is damaged', () => {
    const bytes = plainWorkbook();
    const r = inspectWorkbookFile(bytes.subarray(0, Math.floor(bytes.length / 2)));
    expect(r.ok === false && r.code).toBe('damaged-package');
  });

  test('a package with no content types part is damaged', () => {
    const files = unzipSync(plainWorkbook());
    delete files['[Content_Types].xml'];
    const r = inspectWorkbookFile(zipSync(files));
    expect(r).toEqual({ ok: false, code: 'damaged-package', detail: 'no-content-types' });
  });

  test('a malformed worksheet part is damaged and names the part', () => {
    const bytes = editPackage(plainWorkbook(), (files) => {
      files['xl/worksheets/sheet1.xml'] = strToU8('<worksheet><sheetData>');
    });
    const r = inspectWorkbookFile(bytes);
    expect(r.ok === false && r.code).toBe('damaged-package');
    expect(r.ok === false && r.detail).toContain('/xl/worksheets/sheet1.xml');
  });

  test('a binary workbook main part', () => {
    const r = inspectWorkbookFile(withMainType(plainWorkbook(), TYPES.binary));
    expect(r.ok === false && r.code).toBe('binary-workbook');
  });

  test('an add-in', () => {
    const r = inspectWorkbookFile(withMainType(plainWorkbook(), TYPES.addIn));
    expect(r.ok === false && r.code).toBe('add-in');
  });

  test('a Strict package', () => {
    const r = inspectWorkbookFile(strictPackage());
    expect(r.ok === false && r.code).toBe('strict-package');
  });

  test('a package with no workbook relationship', () => {
    const bytes = editPackage(plainWorkbook(), (files) => {
      files['_rels/.rels'] = strToU8(
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
      );
    });
    const r = inspectWorkbookFile(bytes);
    expect(r.ok === false && r.code).toBe('not-a-workbook');
  });

  test('a package past the entry limit', () => {
    const r = inspectWorkbookFile(plainWorkbook(), { maxEntries: 3, maxTotalBytes: 1 << 20 });
    expect(r.ok === false && r.code).toBe('package-too-large');
  });

  test('the opaque test bytes are a compound file header, so a macro part is never parsed', () => {
    expect(inspectWorkbookFile(OPAQUE)).toEqual({ ok: false, code: 'compound-file' });
  });
});
