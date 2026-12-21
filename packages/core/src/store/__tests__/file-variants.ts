// Synthetic file variants for the file safety tests of the change `workbook-everyday-editing`
// (task 1.1): each supported package variant, a package with content that a save keeps without
// support, a signed package, a protected template, and damaged or unsupported files. Each is
// built here from text, so no workbook of a user or of another application is involved.

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';

const SML = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const TYPES = {
  workbook: `${SML}sheet.main+xml`,
  template: `${SML}template.main+xml`,
  macroWorkbook: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  macroTemplate: 'application/vnd.ms-excel.template.macroEnabled.main+xml',
  binary: 'application/vnd.ms-excel.sheet.binary.macroEnabled.main',
  addIn: 'application/vnd.ms-excel.addin.macroEnabled.main+xml',
} as const;

/** Bytes that stand for a binary part (a macro project, an embedded object). Nothing runs them. */
export const OPAQUE = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 7, 7, 7]);

type Files = Record<string, Uint8Array>;

const text = (files: Files, name: string) => strFromU8(files[name]!);
const put = (files: Files, name: string, value: string) => {
  files[name] = strToU8(value);
};

/** Edit the files of a package and zip them again. */
export function editPackage(bytes: Uint8Array, edit: (files: Files) => void): Uint8Array {
  const files = unzipSync(bytes);
  edit(files);
  return zipSync(files, { level: 6 });
}

/** Set the content type of `xl/workbook.xml`. */
export function withMainType(bytes: Uint8Array, type: string): Uint8Array {
  return editPackage(bytes, (files) => {
    put(
      files,
      '[Content_Types].xml',
      text(files, '[Content_Types].xml').replace(`${SML}sheet.main+xml`, type)
    );
  });
}

/** Add a relationship to the relationships part `rels`, creating the part when absent. */
function addRel(
  files: Files,
  rels: string,
  id: string,
  type: string,
  target: string,
  external = false
) {
  const head =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  const now = files[rels] ? text(files, rels) : head;
  put(
    files,
    rels,
    now.replace(
      '</Relationships>',
      `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/></Relationships>`
    )
  );
}

/** Add a `Default` or `Override` content type. */
function addType(files: Files, entry: string) {
  put(
    files,
    '[Content_Types].xml',
    text(files, '[Content_Types].xml').replace('</Types>', `${entry}</Types>`)
  );
}

/** A small workbook: two sheets, a formula, a defined name, and a number format. */
export function plainWorkbook(extra: Partial<FixtureWorkbook> = {}): Uint8Array {
  return buildXlsx({
    sheets: [
      {
        name: 'Input',
        rows: row(1, [c('A1', 'Item'), c('B1', 10)]) + row(2, [c('A2', 'Tax'), c('B2', 0.2)]),
      },
      { name: 'Total', rows: row(1, [c('A1', 12, { f: 'Input!B1*(1+Input!B2)' })]) },
    ],
    definedNames: '<definedName name="Rate">Input!$B$2</definedName>',
    styles: {
      numFmts: ['<numFmt numFmtId="164" formatCode="0.00%"/>'],
      cellXfs: [
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
    ...extra,
  });
}

/** A workbook with a macro part, of `type` (a macro-enabled workbook or template). */
export function macroPackage(type: string): Uint8Array {
  return editPackage(withMainType(plainWorkbook(), type), (files) => {
    addType(files, '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>');
    addRel(
      files,
      'xl/_rels/workbook.xml.rels',
      'rIdVba',
      'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
      'vbaProject.bin'
    );
    files['xl/vbaProject.bin'] = OPAQUE;
  });
}

/**
 * A workbook with each kind of content that a save keeps without support: an external link, a
 * data connection, a query table, an embedded object, a control, custom XML, a table, a pivot
 * table, a chart, comments, and a drawing. The parts are minimal and opaque to the engine.
 */
export function keptContentPackage(): Uint8Array {
  return editPackage(plainWorkbook(), (files) => {
    const wb = 'xl/_rels/workbook.xml.rels';
    const sheet = 'xl/worksheets/_rels/sheet1.xml.rels';
    const opaque = (name: string, type: string) => {
      files[name] = OPAQUE;
      addType(files, `<Override PartName="/${name}" ContentType="${type}"/>`);
    };
    opaque('xl/externalLinks/externalLink1.xml', `${SML}externalLink+xml`);
    addRel(files, wb, 'rIdE1', `${DOC_REL}/externalLink`, 'externalLinks/externalLink1.xml');
    opaque('xl/connections.xml', `${SML}connections+xml`);
    addRel(files, wb, 'rIdC1', `${DOC_REL}/connections`, 'connections.xml');
    opaque('xl/queryTables/queryTable1.xml', `${SML}queryTable+xml`);
    addRel(files, sheet, 'rIdQ1', `${DOC_REL}/queryTable`, '../queryTables/queryTable1.xml');
    files['xl/embeddings/oleObject1.bin'] = OPAQUE;
    addRel(files, sheet, 'rIdO1', `${DOC_REL}/oleObject`, '../embeddings/oleObject1.bin');
    files['xl/activeX/activeX1.bin'] = OPAQUE;
    addRel(files, sheet, 'rIdX1', `${DOC_REL}/control`, '../activeX/activeX1.bin');
    opaque('customXml/item1.xml', 'application/xml');
    addRel(files, wb, 'rIdCx1', `${DOC_REL}/customXml`, '../customXml/item1.xml');
    opaque('xl/tables/table1.xml', `${SML}table+xml`);
    addRel(files, sheet, 'rIdT1', `${DOC_REL}/table`, '../tables/table1.xml');
    opaque('xl/pivotTables/pivotTable1.xml', `${SML}pivotTable+xml`);
    addRel(files, sheet, 'rIdP1', `${DOC_REL}/pivotTable`, '../pivotTables/pivotTable1.xml');
    opaque('xl/comments1.xml', `${SML}comments+xml`);
    addRel(files, sheet, 'rIdCm1', `${DOC_REL}/comments`, '../comments1.xml');
    opaque(
      'xl/charts/chart1.xml',
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
    );
    addRel(
      files,
      'xl/drawings/_rels/drawing9.xml.rels',
      'rIdCh1',
      `${DOC_REL}/chart`,
      '../charts/chart1.xml'
    );
  });
}

/** A package with a Digital Signature Origin part and one signature part. */
export function signedPackage(): Uint8Array {
  return editPackage(plainWorkbook(), (files) => {
    addType(
      files,
      '<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/>'
    );
    addType(
      files,
      '<Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/>'
    );
    files['_xmlsignatures/origin.sigs'] = new Uint8Array(0);
    put(
      files,
      '_xmlsignatures/sig1.xml',
      '<?xml version="1.0" encoding="UTF-8"?><Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>'
    );
    addRel(
      files,
      '_rels/.rels',
      'rIdSig',
      'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin',
      '_xmlsignatures/origin.sigs'
    );
    addRel(
      files,
      '_xmlsignatures/_rels/origin.sigs.rels',
      'rIdS1',
      'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature',
      'sig1.xml'
    );
  });
}

/**
 * A protected template: workbook structure locked, the `Form` sheet protected, its input cells
 * B2:B3 unlocked (cell format 1), a formula in B4 (cell format `totalFormat`), a defined name, a number format, and a custom
 * XML part that the engine does not model.
 */
export function protectedTemplate(type: string = TYPES.template, totalFormat = 2): Uint8Array {
  const bytes = buildXlsx({
    sheets: [
      {
        name: 'Form',
        rows:
          row(1, [c('A1', 'Quantity'), c('B1', 'Value')]) +
          row(2, [c('A2', 'Units'), c('B2', 4, { s: 1 })]) +
          row(3, [c('A3', 'Price'), c('B3', 2.5, { s: 1 })]) +
          row(4, [c('A4', 'Total'), c('B4', 10, { f: 'B2*B3', s: totalFormat })]),
        beforeMerges: '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="1"/>',
      },
    ],
    workbookProtection: 'lockStructure="1"',
    definedNames: '<definedName name="Units">Form!$B$2</definedName>',
    styles: {
      numFmts: ['<numFmt numFmtId="164" formatCode="#,##0.00"/>'],
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
    extraParts: [
      [
        'customXml/item1.xml',
        '',
        strToU8('<?xml version="1.0"?><data xmlns="urn:example:form"><id>7</id></data>'),
      ],
    ],
  });
  return withMainType(bytes, type);
}

/** A compound file header, with the encrypted package stream name at `at` when given. */
export function compoundFile(at?: number, size = 4096): Uint8Array {
  const bytes = new Uint8Array(Math.max(size, (at ?? 0) + 64));
  bytes.set(OPAQUE.subarray(0, 8), 0);
  if (at !== undefined) {
    const name = 'EncryptedPackage';
    for (let i = 0; i < name.length; i += 1) bytes[at + i * 2] = name.charCodeAt(i);
  }
  return bytes;
}

/** A package whose main part uses the Strict relationship and namespace. */
export function strictPackage(): Uint8Array {
  return editPackage(plainWorkbook(), (files) => {
    const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';
    put(
      files,
      '_rels/.rels',
      text(files, '_rels/.rels').replace(`${DOC_REL}/officeDocument`, strict)
    );
    put(
      files,
      'xl/workbook.xml',
      text(files, 'xl/workbook.xml').replace(
        'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
        'http://purl.oclc.org/ooxml/spreadsheetml/main'
      )
    );
  });
}

/**
 * Packages that read, but that the editor does not open: no worksheet part, every sheet hidden
 * or very hidden (`ST_SheetState`), and an empty sheet collection. Each is a negative control of
 * `checkOutput`.
 */
export function unopenableVariants(): Record<string, Uint8Array> {
  const workbook = (edit: (xml: string) => string) =>
    editPackage(plainWorkbook(), (files) =>
      put(files, 'xl/workbook.xml', edit(text(files, 'xl/workbook.xml')))
    );
  return {
    'no worksheet part': editPackage(plainWorkbook(), (files) => {
      for (const name of Object.keys(files))
        if (name.startsWith('xl/worksheets/sheet')) delete files[name];
    }),
    'every sheet hidden': workbook((xml) => xml.replaceAll('<sheet ', '<sheet state="hidden" ')),
    'every sheet very hidden': workbook((xml) =>
      xml.replaceAll('<sheet ', '<sheet state="veryHidden" ')
    ),
    'no sheet': workbook((xml) => xml.replace(/<sheets>.*?<\/sheets>/s, '<sheets/>')),
  };
}
