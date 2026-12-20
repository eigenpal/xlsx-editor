// These tiny workbooks keep a cached x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96).
// The probes supply the replacement results. No reader evaluates an x:f
// (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
import { readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import {
  readXlsx,
  xmlPartOf,
  workbookIndex,
  sheetIndex,
} from '../../../../packages/core/src/store/index.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';

export const A1 = { row: 0, col: 0 };
export const B1 = { row: 0, col: 1 };
export const RANGE = { top: 0, left: 0, bottom: 0, right: 1 };
export const CURRENT = {
  row: 0,
  col: 0,
  state: 'current',
  text: '12.25',
  valueKind: 'number',
} as const;

export function book(kind: 'formula' | 'other' | 'literal' | 'array' | 'wrapped' = 'formula') {
  const wrapped = kind === 'wrapped';
  const output =
    kind === 'array'
      ? '<c r="A1"><f t="array" ref="A1:B1">C1:D1</f><v>1</v></c>'
      : kind === 'literal'
        ? c('A1', 1)
        : wrapped
          ? c('A1', 'x', { f: 'B1', s: 1, t: 'str' })
          : c('A1', kind === 'other' ? 8 : 1, { f: 'B1*2' });
  const input = wrapped ? c('B1', 0, { t: 's', s: 1 }) : c('B1', kind === 'other' ? 4 : 3);
  return buildXlsx({
    sheets: [
      {
        name: 'Items',
        rows: row(1, [output, input]) + row(9, [c('A9', 99)]),
        afterMerges:
          '<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" ' +
          'priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>',
      },
    ],
    styles: {
      dxfs: ['<dxf><font><b/></font></dxf>'],
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>',
      ],
      numFmts: ['<numFmt numFmtId="164" formatCode="0.0000"/>'],
    },
    strings: wrapped ? ['X', 'Unused'] : [],
  });
}

export function unpack(bytes: Uint8Array) {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('open');
  const { pkg } = read;
  const index = workbookIndex(pkg);
  const entry = index?.sheets[0];
  const part = xmlPartOf(pkg, entry?.partName);
  if (!index || !entry || !part) throw new Error('sheet');
  return { pkg, index, entry, part, sheet: sheetIndex(part) };
}

export function fonts(): FontSource[] {
  const dir = resolve(import.meta.dir, '../../../../packages/core');
  const source = dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', dir));
  return [
    {
      family: 'Carlito',
      bold: false,
      italic: false,
      origin: 'substitute',
      bytes: new Uint8Array(readFileSync(join(source, 'assets', 'Carlito-Regular.ttf'))),
    },
  ];
}

// No browser, surface, font download, real transport or system timers.
export async function loaded(bytes: Uint8Array) {
  const editor = createXlsxEditor({ fonts: fonts() });
  try {
    await editor.load(bytes);
    const edits = editingOf(editor);
    const target = edits?.target;
    const part = target && xmlPartOf(target.pkg, target.entry.partName);
    if (!edits || !target || !part) throw new Error('target');
    return { editor, edits, target, part };
  } catch (error) {
    editor.destroy();
    throw error;
  }
}
