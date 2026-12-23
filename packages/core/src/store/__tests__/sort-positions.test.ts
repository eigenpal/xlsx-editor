// The content that reads or writes the records of a sort by position (change
// `workbook-table-editing`, task 2.2; `table-edit/sort-positions.ts`). Each case runs through
// `sortTable` and through `sortWorksheetFilter`, over the same made-up payments
// (`worksheet-filter-helpers.ts`).
//
// A refused case leaves the package, the revision and the history as they were. For an allowed
// case, the test resolves each reference before and after the sort, and it must give the values
// of the same payments: a range the same set of values, a formula of a payment its own amount.
//
// ECMA-376 Part 1: data consolidation (`x:dataConsolidate`, 18.3.1.29, `x:dataRef`, 18.3.1.30),
// scenarios (18.3.1.76, `x:inputCells`, 18.3.1.52), smart tags (18.3.1.7), controls
// (`x:controlPr`, 18.3.1.20), linked shapes (`xdr:sp/@textlink`, 20.5.2.29), query parameters
// (18.13.6), pivot table locations (18.10.1.49) and defined names (18.2.5).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { tokenizeFormula } from '../formula/tokenizer.ts';
import { xmlPartOf } from '../package/package.ts';
import { child, textOf } from '../package/query.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import {
  AMOUNT,
  BANK,
  done,
  open,
  refusal,
  reload,
  savedXml,
  type BankOptions,
} from './worksheet-filter-helpers.ts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const INVOICES = '/xl/worksheets/sheet2.xml';

interface Path {
  readonly name: string;
  readonly open: (o: BankOptions) => WorkbookDocumentStore;
  readonly sort: (descending: boolean) => WorkbookOp;
}
const PATHS: readonly Path[] = [
  {
    name: 'worksheet filter',
    open,
    sort: (descending) => ({
      op: 'sortWorksheetFilter',
      sheet: 'Bank',
      keys: [{ colId: AMOUNT, descending }],
    }),
  },
  {
    name: 'table',
    open: (o) => open({ ...o, asTable: true }),
    sort: (descending) => ({
      op: 'sortTable',
      sheet: 'Bank',
      table: 'List',
      keys: [{ column: AMOUNT + 1, descending }],
    }),
  },
];
const ORDERS = { up: '311 313 312 310', down: '310 312 313 311' };

const cellsOf = (store: WorkbookDocumentStore, part: string) =>
  [...sheetIndex(xmlPartOf(store.package, part)!).cells.values()].map(({ row, col, el }) => ({
    row,
    col,
    value: (textOf(child(el, 'x:v')) || textOf(child(el, 'x:is'))).trim(),
    formula: textOf(child(el, 'x:f')),
  }));
const order = (store: WorkbookDocumentStore) =>
  cellsOf(store, BANK)
    .filter((x) => x.col === 1 && x.row >= 1 && x.row <= 4)
    .map((x) => x.value.slice(4))
    .join(' ');

/** The values that each reference of `text` names, as a sorted list for each reference. */
function resolved(store: WorkbookDocumentStore, text: string, host: string): string[][] {
  const read = tokenizeFormula(text);
  if (!read.ok) throw new Error(`${text}: ${read.problem}`);
  return read.tokens.flatMap((t) => {
    if (t.kind !== 'reference') return [];
    const part = (t.sheet?.sheets[0] ?? host) === 'Bank' ? BANK : INVOICES;
    const [a, b] = [t.from, t.to ?? t.from];
    return [
      cellsOf(store, part)
        .filter(
          (x) =>
            x.row >= (a.row?.index ?? 0) &&
            x.row <= (b.row?.index ?? Infinity) &&
            x.col >= (a.col?.index ?? 0) &&
            x.col <= (b.col?.index ?? Infinity)
        )
        .map((x) => x.value)
        .sort(),
    ];
  });
}
/** What each formula of a payment reads, by payment. */
const ownReads = (store: WorkbookDocumentStore) => {
  const cells = cellsOf(store, BANK);
  return new Map(
    cells
      .filter((x) => x.formula && x.row >= 1 && x.row <= 4)
      .map((x) => [
        cells.find((y) => y.row === x.row && y.col === 1)!.value,
        resolved(store, x.formula, 'Bank'),
      ])
  );
};

/** Both paths and both directions sort, and each of `reads` names the same values after it. */
function keeps(o: BankOptions, reads: readonly string[] = []) {
  for (const path of PATHS)
    for (const down of [false, true]) {
      const store = path.open(o);
      const before = [reads.map((text) => resolved(store, text, 'Invoices')), ownReads(store)];
      done(store, path.sort(down));
      for (const s of [store, reload(store)]) {
        expect([path.name, order(s)]).toEqual([path.name, down ? ORDERS.down : ORDERS.up]);
        expect([reads.map((text) => resolved(s, text, 'Invoices')), ownReads(s)]).toEqual(before);
      }
      store.undo();
      expect(order(store)).toBe('310 311 312 313');
    }
}
/** Both paths refuse with `code`, and the refusal names content of `kind`. */
function refuses(o: BankOptions, code: string, kind: string) {
  for (const path of PATHS) {
    const r = refusal(path.open(o), path.sort(false));
    expect([path.name, r.code, r.about?.kind]).toEqual([path.name, code, kind]);
  }
}

type Files = Record<string, string>;
/** Adds a relationship of the sheet `n`, or of the workbook. */
function relate(f: Files, n: number | 'book', id: string, type: string, target: string, more = '') {
  const name =
    n === 'book' ? 'xl/_rels/workbook.xml.rels' : `xl/worksheets/_rels/sheet${n}.xml.rels`;
  const rel = `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${more}/>`;
  f[name] = (
    f[name] ??
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  ).replace('</Relationships>', `${rel}</Relationships>`);
}
function addPart(f: Files, name: string, type: string, xml: string) {
  f[name] = xml;
  f['[Content_Types].xml'] = f['[Content_Types].xml']!.replace(
    '</Types>',
    `<Override PartName="/${name}" ContentType="${type}"/></Types>`
  );
}
/** `xml` after the cells of the sheet `Invoices`. */
const onInvoices = (xml: string) => (f: Files) => {
  const name = INVOICES.slice(1);
  f[name] = f[name]!.replace('</sheetData>', `</sheetData>${xml}`);
};
const consolidate = (attrs: string, more = '') =>
  `<dataConsolidate${more}><dataRefs count="1"><dataRef xmlns:r="${R}" ${attrs}/></dataRefs></dataConsolidate>`;
const LATER = row(8, [c('A8', 'Rate'), c('D8', 7)]) + row(9, [c('A9', 'Next'), c('D9', 9)]);

describe('data consolidation', () => {
  const unsafe: readonly (readonly [string, string, string?])[] = [
    ['some of the payments', 'ref="A2:D3" sheet="Bank"'],
    ['one payment, with absolute rows', 'ref="$A$3:$D$3" sheet="BANK"'],
    ['every payment, which are combined by position', 'ref="A1:D5" sheet="Bank"'],
    ['every payment, with labels', 'ref="B1:D5" sheet="Bank"', ' leftLabels="1" startLabels="1"'],
    ['one column of every payment', 'ref="D1:D100" sheet="Bank"'],
    ['an escaped sheet name', 'ref="A2:D3" sheet="Ban_x006B_"'],
    ['a range with no sheet', 'ref="A2:D3"'],
    ['a range that does not read', 'ref="A2:" sheet="Bank"'],
    ['no source', ''],
    ['a name of some payments', 'name="Some"'],
    ['a name of every payment', 'name="EVERY"'],
    ['a name of a name', 'name="Chain"'],
    ['a name that computes its range', 'name="Moving"'],
    ['a name that the workbook does not hold', 'name="Lost"'],
    ['a relationship that is not external', 'r:id="rId77" ref="A2:D3" sheet="Bank"'],
  ];
  const names =
    '<definedName name="Every">Bank!$A$1:$D$5</definedName>' +
    '<definedName name="Rates">Bank!$A$8:$D$9</definedName>' +
    '<definedName name="Far">Invoices!$A$1:$B$3</definedName>';
  for (const [name, attrs, more] of unsafe)
    test(`refuses ${name}`, () => {
      const xml = consolidate(attrs, more);
      const extra = {
        Some: '<definedName name="Some">Bank!$A$2:$D$3</definedName>',
        Chain: '<definedName name="Chain">Every</definedName>',
        Moving: '<definedName name="Moving">OFFSET(Invoices!$A$1,0,0)</definedName>',
      }[/name="(\w+)"/.exec(attrs)?.[1] ?? ''];
      // A name that no sort accepts is refused as a name, before the consolidation.
      const kind = extra ? 'defined-name' : 'sheet-content';
      refuses({ names: names + (extra ?? ''), files: onInvoices(xml) }, 'table-reference', kind);
    });

  test('refuses a source of the sorted sheet, also inside alternate content', () => {
    const xml = consolidate('ref="A2:D3" sheet="Bank"');
    const inBank = (content: string): BankOptions => ({
      files: (f) => {
        const name = BANK.slice(1);
        const at = f[name]!.includes('<autoFilter')
          ? /<autoFilter[^>]*(?:\/>|><\/autoFilter>)/
          : /<\/sheetData>/;
        f[name] = f[name]!.replace(at, (m) => m + content);
      },
    });
    refuses(inBank(xml), 'table-reference', 'sheet-content');
    const wrapped = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback>${xml}</mc:Fallback></mc:AlternateContent>`;
    refuses({ files: onInvoices(wrapped) }, 'table-reference', 'sheet-content');
  });

  test('the name of the sorted table is a source of its records', () => {
    const o = { asTable: true, files: onInvoices(consolidate('name="List"')) };
    const r = refusal(open(o), PATHS[1]!.sort(false));
    expect([r.code, r.about?.kind]).toEqual(['table-reference', 'sheet-content']);
  });

  const safe: readonly (readonly [string, string, string])[] = [
    ['another sheet', 'ref="A1:B3" sheet="Invoices"', 'Invoices!A1:B3'],
    ['rows below the payments', 'ref="A8:D9" sheet="Bank"', 'Bank!A8:D9'],
    ['the header row', 'ref="A1:D1" sheet="Bank"', 'Bank!A1:D1'],
    ['columns beside the payments', 'ref="H1:J5" sheet="Bank"', 'Bank!H1:J5'],
    ['a name of rows below the payments', 'name="Rates"', 'Bank!A8:D9'],
    ['a name of another sheet', 'name="Far"', 'Invoices!A1:B3'],
    ['another workbook', 'r:id="rId9" ref="A2:D3" sheet="Bank"', 'Invoices!A1'],
  ];
  for (const [name, attrs, range] of safe)
    test(`allows ${name}, which gives the same data`, () => {
      const xml = consolidate(attrs);
      keeps(
        {
          names,
          after: LATER,
          files: (f) => {
            onInvoices(xml)(f);
            relate(f, 2, 'rId9', 'externalLinkPath', 'other.xlsx', ' TargetMode="External"');
          },
        },
        [range]
      );
      const store = open({
        names,
        after: LATER,
        files: onInvoices(xml.replace(/r:id="\w+" /, '')),
      });
      if (!attrs.includes('r:id')) {
        done(store, PATHS[0]!.sort(false));
        expect(savedXml(store, INVOICES)).toContain(`<dataRef xmlns:r="${R}" ${attrs}/>`);
      }
    });
});

describe('other content that names a payment by position', () => {
  test('scenario input and result cells', () => {
    const scenarios = (input: string, result: string) => ({
      protection: `<scenarios${result && ` sqref="${result}"`}><scenario name="s" count="1"><inputCells r="${input}" val="1"/></scenario></scenarios>`,
    });
    refuses(scenarios('D3', ''), 'table-unverified', 'sheet-content');
    refuses(scenarios('H9', 'D8 D3'), 'table-unverified', 'sheet-content');
    keeps(scenarios('H9', 'D8'));
    keeps(scenarios('H9', ''));
  });

  test('a smart tag', () => {
    const tag = (ref: string): BankOptions => ({
      files: (f) => {
        const name = BANK.slice(1);
        const xml = `<smartTags><cellSmartTags r="${ref}"><cellSmartTag type="0"/></cellSmartTags></smartTags>`;
        f[name] = f[name]!.replace(/(<tableParts|<\/worksheet>)/, `${xml}$1`);
      },
    });
    refuses(tag('B3'), 'table-unverified', 'sheet-content');
    keeps(tag('B9'));
  });

  test('a shape of another sheet that shows a cell', () => {
    const shape = (link: string): BankOptions => ({
      after: LATER,
      files: (f) => {
        onInvoices(`<drawing xmlns:r="${R}" r:id="rId5"/>`)(f);
        relate(f, 2, 'rId5', 'drawing', '../drawings/drawing1.xml');
        addPart(
          f,
          'xl/drawings/drawing1.xml',
          'application/vnd.openxmlformats-officedocument.drawing+xml',
          '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor>' +
            `<xdr:sp textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="2" name="Bank!D3"/></xdr:nvSpPr><xdr:txBody><a:p><a:r><a:t>See Bank!D3</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:absoluteAnchor></xdr:wsDr>`
        );
      },
    });
    for (const link of ['Bank!$D$3', '=Bank!$D$2:$D$5', "'Bank'!D5"])
      refuses(shape(link), 'table-reference', 'linked-drawing');
    // The words and the name of the shape are not a reference.
    keeps(shape('Bank!$D$9'), ['Bank!$D$9']);
    keeps(shape('$D$3'), ['Invoices!$D$3']);
  });

  test('a control of another sheet', () => {
    const listed = (attrs: string) => ({
      after: LATER,
      files: onInvoices(
        `<controls><control xmlns:r="${R}" shapeId="1" r:id="rId8"><controlPr ${attrs}/></control></controls>`
      ),
    });
    refuses(listed('linkedCell="Bank!$D$3"'), 'table-reference', 'control');
    // The place of an item in the list of a control is its value.
    refuses(listed('listFillRange="Bank!$B$2:$B$5"'), 'table-reference', 'control');
    keeps(listed('linkedCell="Bank!$D$9" listFillRange="$A$1:$A$3"'), ['Bank!$D$9', 'A1:A3']);

    const props = (attrs: string): BankOptions => ({
      after: LATER,
      files: (f) => {
        relate(f, 2, 'rId8', 'ctrlProp', '../ctrlProps/ctrlProp1.xml');
        addPart(
          f,
          'xl/ctrlProps/ctrlProp1.xml',
          'application/xml',
          `<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ${attrs}/>`
        );
      },
    });
    refuses(props('fmlaLink="Bank!$D$3"'), 'table-reference', 'control');
    refuses(props('fmlaRange="Bank!$B$2:$B$5"'), 'table-reference', 'control');
    keeps(props('fmlaLink="Bank!$D$9"'), ['Bank!$D$9']);

    const legacy = (link: string, close = '</xml>'): BankOptions => ({
      after: LATER,
      files: (f) => {
        relate(f, 2, 'rId8', 'vmlDrawing', '../drawings/vmlDrawing1.vml');
        addPart(
          f,
          'xl/drawings/vmlDrawing1.vml',
          'application/vnd.openxmlformats-officedocument.vmlDrawing',
          `<xml xmlns:x="urn:schemas-microsoft-com:office:excel"><x:ClientData><x:FmlaLink>${link}</x:FmlaLink></x:ClientData>${close}`
        );
      },
    });
    refuses(legacy('Bank!$D$3'), 'table-reference', 'control');
    // A legacy drawing that is not well formed is read as text.
    refuses(legacy('Bank!$D$3', '<br>'), 'table-reference', 'control');
    keeps(legacy('Bank!$D$9'), ['Bank!$D$9']);
  });

  test('a query parameter, and another workbook part that names the sheet', () => {
    const query = (parameter: string, more = ''): BankOptions => ({
      after: LATER,
      files: (f) => {
        relate(f, 'book', 'rIdC', 'connections', 'connections.xml');
        addPart(
          f,
          'xl/connections.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml',
          `<connections xmlns="${X}"><connection id="1" refreshedVersion="1"${more}><parameters count="1"><parameter parameterType="cell" cell="${parameter}"/></parameters></connection></connections>`
        );
      },
    });
    refuses(query('Bank!$C$3'), 'table-reference', 'workbook-content');
    refuses(query('$C$3'), 'table-reference', 'workbook-content');
    refuses(query('Invoices!$A$2', ' odcFile="Bank!A2"'), 'table-reference', 'workbook-content');
    keeps(query('Bank!$D$8'), ['Bank!$D$8']);
    keeps(query('Invoices!$A$2'), ['Invoices!$A$2']);
  });

  test('a pivot table on the rows of the payments', () => {
    const report = (ref: string): BankOptions => ({
      after: LATER,
      files: (f) => {
        relate(f, 1, 'rIdP', 'pivotTable', '../pivotTables/pivotTable1.xml');
        addPart(
          f,
          'xl/pivotTables/pivotTable1.xml',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml',
          `<pivotTableDefinition xmlns="${X}" name="P" cacheId="1" dataCaption="V"><location ref="${ref}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`
        );
      },
    });
    refuses(report('A2:D4'), 'table-overlap', 'pivot-table');
    refuses(report('F4:G9'), 'table-overlap', 'pivot-table');
    keeps(report('A12:B14'));
  });
});

describe('formulas and names that a sort allows read the same payments', () => {
  test('totals of another sheet', () => {
    for (const other of [
      'SUM(Bank!D2:D5)',
      'SUM(Bank!$D:$D)-Bank!D8',
      'SUBTOTAL(109,Bank!D1:D9)',
      'MAX(Bank!$D$2:$D$5)/COUNTA(Bank!B2:B5)',
      'Bank!D1&Bank!$A$9',
    ])
      keeps({ other, after: LATER }, [other]);
  });

  test('names, also inside a total', () => {
    const names =
      '<definedName name="Amounts">Bank!$D$2:$D$5</definedName><definedName name="Rate">Bank!$D$8</definedName>';
    keeps({ names, after: LATER, other: 'SUM(Amounts)' }, ['Bank!$D$2:$D$5', 'Bank!$D$8']);
  });

  test('a formula of a payment, with an absolute cell outside the payments', () => {
    const cells = Object.fromEntries(
      [2, 3, 4, 5].map((r) => [`A${r}`, c(`A${r}`, 1, { f: `ROUND($D${r}*Bank!$D$8,2)+D${r}` })])
    );
    keeps({ cells, after: LATER });
  });

  test('a name with a relative row is refused: it names other rows for each cell that uses it', () => {
    for (const text of ['Bank!$D2:$D5', 'Bank!$D9', 'Bank!2:5'])
      refuses(
        { names: `<definedName name="Shift">${text}</definedName>` },
        'table-reference',
        'defined-name'
      );
    // Whole columns have no row that can shift.
    keeps({ names: '<definedName name="All">Bank!D:D</definedName>', other: 'SUM(All)' }, [
      'Bank!D:D',
    ]);
  });

  test('a data table that writes its input to a payment', () => {
    const table = `<c r="F9"><f t="dataTable" ref="F9:F10" dt2D="0" dtr="0" r1="D3"/><v>1</v></c>`;
    for (const path of PATHS)
      expect(refusal(path.open({ after: row(9, [table]) }), path.sort(false)).code).toBe(
        'table-reference'
      );
  });
});
