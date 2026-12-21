/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Reopen verification of saved copies (server task 2.5). A small trusted corpus of unchanged and
// edited saves, and of failed saves, over one synthetic workbook from the fixture builder. Each
// saved copy is read twice:
//
// - by the independent package reader of `reopen-inspect.test.ts`, which shares no code with the
//   writer or the core reader;
// - by the product reopen path: the workbook snapshot, a stored page, and a new writer session.
//
// The corpus covers shared formulas (`ST_CellFormulaType` shared, ECMA-376 Part 1, 18.18.6, and
// `x:f`, 18.3.1.40), typed caches (`x:v`, 18.3.1.96, with `ST_CellType`, 18.18.11: number, string,
// boolean, error, shared string), the shared string table (`x:sst`, 18.4.9), the calculation flags
// (`x:calcPr`, `CT_CalcPr`, 18.2.2, and `x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79), the
// calculation chain (`x:calcChain`, 18.6.2), and unknown content: an extension (`x:ext`, 18.2.7)
// and an unknown part. It has no external relationship and no embedded object. Every result is
// supplied: no evaluator runs. The exported `CORPUS` also feeds a private generator of copies for
// manual reopen checks; this file writes nothing.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, NS_X, row } from '../../../../../scripts/fixtures/builder.ts';
import type { SessionGeneration } from '../../workbook-command/types';
import { createResultLedger, type ResultLedger } from '../../workbook-results/ledger';
import type { SuppliedResult } from '../../workbook-results/types';
import { readStoredPage } from '../../workbook-source/read-pages';
import { openWorkbookSnapshot } from '../../workbook-source/snapshot';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';
import { saveWorkbookCopy, type SaveCopyLimits, type SaveCopyResult } from '../save-copy';
import {
  calcFlags,
  type CellXml,
  crc32,
  decode,
  type Inspection,
  inspect,
  readPackage,
  relationshipFacts,
  sheetFlags,
  writePackage,
  type XmlNode,
} from './reopen-inspect.test.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

// ---------------------------------------------------------------- the corpus

const UNKNOWN_NS = 'urn:eigenpal:test:unknown';
/** An extension of the Totals worksheet that no reader knows (18.2.7). */
const UNKNOWN_URI = '{6A1B2C3D-0000-4000-8000-00000000E1E1}';
export const UNKNOWN_EXT =
  `<ext uri="${UNKNOWN_URI}">` + `<u:keep xmlns:u="${UNKNOWN_NS}" mark="sentinel-1"/></ext>`;
/** An unknown part with an unknown relationship type from the workbook. Internal only. */
export const UNKNOWN_PART = '/xl/eigenpal-test/sentinel.xml';
export const UNKNOWN_TYPE = 'application/vnd.eigenpal.test-sentinel+xml';
export const UNKNOWN_REL = 'urn:eigenpal:test:sentinel';
export const CHAIN_PART = '/xl/calcChain.xml';
const CHAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
const CHAIN_REL = `${REL}calcChain`;
const UNKNOWN_BYTES = new TextEncoder().encode(
  `<?xml version="1.0" encoding="UTF-8"?><sentinel xmlns="${UNKNOWN_NS}">keep-me</sentinel>`
);
const CHAIN = new TextEncoder().encode(
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="${NS_X}">` +
    '<c r="B1" i="2"/><c r="C1"/><c r="D1"/><c r="E1"/><c r="F1"/><c r="G1"/><c r="H1"/>' +
    '<c r="B3"/><c r="B4"/><c r="B5"/></calcChain>'
);

/**
 * The corpus workbook. `Inputs`: A1 = 2, A2 = 3, A4 and A5 shared strings. `Totals`: one formula
 * of each cache type in row 1, and the shared group B3:B5 = Inputs!A1*10 down. `Notes`: one shared
 * string. A calculation chain, an unknown extension and an unknown part.
 */
export function corpusBook(calcPr = 'calcId="191029"'): Uint8Array {
  return buildXlsx({
    calcPr,
    strings: ['alpha', 'beta & <gamma>'],
    sheets: [
      {
        name: 'Inputs',
        rows:
          row(1, [c('A1', 2)]) +
          row(2, [c('A2', 3)]) +
          row(4, [c('A4', '0', { t: 's' })]) +
          row(5, [c('A5', '1', { t: 's' })]),
      },
      {
        name: 'Totals',
        rows:
          row(1, [
            '<c r="B1"><f>SUM(Inputs!A1:A3)</f><v>5</v></c>',
            '<c r="C1"><f>B1*2</f><v>10</v></c>',
            '<c r="D1"><f>7*7</f><v>49</v></c>',
            '<c r="E1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>',
            '<c r="F1" t="b"><f>1=1</f><v>1</v></c>',
            '<c r="G1" t="e"><f>1/0</f><v>#DIV/0!</v></c>',
            '<c r="H1" t="str"><f>Inputs!A4</f><v>alpha</v></c>',
          ]) +
          row(3, ['<c r="B3"><f t="shared" ref="B3:B5" si="0">Inputs!A1*10</f><v>20</v></c>']) +
          row(4, ['<c r="B4"><f t="shared" si="0"/><v>30</v></c>']) +
          row(5, ['<c r="B5"><f t="shared" si="0"/><v>0</v></c>']),
        ext: UNKNOWN_EXT,
      },
      { name: 'Notes', rows: row(1, [c('A1', '0', { t: 's' })]) },
    ],
    extraParts: [
      [UNKNOWN_PART.slice(1), UNKNOWN_TYPE, UNKNOWN_BYTES, UNKNOWN_REL],
      [CHAIN_PART.slice(1), CHAIN_TYPE, CHAIN, CHAIN_REL],
    ],
  });
}

/** The formulas of the corpus: they must survive every save unchanged. */
export const FORMULAS: Record<string, Pick<CellXml, 'f' | 'ft' | 'ref' | 'si'>> = {
  'Totals!B1': { f: 'SUM(Inputs!A1:A3)', ft: null, ref: null, si: null },
  'Totals!C1': { f: 'B1*2', ft: null, ref: null, si: null },
  'Totals!D1': { f: '7*7', ft: null, ref: null, si: null },
  'Totals!E1': { f: '"a"&"b"', ft: null, ref: null, si: null },
  'Totals!F1': { f: '1=1', ft: null, ref: null, si: null },
  'Totals!G1': { f: '1/0', ft: null, ref: null, si: null },
  'Totals!H1': { f: 'Inputs!A4', ft: null, ref: null, si: null },
  'Totals!B3': { f: 'Inputs!A1*10', ft: 'shared', ref: 'B3:B5', si: '0' },
  'Totals!B4': { f: '', ft: 'shared', ref: null, si: '0' },
  'Totals!B5': { f: '', ft: 'shared', ref: null, si: '0' },
};

/** A stored cache: the cell type (null for a number) and the `x:v` text. */
type Cache = readonly [t: string | null, v: string];
/** The caches of the input, by cell. */
export const INPUT_CACHES: Record<string, Cache> = {
  'Inputs!A1': [null, '2'],
  'Inputs!A2': [null, '3'],
  'Inputs!A4': ['s', '0'],
  'Inputs!A5': ['s', '1'],
  'Totals!B1': [null, '5'],
  'Totals!C1': [null, '10'],
  'Totals!D1': [null, '49'],
  'Totals!E1': ['str', 'ab'],
  'Totals!F1': ['b', '1'],
  'Totals!G1': ['e', '#DIV/0!'],
  'Totals!H1': ['str', 'alpha'],
  'Totals!B3': [null, '20'],
  'Totals!B4': [null, '30'],
  'Totals!B5': [null, '0'],
  'Notes!A1': ['s', '0'],
};

const SESSION = 'corpus-session' as SessionGeneration;

function writerOf(bytes: Uint8Array): WorkbookWriter {
  const opened = openWriter(bytes, 1);
  if (!opened.ok) throw new Error(opened.refusal);
  return opened.writer;
}

function ledgerOf(w: WorkbookWriter): ResultLedger {
  const made = createResultLedger({ generation: SESSION, writerToken: 1, view: w.view()! });
  if (!made.ok) throw new Error(made.code);
  return made.ledger;
}

/** The journal sequence of each writer: one more for each commit. */
const sequences = new WeakMap<WorkbookWriter, number>();

function commit(w: WorkbookWriter, prepared: ReturnType<WorkbookWriter['prepare']>): void {
  if (!prepared.ok) throw new Error(prepared.code);
  const sequence = (sequences.get(w) ?? 0) + 1;
  sequences.set(w, sequence);
  const done = w.commit(prepared.ticket, { sequence });
  if (!done.ok) throw new Error(done.fault);
}

type Input = { type: 'number'; value: number } | { type: 'string'; value: string };

function edit(w: WorkbookWriter, ledger: ResultLedger, ref: string, value: Input): void {
  commit(
    w,
    w.prepare({
      kind: 'edit',
      baseRevision: w.revision,
      ops: [{ op: 'setCellValue', sheet: 'Inputs', ref, value }],
      selectionBefore: null,
      selectionAfter: null,
    })
  );
  ledger.observe(w.view()!);
}

function undo(w: WorkbookWriter, ledger: ResultLedger): void {
  commit(w, w.prepare({ kind: 'undo', baseRevision: w.revision }));
  ledger.observe(w.view()!);
}

/** Supplied results for the Totals formulas, from the inputs A1, A2, A3 and the text of A4. */
function results(a1: number, a2: number, a3: number, a4 = 'alpha'): SuppliedResult[] {
  const at = (row: number, col: number, formula: string, result: SuppliedResult['result']) => ({
    sheet: 'Totals',
    row,
    col,
    formula,
    result,
  });
  const n = (value: number) => ({ kind: 'number', value }) as const;
  const sum = a1 + a2 + a3;
  return [
    at(0, 1, 'SUM(Inputs!A1:A3)', n(sum)),
    at(0, 2, 'B1*2', n(sum * 2)),
    at(0, 3, '7*7', n(49)),
    at(0, 4, '"a"&"b"', { kind: 'string', text: 'ab' }),
    at(0, 5, '1=1', { kind: 'boolean', value: true }),
    at(0, 6, '1/0', { kind: 'error', code: '#DIV/0!' }),
    at(0, 7, 'Inputs!A4', { kind: 'string', text: a4 }),
    at(2, 1, 'Inputs!A1*10', n(a1 * 10)),
    at(3, 1, 'Inputs!A2*10', n(a2 * 10)),
    at(4, 1, 'Inputs!A3*10', n(a3 * 10)),
  ];
}

function calculate(ledger: ResultLedger, supplied: SuppliedResult[]): void {
  const asked = ledger.request();
  if (!asked.ok) throw new Error(asked.code);
  const begun = ledger.begin();
  if (!begun.ok) throw new Error(begun.code);
  const staged = ledger.stage(begun.ticket, supplied);
  if (!staged.ok) throw new Error(staged.code);
  const done = ledger.publish(begun.ticket);
  if (!done.ok) throw new Error(done.code);
}

const plain = { kind: 'plain', unattended: false } as const;
const staleSave = { kind: 'stale-save', unattended: false } as const;

/** What a corpus case expects of its saved copy, or of its refusal. */
export type Expected =
  | {
      readonly saved: true;
      readonly caches: 'none' | 'current' | 'kept';
      /** The caches that differ from `INPUT_CACHES`. */
      readonly changed: Record<string, Cache>;
      readonly calc: { fullCalcOnLoad: boolean; calcCompleted: boolean; calcOnSave: boolean };
      /** `fullCalcOnLoad` of each worksheet. */
      readonly sheets: Record<string, boolean>;
      /** The texts that differ from `INPUT_TEXTS`. */
      readonly texts: Record<string, string>;
    }
  | { readonly saved: false; readonly stage: string; readonly code: string };

export interface CaseRun {
  readonly input: Uint8Array;
  readonly result: SaveCopyResult;
  /** Writer state before and after the save: a save never changes the session. */
  readonly session: { readonly before: string; readonly after: string };
}

export interface CorpusCase {
  readonly name: string;
  readonly description: string;
  readonly expected: Expected;
  /** What a person checks when the copy opens in a desktop application. */
  readonly manual: string;
  run(): CaseRun;
}

/** A fingerprint of a writer: revision, history, and the checkpoint bytes. */
function sessionOf(w: WorkbookWriter): string {
  const cp = w.checkpoint();
  return JSON.stringify({
    revision: w.revision,
    history: w.history(),
    checkpoint: cp === null ? null : [cp.revision, cp.bytes.byteLength, crc32(cp.bytes)],
  });
}

function saveCase(
  input: Uint8Array,
  prepare: (w: WorkbookWriter, ledger: ResultLedger) => void,
  request: Parameters<typeof saveWorkbookCopy>[2] = plain,
  limits: SaveCopyLimits = {},
  source?: (w: WorkbookWriter, ledger: ResultLedger) => Parameters<typeof saveWorkbookCopy>[0]
): CaseRun {
  const w = writerOf(input);
  const ledger = ledgerOf(w);
  prepare(w, ledger);
  const before = sessionOf(w);
  const result = saveWorkbookCopy(source ? source(w, ledger) : w, ledger, request, limits);
  return { input, result, session: { before, after: sessionOf(w) } };
}

/** The text of each text cell of the input, as a reader shows it. */
export const INPUT_TEXTS: Record<string, string> = {
  'Inputs!A4': 'alpha',
  'Inputs!A5': 'beta & <gamma>',
  'Totals!E1': 'ab',
  'Totals!H1': 'alpha',
  'Notes!A1': 'alpha',
};
const COMPLETE = { fullCalcOnLoad: false, calcCompleted: true, calcOnSave: true };
const INCOMPLETE = { fullCalcOnLoad: true, calcCompleted: false, calcOnSave: true };
const NO_SHEET_FLAGS = { Inputs: false, Totals: false, Notes: false };
const TOTALS_FLAGGED = { Inputs: false, Totals: true, Notes: false };
const FLAGGED_BOOK = 'calcId="191029" fullCalcOnLoad="1" calcCompleted="0"';
const MANUAL_BASE =
  'Opens with no repair prompt. Formulas: Totals!B1 SUM(Inputs!A1:A3), B3:B5 Inputs!A1*10 down ' +
  '(one shared group). Inputs!A4 "alpha", A5 "beta & <gamma>", Notes!A1 "alpha".';

export const CORPUS: readonly CorpusCase[] = [
  {
    name: 'unchanged',
    description: 'No edit, plain save: the checkpoint bytes of revision 1.',
    expected: {
      saved: true,
      caches: 'none',
      changed: {},
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} With manual calculation: B1 5, C1 10, B5 0, E1 ab, F1 TRUE, G1 #DIV/0!, H1 alpha.`,
    run: () => saveCase(corpusBook(), () => {}),
  },
  {
    name: 'unchanged-flagged',
    description: 'No edit, plain save of a file that records incomplete calculation: flags kept.',
    expected: {
      saved: true,
      caches: 'none',
      changed: {},
      calc: INCOMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} The file requests recalculation on open. Check B1 5, C1 10 and B5 0.`,
    run: () => saveCase(corpusBook(FLAGGED_BOOK), () => {}),
  },
  {
    name: 'edited-current',
    description: 'Inputs!A3 = 4, a complete supplied run, plain save: current caches.',
    expected: {
      saved: true,
      caches: 'current',
      changed: {
        'Inputs!A3': [null, '4'],
        'Totals!B1': [null, '9'],
        'Totals!C1': [null, '18'],
        'Totals!B5': [null, '40'],
      },
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} With manual calculation: Inputs!A3 4, B1 9, C1 18, B5 40; a recalculation changes nothing.`,
    run: () =>
      saveCase(corpusBook(), (w, l) => {
        edit(w, l, 'A3', { type: 'number', value: 4 });
        calculate(l, results(2, 3, 4));
      }),
  },
  {
    name: 'edited-current-from-flagged',
    description: 'The flagged file, Inputs!A3 = 4, a complete run: the flags become complete.',
    expected: {
      saved: true,
      caches: 'current',
      changed: {
        'Inputs!A3': [null, '4'],
        'Totals!B1': [null, '9'],
        'Totals!C1': [null, '18'],
        'Totals!B5': [null, '40'],
      },
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} No recalculation on load is requested. Inputs!A3 4, B1 9, C1 18, B5 40.`,
    run: () =>
      saveCase(corpusBook(FLAGGED_BOOK), (w, l) => {
        edit(w, l, 'A3', { type: 'number', value: 4 });
        calculate(l, results(2, 3, 4));
      }),
  },
  {
    name: 'edited-partial',
    description:
      'Inputs!A3 = 4; the run proves B1 and D1:H1, C1 is unsupported, B3:B5 are missing. ' +
      'Unresolved cells keep their prior caches; the file records incomplete work.',
    expected: {
      saved: true,
      caches: 'current',
      changed: { 'Inputs!A3': [null, '4'], 'Totals!B1': [null, '9'] },
      calc: INCOMPLETE,
      sheets: TOTALS_FLAGGED,
      texts: {},
    },
    manual: `${MANUAL_BASE} The file requests recalculation on open. After recalculation, check C1 18 and B5 40.`,
    run: () =>
      saveCase(corpusBook(), (w, l) => {
        edit(w, l, 'A3', { type: 'number', value: 4 });
        const r = results(2, 3, 4).slice(0, 7);
        r[1] = { ...r[1]!, result: { kind: 'unsupported', reason: 'function-not-calculated' } };
        calculate(l, r);
      }),
  },
  {
    name: 'edited-stale',
    description: 'Inputs!A3 = 4, no run, explicit stale save: every prior cache, incomplete flags.',
    expected: {
      saved: true,
      caches: 'kept',
      changed: { 'Inputs!A3': [null, '4'] },
      calc: INCOMPLETE,
      sheets: TOTALS_FLAGGED,
      texts: {},
    },
    manual: `${MANUAL_BASE} The file requests recalculation on open. After recalculation, check B1 9, C1 18 and B5 40.`,
    run: () =>
      saveCase(corpusBook(), (w, l) => edit(w, l, 'A3', { type: 'number', value: 4 }), staleSave),
  },
  {
    name: 'edited-calc-on-save-off',
    description:
      'calcOnSave="0", Inputs!A3 = 4, no run, plain save: no calculation, prior caches, flags.',
    expected: {
      saved: true,
      caches: 'kept',
      changed: { 'Inputs!A3': [null, '4'] },
      calc: { ...INCOMPLETE, calcOnSave: false },
      sheets: TOTALS_FLAGGED,
      texts: {},
    },
    manual: `${MANUAL_BASE} The file requests recalculation on open. After recalculation, check B1 9, C1 18 and B5 40.`,
    run: () =>
      saveCase(corpusBook('calcId="191029" calcOnSave="0"'), (w, l) =>
        edit(w, l, 'A3', { type: 'number', value: 4 })
      ),
  },
  {
    name: 'edited-text',
    description:
      'Inputs!A4 = "delta", a complete run: H1 caches "delta"; shared strings stay valid.',
    expected: {
      saved: true,
      caches: 'current',
      changed: { 'Totals!H1': ['str', 'delta'] },
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: { 'Inputs!A4': 'delta', 'Totals!H1': 'delta' },
    },
    manual:
      'Opens with no repair prompt. Inputs!A4 "delta", A5 "beta & <gamma>", Notes!A1 "alpha"; ' +
      'Totals!H1 delta with manual calculation.',
    run: () =>
      saveCase(corpusBook(), (w, l) => {
        edit(w, l, 'A4', { type: 'string', value: 'delta' });
        calculate(l, results(2, 3, 0, 'delta'));
      }),
  },
  {
    name: 'edited-undo',
    description: 'Inputs!A3 = 4, undo, a complete run for the inputs again: the input caches.',
    expected: {
      saved: true,
      caches: 'current',
      changed: {},
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} Inputs!A3 empty; B1 5, C1 10, B5 0 with manual calculation.`,
    run: () =>
      saveCase(corpusBook(), (w, l) => {
        edit(w, l, 'A3', { type: 'number', value: 4 });
        undo(w, l);
        calculate(l, results(2, 3, 0));
      }),
  },
  {
    name: 'edited-reopened',
    description:
      'The edited-current copy opened in a new session, Inputs!A1 = 5, a complete run: a second save.',
    expected: {
      saved: true,
      caches: 'current',
      changed: {
        'Inputs!A1': [null, '5'],
        'Inputs!A3': [null, '4'],
        'Totals!B1': [null, '12'],
        'Totals!C1': [null, '24'],
        'Totals!B3': [null, '50'],
        'Totals!B5': [null, '40'],
      },
      calc: COMPLETE,
      sheets: NO_SHEET_FLAGS,
      texts: {},
    },
    manual: `${MANUAL_BASE} Inputs!A1 5, A3 4; B1 12, C1 24, B3 50, B5 40 with manual calculation.`,
    run: () => {
      const first = CORPUS.find((k) => k.name === 'edited-current')!.run().result;
      if (!first.ok) throw new Error('edited-current did not save');
      return saveCase(first.bytes, (w, l) => {
        edit(w, l, 'A1', { type: 'number', value: 5 });
        calculate(l, results(5, 3, 4));
      });
    },
  },
  // Failed saves: no bytes, and the session does not change.
  {
    name: 'fail-calculation-required',
    description: 'Inputs!A3 = 4, no run, plain save: a calculation is required; nothing is saved.',
    expected: { saved: false, stage: 'decision', code: 'calculation-required' },
    manual: 'No copy. The input file stays the published file.',
    run: () => saveCase(corpusBook(), (w, l) => edit(w, l, 'A3', { type: 'number', value: 4 })),
  },
  {
    name: 'fail-unattended-stale',
    description: 'Inputs!A3 = 4, an unattended stale save: refused; nothing is saved.',
    expected: { saved: false, stage: 'decision', code: 'unattended-stale' },
    manual: 'No copy. The input file stays the published file.',
    run: () =>
      saveCase(corpusBook(), (w, l) => edit(w, l, 'A3', { type: 'number', value: 4 }), {
        kind: 'stale-save',
        unattended: true,
      }),
  },
  {
    name: 'fail-lease-lost',
    description: 'A complete run, then another worker takes the lease: the ledger closes.',
    expected: { saved: false, stage: 'pin', code: 'closed' },
    manual: 'No copy. The input file stays the published file.',
    run: () =>
      saveCase(corpusBook(), (w, l) => {
        edit(w, l, 'A3', { type: 'number', value: 4 });
        calculate(l, results(2, 3, 4));
        l.lease(2, false);
      }),
  },
  {
    name: 'fail-lease-moved',
    description: 'The lease moves while the copy reads the checkpoint: the bytes are not returned.',
    expected: { saved: false, stage: 'pin', code: 'wrong-lease' },
    manual: 'No copy. The input file stays the published file.',
    run: () =>
      saveCase(
        corpusBook(),
        (w, l) => {
          edit(w, l, 'A3', { type: 'number', value: 4 });
          calculate(l, results(2, 3, 4));
        },
        plain,
        {},
        (w, l) => ({
          view: () => w.view(),
          checkpoint: () => {
            l.lease(9, true);
            return w.checkpoint();
          },
        })
      ),
  },
  {
    name: 'fail-too-large',
    description: 'A complete run, an output limit of 512 bytes: too large; nothing is saved.',
    expected: { saved: false, stage: 'size', code: 'too-large' },
    manual: 'No copy. The input file stays the published file.',
    run: () =>
      saveCase(
        corpusBook(),
        (w, l) => {
          edit(w, l, 'A3', { type: 'number', value: 4 });
          calculate(l, results(2, 3, 4));
        },
        plain,
        { maxOutputBytes: 512 }
      ),
  },
  {
    name: 'fail-pending-command',
    description: 'A prepared command that is not durable: no checkpoint; nothing is saved.',
    expected: { saved: false, stage: 'pin', code: 'no-checkpoint' },
    manual: 'No copy. The input file stays the published file.',
    run: () =>
      saveCase(corpusBook(), (w) => {
        const p = w.prepare({
          kind: 'edit',
          baseRevision: w.revision,
          ops: [
            { op: 'setCellValue', sheet: 'Inputs', ref: 'A3', value: { type: 'number', value: 4 } },
          ],
          selectionBefore: null,
          selectionAfter: null,
        });
        if (!p.ok) throw new Error(p.code);
      }),
  },
];

/** The cell caches that a saved case expects. */
export function expectedCaches(e: Extract<Expected, { saved: true }>): Record<string, Cache> {
  return { ...INPUT_CACHES, ...e.changed };
}

/** The code of a refusal, or null for a saved copy. */
export function refusalOf(r: SaveCopyResult): { stage: string; code: string } | null {
  if (r.ok) return null;
  if (r.stage === 'decision')
    return {
      stage: r.stage,
      code: r.decision.action === 'refused' ? r.decision.reason : r.decision.action,
    };
  return { stage: r.stage, code: r.code };
}

/** Every check of one saved copy against its case; an empty list passes. */
export function verifySaved(k: CorpusCase, run: CaseRun): string[] {
  const out: string[] = [];
  const e = k.expected;
  if (!e.saved || !run.result.ok) return ['not a saved case'];
  const r = run.result;
  if (r.caches !== e.caches) out.push(`caches ${r.caches}, expected ${e.caches}`);
  let i: Inspection;
  try {
    i = inspect(r.bytes);
  } catch (err) {
    return [`unreadable: ${(err as Error).message}`];
  }
  out.push(...i.problems);
  for (const [at, cell] of i.cells)
    if (cell.f !== null && !Object.hasOwn(FORMULAS, at)) out.push(`unexpected formula ${at}`);
  for (const [at, want] of Object.entries(FORMULAS)) {
    const got = i.cells.get(at);
    const formula = got && { f: got.f, ft: got.ft, ref: got.ref, si: got.si };
    if (JSON.stringify(formula) !== JSON.stringify(want))
      out.push(`formula ${at}: ${JSON.stringify(formula)}`);
  }
  for (const [at, [t, v]] of Object.entries(expectedCaches(e))) {
    const got = i.cells.get(at);
    // A changed text cell may move from the shared string table to an inline string: its text
    // is checked below.
    if (t === 's' && at in e.texts) continue;
    if (got === undefined || got.t !== t || got.v !== v)
      out.push(
        `cache ${at}: ${JSON.stringify(got && [got.t, got.v])}, expected ${JSON.stringify([t, v])}`
      );
  }
  for (const [at, text] of Object.entries({ ...INPUT_TEXTS, ...e.texts }))
    if (i.cells.get(at)?.text !== text) out.push(`text ${at}: ${i.cells.get(at)?.text}`);
  // `x:sst/@count` is optional; a written count must count the references (18.4.9).
  if (i.sstCount.written !== null && i.sstCount.written !== i.sstCount.references)
    out.push(`shared strings: count ${i.sstCount.written} for ${i.sstCount.references} references`);
  const input = inspect(run.input);
  out.push(...flagProblems(input, i, e));
  out.push(...packageProblems(input, i));
  const totals = i.sheetParts.get('Totals');
  if (
    totals === undefined ||
    !decode(i.parts.get(totals) ?? new Uint8Array()).includes(UNKNOWN_EXT)
  )
    out.push('unknown extension: markup changed');
  if (run.session.before !== run.session.after) out.push('the save changed the session');
  return out;
}

/** The flags that `x:calcPr` (18.2.2) and `x:sheetCalcPr` (18.3.1.79) may change on save. */
const SAVE_FLAGS = new Set(['fullCalcOnLoad', 'calcCompleted']);

/**
 * The calculation flags of a copy against its case, and every other `x:calcPr` attribute of the
 * input kept as written. A flag that is not an `xsd:boolean` is a problem, not a default.
 */
export function flagProblems(
  input: Inspection,
  copy: Inspection,
  e: Extract<Expected, { saved: true }>
): string[] {
  const out: string[] = [];
  const read = <T>(label: string, f: () => T): T | string => {
    try {
      return f();
    } catch (err) {
      return `${label}: ${(err as Error).message}`;
    }
  };
  const calc = read('calc flags', () => calcFlags(copy));
  if (JSON.stringify(calc) !== JSON.stringify(e.calc))
    out.push(typeof calc === 'string' ? calc : `calc flags ${JSON.stringify(calc)}`);
  const sheets = read('sheet flags', () => sheetFlags(copy));
  if (JSON.stringify(sheets) !== JSON.stringify(e.sheets))
    out.push(typeof sheets === 'string' ? sheets : `sheet flags ${JSON.stringify(sheets)}`);
  for (const [k, v] of input.calcPr)
    if (!SAVE_FLAGS.has(k) && copy.calcPr.get(k) !== v)
      out.push(`calcPr ${k}: ${copy.calcPr.get(k)}, expected ${v}`);
  for (const k of copy.calcPr.keys())
    if (!SAVE_FLAGS.has(k) && !input.calcPr.has(k)) out.push(`calcPr ${k}: added`);
  for (const [sheet, attrs] of copy.sheetCalcPr)
    for (const k of attrs.keys())
      if (k !== 'fullCalcOnLoad') out.push(`sheetCalcPr ${sheet} ${k}: added`);
  return out;
}

/** A canonical text of an element: namespace, name, sorted attributes, text and children. */
function canon(n: XmlNode): string {
  const attrs = [...n.attrs].filter(([k]) => k !== 'xmlns' && !k.startsWith('xmlns:')).sort();
  return JSON.stringify([n.ns, n.local, attrs, n.text.trim(), n.children.map(canon)]);
}

/** The `x:extLst` (18.2.10) of the workbook and of each worksheet, canonical, by part role. */
function extensions(i: Inspection): Map<string, string> {
  const out = new Map<string, string>();
  const roles: [string, string | undefined][] = [
    ['workbook', '/xl/workbook.xml'],
    ...[...i.sheetParts].map(([sheet, part]): [string, string] => [`sheet ${sheet}`, part]),
  ];
  for (const [role, part] of roles) {
    const tree = part === undefined ? undefined : i.trees.get(part);
    const lists = tree?.children.filter((k) => k.ns === NS_X && k.local === 'extLst') ?? [];
    out.set(role, lists.map(canon).join(''));
  }
  return out;
}

/**
 * The package of a copy against its input: the same parts, media types and relationships
 * (ECMA-376 Part 2, 6.5 and 7.2.3), and the unknown content and calculation chain of the corpus.
 * Every corpus case keeps all formulas, so each copy keeps the chain (18.6.2) as the input holds
 * it. Relationship ids may change; source, type and target may not.
 */
export function packageProblems(input: Inspection, copy: Inspection): string[] {
  const out: string[] = [];
  for (const name of input.parts.keys())
    if (!copy.parts.has(name)) out.push(`part removed ${name}`);
  for (const name of copy.parts.keys()) if (!input.parts.has(name)) out.push(`part added ${name}`);
  for (const [name, type] of input.contentTypes) {
    const got = copy.contentTypes.get(name);
    if (got !== undefined && got !== type) out.push(`media type of ${name}: ${got}`);
  }
  const left = relationshipFacts(copy);
  for (const fact of relationshipFacts(input)) {
    const at = left.indexOf(fact);
    if (at < 0) out.push(`relationship removed: ${fact}`);
    else left.splice(at, 1);
  }
  for (const fact of left) out.push(`relationship added: ${fact}`);
  // The two parts that only a relationship of the workbook names: one internal relationship each.
  const wb = copy.relationships.get('/xl/workbook.xml') ?? [];
  for (const [label, type, target] of [
    ['unknown part', UNKNOWN_REL, UNKNOWN_PART],
    ['calculation chain', CHAIN_REL, CHAIN_PART],
  ] as const) {
    const n = wb.filter((r) => r.type === type && r.target === target && !r.external).length;
    if (n !== 1) out.push(`${label}: ${n} workbook relationships`);
  }
  const unknown = copy.parts.get(UNKNOWN_PART);
  if (unknown === undefined || !Buffer.from(unknown).equals(Buffer.from(UNKNOWN_BYTES)))
    out.push('unknown part changed');
  if (copy.contentTypes.get(UNKNOWN_PART) !== UNKNOWN_TYPE) out.push('unknown part: media type');
  if (copy.contentTypes.get(CHAIN_PART) !== CHAIN_TYPE) out.push('calculation chain: media type');
  const chain = (i: Inspection) => {
    const tree = i.trees.get(CHAIN_PART);
    return tree === undefined ? 'none' : canon(tree);
  };
  if (chain(copy) !== chain(input)) out.push('calculation chain: entries changed');
  // The unknown extension: the last child of the Totals worksheet is `x:extLst`, with one `x:ext`
  // of its URI (18.2.7) that holds one empty `u:keep` with its mark.
  const totals = copy.sheetParts.get('Totals');
  const sheet = totals === undefined ? undefined : copy.trees.get(totals);
  const main = sheet?.children.filter((k) => k.ns === NS_X) ?? [];
  const last = main[main.length - 1];
  const mine =
    last?.local === 'extLst'
      ? last.children.filter(
          (k) => k.ns === NS_X && k.local === 'ext' && k.attrs.get('uri') === UNKNOWN_URI
        )
      : [];
  const keep = mine.length === 1 ? mine[0]!.children : [];
  if (mine.length !== 1) out.push(`unknown extension: ${mine.length} in the last x:extLst`);
  else if (
    keep.length !== 1 ||
    canon(keep[0]!) !== JSON.stringify([UNKNOWN_NS, 'keep', [['mark', 'sentinel-1']], '', []])
  )
    out.push('unknown extension: content changed');
  const want = extensions(input);
  const got = extensions(copy);
  for (const role of new Set([...want.keys(), ...got.keys()]))
    if (want.get(role) !== got.get(role)) out.push(`extensions of ${role} changed`);
  return out;
}

/** The Totals formula cells as the product reopen path reads them: value and stale flag. */
export function reopenedCaches(bytes: Uint8Array): Record<string, unknown> {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw new Error(opened.refusal);
  const page = readStoredPage(opened.snapshot, null, {
    revision: opened.snapshot.revision,
    generation: 0,
    sheet: 1,
    r0: 0,
    c0: 0,
    r1: 4,
    c1: 7,
  });
  if (!page.ok) throw new Error(page.refusal);
  return Object.fromEntries(
    page.page.cells.map((cell) => [
      `Totals!${String.fromCharCode(65 + cell.col)}${cell.row + 1}`,
      { value: cell.value, formula: cell.formula, stale: cell.stale },
    ])
  );
}

/** What `reopenedCaches` must give for a saved case. */
export function storedView(e: Extract<Expected, { saved: true }>): Record<string, unknown> {
  const stale = e.calc.fullCalcOnLoad || e.sheets.Totals === true;
  const out: Record<string, unknown> = {};
  for (const [at, [t, v]] of Object.entries(expectedCaches(e))) {
    if (!at.startsWith('Totals!')) continue;
    const value =
      t === 'str'
        ? { kind: 'string', value: v }
        : t === 'b'
          ? { kind: 'boolean', value: v === '1' }
          : t === 'e'
            ? { kind: 'error', value: v }
            : { kind: 'number', value: Number(v) };
    out[at] = { value, formula: true, stale };
  }
  return out;
}

// ---------------------------------------------------------------- tests

describe('the corpus input', () => {
  test('the corpus input itself is sound and holds what the cases expect', () => {
    const i = inspect(corpusBook());
    expect(i.problems).toEqual([]);
    for (const [at, [t, v]] of Object.entries(INPUT_CACHES))
      expect([at, i.cells.get(at)?.t ?? null, i.cells.get(at)?.v]).toEqual([at, t, v]);
    for (const [at, text] of Object.entries(INPUT_TEXTS)) expect(i.cells.get(at)?.text).toBe(text);
    expect(calcFlags(i)).toEqual(COMPLETE);
    // The builder writes the item count as `count`; a save writes the reference count.
    expect(i.sstCount).toEqual({ written: 2, references: 3 });
  });
});

describe('the verifier finds a wrong copy', () => {
  const k = CORPUS.find((x) => x.name === 'edited-current')!;
  const good = k.run();
  const swap = (bytes: Uint8Array): CaseRun => ({
    ...good,
    result: { ...(good.result as Extract<SaveCopyResult, { ok: true }>), bytes },
  });

  test('the good copy passes', () => expect(verifySaved(k, good)).toEqual([]));

  test('the copy cannot add formulas or repeat a cell child or a worksheet', () => {
    if (!good.result.ok) throw new Error('need the good copy');
    const parts = readPackage(good.result.bytes);
    const inputs = '/xl/worksheets/sheet1.xml';
    const totals = '/xl/worksheets/sheet2.xml';
    for (const [path, from, to, problem] of [
      [inputs, '<v>4</v>', '<f>1+3</f><v>4</v>', 'unexpected formula Inputs!A3'],
      [inputs, '</row>', '<c r="B1"><f>2+3</f><v>5</v></c></row>', 'unexpected formula Inputs!B1'],
      [totals, '<f>7*7</f>', '<f>7*7</f><f>2+3</f>', 'Totals!D1: child order or count'],
      [totals, '<v>49</v>', '<v>49</v><v>1</v>', 'Totals!D1: child order or count'],
      [
        '/xl/workbook.xml',
        '</sheets>',
        '<sheet name="Totals" r:id="rId2" sheetId="2"/></sheets>',
        'duplicate sheet Totals',
      ],
    ] as const) {
      const xml = decode(parts.get(path)!);
      expect(xml).toContain(from);
      const changed = new Map(parts).set(path, new TextEncoder().encode(xml.replace(from, to)));
      expect(verifySaved(k, swap(writePackage(changed))).join('\n')).toContain(problem);
    }
  });

  test('the input in place of the copy: old caches and an empty Inputs!A3', () => {
    const p = verifySaved(k, swap(corpusBook())).join('\n');
    expect(p).toContain('cache Totals!B1');
    expect(p).toContain('cache Inputs!A3');
    expect(p).toContain('shared strings: count 2 for 3 references');
  });

  test('flags, the unknown part and the shared group: each change is found', () => {
    expect(verifySaved(k, swap(corpusBook(FLAGGED_BOOK))).join('\n')).toContain('calc flags');
    const bare = buildXlsx({
      strings: ['alpha', 'beta & <gamma>'],
      sheets: [
        { name: 'Inputs', rows: row(1, [c('A1', 2)]) },
        { name: 'Totals', rows: row(3, ['<c r="B3"><f>Inputs!A1*10</f><v>20</v></c>']) },
        { name: 'Notes', rows: '' },
      ],
    });
    const p = verifySaved(k, swap(bare)).join('\n');
    expect(p).toContain('unknown part changed');
    expect(p).toContain('unknown extension: markup changed');
    expect(p).toContain('unknown extension: 0 in the last x:extLst');
    expect(p).toContain('formula Totals!B3');
    expect(p).toContain('text Notes!A1');
  });

  test('a save that changed the session is found', () => {
    expect(verifySaved(k, { ...good, session: { before: 'a', after: 'b' } })).toContain(
      'the save changed the session'
    );
  });
});

describe('the corpus builds and saves the same bytes each time', () => {
  test('inputs and saved copies are deterministic', () => {
    expect(corpusBook()).toEqual(corpusBook());
    for (const name of ['unchanged', 'edited-current', 'edited-partial', 'edited-stale']) {
      const k = CORPUS.find((x) => x.name === name)!;
      const a = k.run().result;
      const b = k.run().result;
      expect(a.ok && b.ok && Buffer.from(a.bytes).equals(Buffer.from(b.bytes))).toBe(true);
    }
  });
});

describe('each saved copy reopens as its case expects', () => {
  for (const k of CORPUS.filter((x) => x.expected.saved))
    test(`${k.name}: ${k.description}`, () => {
      const run = k.run();
      if (!run.result.ok) throw new Error(JSON.stringify(refusalOf(run.result)));
      expect(verifySaved(k, run)).toEqual([]);
      // The product reopen path: the snapshot, a stored page, and a new writer session.
      const opened = openWorkbookSnapshot(run.result.bytes);
      if (!opened.ok) throw new Error(opened.refusal);
      const e = k.expected as Extract<Expected, { saved: true }>;
      expect(opened.snapshot.calc.fullCalcOnLoad).toBe(e.calc.fullCalcOnLoad);
      expect(opened.snapshot.sheets.map((s) => [s.name, s.stale])).toEqual(
        Object.entries(e.sheets).map(([name, v]) => [name, v || e.calc.fullCalcOnLoad])
      );
      expect(reopenedCaches(run.result.bytes)).toEqual(storedView(e));
      // A new session opens the copy and saves it unchanged.
      const again = saveCase(run.result.bytes, () => {}).result;
      expect(again.ok && again.caches).toBe('none');
    });
});

describe('each failed save returns no bytes and leaves the session as it was', () => {
  for (const k of CORPUS.filter((x) => !x.expected.saved))
    test(`${k.name}: ${k.description}`, () => {
      const run = k.run();
      const e = k.expected as Extract<Expected, { saved: false }>;
      expect(run.result.ok).toBe(false);
      expect(refusalOf(run.result)).toEqual({ stage: e.stage, code: e.code });
      expect('bytes' in run.result).toBe(false);
      expect(run.session.after).toBe(run.session.before);
      // The published file is the input, unchanged.
      expect(inspect(run.input).problems).toEqual([]);
    });
});
