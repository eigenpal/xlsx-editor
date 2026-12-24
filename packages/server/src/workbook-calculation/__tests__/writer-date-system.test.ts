/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A new date system in one session: x:workbookPr/@date1904 (CT_WorkbookPr, ECMA-376 Part 1,
// 18.2.28) with the base dates of Part 4, 15.3.4. The same serial names another date then, so no
// value of the earlier date system may stay current.
//
// No store op changes this attribute. The writer below forwards to one real writer at a time.
// Each writer holds the same cells with its own date system and a later revision.
import { expect, test } from 'bun:test';
import type { WriterChange } from '../../workbook-writer/types';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';
import { ledgerOf } from '../../workbook-results/__tests__/results-fixtures';
import { saveWorkbookCopy } from '../../workbook-save/save-copy';
import { GraphBudget } from '../budget';
import { validateCalculationRequest } from '../request/validate';
import { WriterCalculation } from '../writer';
import { c, expected, f, manual, row, session, type Expected } from './writer-functions';

/** The formulas, with their values in the 1900 and in the 1904 date system. */
const CASES: readonly (readonly [string, Expected, Expected])[] = [
  ['YEAR(Inputs!A1)', 2006, 2010],
  ['DATE(2006,1,1)', 38718, 37256],
  ['TEXT(Inputs!A1,"yyyy")', '2006', '2010'],
  ['DATEVALUE("2006-01-01")', 38718, 37256],
  // The value of a dependent of a date result, and one that reads no date.
  ['A1+1', 2007, 2011],
  ['Inputs!A1*2', 77436, 77436],
];

const bytes = (date1904: boolean) =>
  manual(
    [
      { name: 'Inputs', rows: row(1, [c('A1', 38718)]) },
      {
        name: 'Result',
        rows: CASES.map(([text], i) => row(i + 1, [f(`A${i + 1}`, text)])).join(''),
      },
    ],
    date1904
  );

function opened(date1904: boolean, revision: number): WorkbookWriter {
  const result = openWriter(bytes(date1904), revision);
  if (!result.ok) throw Error(result.refusal);
  return result.writer;
}

/** A session whose committed workbook the test replaces by one with the given date system. */
function changing(first: boolean) {
  let active = opened(first, 1);
  const listeners = new Set<(change: WriterChange) => void>();
  const writer: WorkbookWriter = {
    get state() {
      return active.state;
    },
    get revision() {
      return active.revision;
    },
    get storeRevision() {
      return active.storeRevision;
    },
    prepare: (input) => active.prepare(input),
    commit: (ticket, durable) => active.commit(ticket, durable),
    abandon: (ticket) => active.abandon(ticket),
    replay: (input, record) => active.replay(input, record),
    retainedSince: () => active.retainedSince(),
    history: () => active.history(),
    view: () => active.view(),
    checkpoint: () => active.checkpoint(),
    counters: () => active.counters(),
    dispose: () => active.dispose(),
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
  const ledger = ledgerOf(writer);
  const calculation = new WriterCalculation(writer, ledger);
  return {
    dispose: () => calculation.dispose(),
    /** Commit the date system. The change names no cell and does not ask for a full reset. */
    set(date1904: boolean) {
      const from = active;
      active = opened(date1904, from.revision + 1);
      const { storeRevision } = active;
      const change: WriterChange = {
        owner: active.view()!.owner,
        fromRevision: from.revision,
        toRevision: active.revision,
        sequence: from.revision,
        replayed: false,
        change: {
          ops: [],
          parts: [],
          revision: storeRevision,
        } as unknown as WriterChange['change'],
        counts: { parts: 1, cells: 0, rows: 0, effects: 0, wholeWorkbook: false },
      };
      for (const listener of listeners) listener(change);
    },
    run() {
      const checked = validateCalculationRequest({
        revision: writer.revision,
        job: 'explicit',
        mode: 'manual',
        scope: { kind: 'workbook' },
      });
      if (!checked.ok) throw Error(checked.code);
      const job = calculation.run(checked.request, new GraphBudget(), Date.UTC(2025, 0, 1));
      let item = job.next();
      while (!item.done) item = job.next();
      if (!item.value.ok) throw Error(item.value.code);
      return item.value;
    },
    states: () => CASES.map((_, i) => ledger.cell('Result', i, 0)),
    save() {
      const saved = saveWorkbookCopy(writer, ledger, { kind: 'plain', unattended: false });
      if (!saved.ok) throw Error(JSON.stringify(saved));
      return saved;
    },
  };
}

const current = (date1904: boolean) =>
  CASES.map(([, in1900, in1904]) =>
    expect.objectContaining({ state: 'current', value: expected(date1904 ? in1904 : in1900) })
  );

for (const first of [false, true]) {
  const [from, to] = first ? ['1904', '1900'] : ['1900', '1904'];

  test(`A change from the ${from} to the ${to} date system calculates every formula again`, () => {
    const book = changing(first);
    expect(book.run().diagnostic).toBeNull();
    expect(book.states()).toEqual(current(first));

    book.set(!first);
    // Until the next explicit run, no value of the earlier date system is current.
    for (const cell of book.states()) expect(cell.state).not.toBe('current');

    const again = book.run();
    expect(again.diagnostic).toBeNull();
    expect(again.counts).toMatchObject({ evaluations: CASES.length, reused: 0 });
    expect(book.states()).toEqual(current(!first));

    const saved = book.save();
    expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
    const reopened = session(saved.bytes);
    CASES.forEach(([text, in1900, in1904], i) =>
      expect(reopened.stored(`A${i + 1}`)).toMatchObject({
        kind: 'formula',
        text,
        stored: expected(first ? in1900 : in1904),
      })
    );
    reopened.dispose();
    book.dispose();
  });
}

test('A return to the first date system gives its values again', () => {
  const book = changing(false);
  book.run();
  book.set(true);
  book.run();
  book.set(false);
  expect(book.run().counts.reused).toBe(0);
  expect(book.states()).toEqual(current(false));
  book.dispose();
});

test('Two changes before a run leave no value of the skipped date system', () => {
  const book = changing(false);
  book.run();
  book.set(true);
  book.set(false);
  book.run();
  expect(book.states()).toEqual(current(false));
  book.dispose();
});
