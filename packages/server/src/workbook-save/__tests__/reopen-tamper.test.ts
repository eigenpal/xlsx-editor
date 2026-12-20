/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression tests of the reopen verifier (server task 2.5). Each test changes one thing in a real
// saved copy of the corpus and requires `verifySaved` to name it. The changes cover the
// relationships of the workbook (ECMA-376 Part 2, 6.5), the media types of the parts (Part 2,
// 7.2.3), the unknown part, the calculation chain (`x:calcChain`, Part 1, 18.6.2), the unknown
// extension and its neighbors (`x:extLst`, 18.2.10; `x:ext`, 18.2.7), and the calculation flags
// (`x:calcPr`, 18.2.2; `x:sheetCalcPr`, 18.3.1.79). The corpus inputs and copies do not change.
import { describe, expect, test } from 'bun:test';
import {
  type CaseRun,
  CHAIN_PART,
  CORPUS,
  type CorpusCase,
  UNKNOWN_PART,
  UNKNOWN_REL,
  verifySaved,
} from './reopen-corpus.test.ts';
import { decode, readPackage, writePackage } from './reopen-inspect.test.ts';

const RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';
const BOOK = '/xl/workbook.xml';
const TOTALS = '/xl/worksheets/sheet2.xml';
const CHAIN_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain';

const caseOf = (name: string): CorpusCase => {
  const k = CORPUS.find((x) => x.name === name);
  if (k === undefined) throw new Error(name);
  return k;
};
const runs = new Map<string, CaseRun>();
/** One saved run of each case, shared by the tests. */
function saved(name: string): CaseRun {
  let run = runs.get(name);
  if (run === undefined) {
    run = caseOf(name).run();
    if (!run.result.ok) throw new Error(`${name} did not save`);
    runs.set(name, run);
  }
  return run;
}

type Change = (parts: Map<string, Uint8Array>) => void;

/** The copy of `name` with `changes` applied, and the problems that `verifySaved` gives for it. */
function problems(name: string, ...changes: Change[]): string[] {
  const run = saved(name);
  if (!run.result.ok) throw new Error(name);
  const parts = new Map(readPackage(run.result.bytes));
  for (const change of changes) change(parts);
  const bytes = writePackage(parts);
  return verifySaved(caseOf(name), { ...run, result: { ...run.result, bytes } });
}

/** Replaces text in one part; refuses a change that changes nothing. */
const edit =
  (part: string, f: (text: string) => string): Change =>
  (parts) => {
    const text = decode(parts.get(part)!);
    const changed = f(text);
    if (changed === text) throw new Error(`no change in ${part}`);
    parts.set(part, new TextEncoder().encode(changed));
  };
const remove =
  (part: string): Change =>
  (parts) => {
    if (!parts.delete(part)) throw new Error(`no ${part}`);
  };
/** Removes each `Relationship` of the workbook whose type is `type`. */
const dropRelationship = (type: string) =>
  edit(RELS, (t) =>
    t.replace(/<Relationship [^>]+\/>/g, (r) => (r.includes(`Type="${type}"`) ? '' : r))
  );
const dropOverride = (part: string) =>
  edit(TYPES, (t) => t.replace(new RegExp(`<Override PartName="${part}"[^>]*/>`), ''));

const SAVED = CORPUS.filter((k) => k.expected.saved).map((k) => k.name);
const SENTINEL_FACT = `${BOOK} ${UNKNOWN_REL} ${UNKNOWN_PART}`;
const CHAIN_FACT = `${BOOK} ${CHAIN_REL} ${CHAIN_PART}`;

describe('a removed relationship of the workbook is found in every saved copy', () => {
  for (const name of SAVED) {
    test(`${name}: the copy as saved has no problem`, () => expect(problems(name)).toEqual([]));

    test(`${name}: only the unknown part relationship removed`, () => {
      const p = problems(name, dropRelationship(UNKNOWN_REL));
      expect(p).toContain(`relationship removed: ${SENTINEL_FACT}`);
      expect(p).toContain(`unreachable part ${UNKNOWN_PART}`);
      expect(p).toContain('unknown part: 0 workbook relationships');
    });

    test(`${name}: only the calculation chain relationship removed`, () => {
      const p = problems(name, dropRelationship(CHAIN_REL));
      expect(p).toContain(`relationship removed: ${CHAIN_FACT}`);
      expect(p).toContain(`unreachable part ${CHAIN_PART}`);
      expect(p).toContain('calculation chain: 0 workbook relationships');
    });
  }
});

describe('the unknown part and the calculation chain', () => {
  const name = 'edited-current';

  test('the unknown part with its relationship and media type removed', () => {
    const p = problems(
      name,
      remove(UNKNOWN_PART),
      dropRelationship(UNKNOWN_REL),
      dropOverride(UNKNOWN_PART)
    );
    expect(p).toContain(`part removed ${UNKNOWN_PART}`);
    expect(p).toContain(`relationship removed: ${SENTINEL_FACT}`);
    expect(p).toContain('unknown part changed');
  });

  test('the calculation chain with its relationship and media type removed', () => {
    const p = problems(
      name,
      remove(CHAIN_PART),
      dropRelationship(CHAIN_REL),
      dropOverride(CHAIN_PART)
    );
    expect(p).toContain(`part removed ${CHAIN_PART}`);
    expect(p).toContain(`relationship removed: ${CHAIN_FACT}`);
    expect(p).toContain('calculation chain: entries changed');
  });

  test('changed bytes of the unknown part', () => {
    const p = problems(
      name,
      edit(UNKNOWN_PART, (t) => t.replace('keep-me', 'keep-it'))
    );
    expect(p).toEqual(['unknown part changed']);
  });

  test('the media type of the unknown part falls back to the default', () => {
    const p = problems(name, dropOverride(UNKNOWN_PART));
    expect(p).toContain(`media type of ${UNKNOWN_PART}: application/xml`);
    expect(p).toContain('unknown part: media type');
  });

  test('a second relationship to the unknown part', () => {
    const p = problems(
      name,
      edit(RELS, (t) =>
        t.replace(
          '</Relationships>',
          `<Relationship Id="rIdZ" Type="${UNKNOWN_REL}" Target="eigenpal-test/sentinel.xml"/></Relationships>`
        )
      )
    );
    expect(p).toContain(`relationship added: ${SENTINEL_FACT}`);
    expect(p).toContain('unknown part: 2 workbook relationships');
  });

  test('the unknown part relationship with another type', () => {
    const p = problems(
      name,
      edit(RELS, (t) => t.replace(`Type="${UNKNOWN_REL}"`, 'Type="urn:eigenpal:test:other"'))
    );
    expect(p).toContain(`relationship removed: ${SENTINEL_FACT}`);
    expect(p).toContain(`relationship added: ${BOOK} urn:eigenpal:test:other ${UNKNOWN_PART}`);
  });

  test('the unknown part relationship points to a missing part', () => {
    const p = problems(
      name,
      edit(RELS, (t) =>
        t.replace('Target="eigenpal-test/sentinel.xml"', 'Target="eigenpal-test/gone.xml"')
      )
    );
    expect(p).toContain(`${RELS}: missing target /xl/eigenpal-test/gone.xml`);
    expect(p).toContain(`unreachable part ${UNKNOWN_PART}`);
    expect(p).toContain(`relationship removed: ${SENTINEL_FACT}`);
  });

  test('the unknown part relationship made external', () => {
    const p = problems(
      name,
      edit(RELS, (t) =>
        t.replace(`Type="${UNKNOWN_REL}"`, `Type="${UNKNOWN_REL}" TargetMode="External"`)
      )
    );
    expect(p).toContain(`${RELS}: external rIdX1`);
    expect(p).toContain(`unreachable part ${UNKNOWN_PART}`);
    expect(p).toContain(`relationship added: ${SENTINEL_FACT} external`);
  });

  test('a removed or reordered calculation chain entry', () => {
    expect(
      problems(
        name,
        edit(CHAIN_PART, (t) => t.replace('<c r="B5"/>', ''))
      )
    ).toEqual(['calculation chain: entries changed']);
    expect(
      problems(
        name,
        edit(CHAIN_PART, (t) => t.replace('<c r="B4"/><c r="B5"/>', '<c r="B5"/><c r="B4"/>'))
      )
    ).toEqual(['calculation chain: entries changed']);
  });
});

describe('the unknown extension and its neighbors', () => {
  const name = 'edited-current';
  const EXT = /<extLst>.*<\/extLst>/;

  test('a changed mark of the unknown extension', () => {
    const p = problems(
      name,
      edit(TOTALS, (t) => t.replace('mark="sentinel-1"', 'mark="sentinel-2"'))
    );
    expect(p).toContain('unknown extension: content changed');
    expect(p).toContain('extensions of sheet Totals changed');
    expect(p).toContain('unknown extension: markup changed');
  });

  test('the extension list removed', () => {
    const p = problems(
      name,
      edit(TOTALS, (t) => t.replace(EXT, ''))
    );
    expect(p).toContain('unknown extension: 0 in the last x:extLst');
    expect(p).toContain('extensions of sheet Totals changed');
  });

  test('a neighbor added to the extension list', () => {
    const p = problems(
      name,
      edit(TOTALS, (t) =>
        t.replace('</extLst>', '<ext uri="{00000000-0000-4000-8000-0000000000AA}"/></extLst>')
      )
    );
    expect(p).toEqual(['extensions of sheet Totals changed']);
  });

  test('the extension list moved to the workbook', () => {
    const run = saved(name);
    if (!run.result.ok) throw new Error(name);
    const list = EXT.exec(decode(readPackage(run.result.bytes).get(TOTALS)!))![0];
    const p = problems(
      name,
      edit(TOTALS, (t) => t.replace(EXT, '')),
      edit(BOOK, (t) => t.replace('</workbook>', `${list}</workbook>`))
    );
    expect(p).toContain('extensions of workbook changed');
    expect(p).toContain('extensions of sheet Totals changed');
  });
});

describe('the calculation flags', () => {
  const calcPr = (f: (attrs: string) => string) =>
    edit(BOOK, (t) => t.replace(/<calcPr([^>]*)\/>/, (_m, a: string) => `<calcPr${f(a)}/>`));

  test('incomplete flags removed from a partial copy', () => {
    expect(
      problems(
        'edited-partial',
        calcPr((a) => a.replace(' fullCalcOnLoad="1"', ''))
      )
    ).toEqual(['calc flags {"fullCalcOnLoad":false,"calcCompleted":false,"calcOnSave":true}']);
    expect(
      problems(
        'edited-partial',
        edit(TOTALS, (t) => t.replace('<sheetCalcPr fullCalcOnLoad="1"/>', ''))
      )
    ).toEqual(['sheet flags {"Inputs":false,"Totals":false,"Notes":false}']);
  });

  test('incomplete flags added to a complete copy', () => {
    const p = problems(
      'edited-current',
      calcPr((a) => `${a} fullCalcOnLoad="1"`)
    );
    expect(p).toEqual([
      'calc flags {"fullCalcOnLoad":true,"calcCompleted":true,"calcOnSave":true}',
    ]);
  });

  test('a flag that is not a boolean', () => {
    const p = problems(
      'edited-current',
      calcPr((a) => `${a} calcCompleted="maybe"`)
    );
    expect(p).toEqual(['calc flags: bad boolean calcCompleted=maybe']);
  });

  test('calcOnSave and calcId kept as written; no attribute added', () => {
    expect(
      problems(
        'edited-calc-on-save-off',
        calcPr((a) => a.replace(' calcOnSave="0"', ''))
      )
    ).toEqual([
      'calc flags {"fullCalcOnLoad":true,"calcCompleted":false,"calcOnSave":true}',
      'calcPr calcOnSave: undefined, expected 0',
    ]);
    expect(
      problems(
        'edited-current',
        calcPr((a) => a.replace('191029', '191030'))
      )
    ).toEqual(['calcPr calcId: 191030, expected 191029']);
    expect(
      problems(
        'edited-current',
        calcPr((a) => `${a} iterate="1"`)
      )
    ).toEqual(['calcPr iterate: added']);
  });

  test('the workbook calcPr removed', () => {
    const p = problems(
      'edited-current',
      edit(BOOK, (t) => t.replace(/<calcPr[^>]*\/>/, ''))
    );
    expect(p).toEqual(['calcPr calcId: undefined, expected 191029']);
  });
});
