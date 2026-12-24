/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import {
  MAX_COLS,
  MAX_FORMULA_DEPTH,
  MAX_FORMULA_LENGTH,
  MAX_FORMULA_TOKENS,
  MAX_ROWS,
  moveFormula,
  parseCellRef,
} from '@xlsx-editor.dev/core/store';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { calcFormulaCells } from '../../../../../scripts/fixtures/calc-catalog.ts';
import { parseFormulaText, type FormulaNode } from '../../formula/parser';
import { open } from '../../workbook-source/__tests__/fixtures';
import { provenCellSource } from '../../workbook-source/proven-source';
import { FormulaTemplates } from '../templates';

function fresh(text: string) {
  const parsed = parseFormulaText(text);
  if (!parsed.ok) throw new Error(parsed.problem);
  return parsed.tree;
}

describe('relative expressions in one connected index build', () => {
  test('the two line totals share the operator and keep distinct inputs', () => {
    const templates = new FormulaTemplates();
    const first = templates.read('B2*C2', 1, 3)!;
    const cold = templates.work();
    const second = templates.read('B3*C3', 2, 3)!;
    const cell = (col: number, start: number): FormulaNode => ({
      kind: 'reference',
      shape: 'cell',
      from: { col: { index: col, absolute: false }, row: { index: 2, absolute: false } },
      start,
    });
    expect(second).toEqual({
      nodes: [cell(1, 0), cell(2, 3), { kind: 'binary', op: '*', left: 0, right: 1, start: 2 }],
      root: 2,
    });
    expect(second).toEqual(fresh('B3*C3'));
    expect(first).toEqual(fresh('B2*C2'));
    expect(second.nodes[2]).toBe(first.nodes[2]);
    expect(cold).toMatchObject({ parses: 1, hits: 0, tokens: 3, bindings: 0 });
    expect(templates.work()).toMatchObject({
      codeUnits: 10,
      tokens: 6,
      parses: 1,
      grammarTokens: 3,
      parseTokens: 3,
      indexedTokens: 3,
      hits: 1,
      bindings: 3,
      entries: 1,
      retainedBytes: cold.retainedBytes,
    });
    // Same node count, wrong reader. A count alone cannot detect this change.
    const changed = templates.read('B3*D3', 2, 3)!;
    expect(changed.nodes.length).toBe(second.nodes.length);
    expect(changed).not.toEqual(second);
    expect(changed).toEqual(fresh('B3*D3'));
    expect(templates.work()).toMatchObject({ parses: 2, hits: 1 });
  });

  // From AA9 to AB10. Keep both the reference bounds and every following token offset.
  const translated: [string, string][] = [
    ['Z9+$Z9+Z$9+$Z$9', 'AA10+$Z10+AA$9+$Z$9'],
    ['SUM(Z9:$AB10,$A:Z,Z:AB,9:$10,$8:9)', 'SUM(AA10:$AB11,$A:AA,AA:AC,10:$10,$8:10)'],
    ['SUM((Z9:AA10,AA9:AB10 Z9:AB9))', 'SUM((AA10:AB11,AB10:AC11 AA10:AC10))'],
    ['Rate:Z9+Z9:INDEX(Z:Z,2)', 'Rate:AA10+AA10:INDEX(AA:AA,2)'],
    ["'A1''s prices'!Z9+'A1''s prices'!Rate", "'A1''s prices'!AA10+'A1''s prices'!Rate"],
    ["'[2]A:B'!$Z9+[3]S!Z$9+West:East!Z9", "'[2]A:B'!$Z10+[3]S!AA$9+West:East!AA10"],
    [
      ' -z009% + _xlfn.IF(Z9,,SUM(Z9,{1,2;3,4})) ',
      ' -AA10% + _xlfn.IF(AA10,,SUM(AA10,{1,2;3,4})) ',
    ],
    ['Z9&"Z9""+Z9"&T[Z9]&Sheet!#REF!', 'AA10&"Z9""+Z9"&T[Z9]&Sheet!#REF!'],
    ['SUM(Z9  AA9)+LOG10(Z9)', 'SUM(AA10  AB10)+LOG10(AA10)'],
  ];
  test.each(translated)('binds %s at the new origin', (before, after) => {
    for (const reverse of [false, true]) {
      const templates = new FormulaTemplates();
      const left = reverse ? templates.read(after, 9, 27) : templates.read(before, 8, 26);
      const right = reverse ? templates.read(before, 8, 26) : templates.read(after, 9, 27);
      expect(left).toEqual(fresh(reverse ? after : before));
      expect(right).toEqual(fresh(reverse ? before : after));
      expect(templates.work()).toMatchObject({ parses: 1, hits: 1, entries: 1 });
    }
  });

  test('equal text lengths can hide a change to an operator position', () => {
    const templates = new FormulaTemplates();
    const first = templates.read('Z$1+$A10', 9, 26)!;
    const second = templates.read('AA$1+$A9', 8, 27)!;
    expect(first.nodes.map((n) => n.start)).toEqual([0, 4, 3]);
    expect(second.nodes.map((n) => n.start)).toEqual([0, 5, 4]);
    expect(second).toEqual(fresh('AA$1+$A9'));
    expect(templates.work()).toMatchObject({ parses: 1, hits: 1 });
  });

  test('the calculation fixture and its translated copies match uncached parses', () => {
    const templates = new FormulaTemplates();
    const offsets = [
      [9, 26],
      [99, 27],
      [899, 702],
    ];
    for (const { ref, formula } of calcFormulaCells()) {
      const { row: r, col } = parseCellRef(ref)!;
      expect(templates.read(formula, r, col)).toEqual(fresh(formula));
      const before = templates.work();
      for (const [rows, cols] of offsets) {
        const moved = moveFormula(formula, { rows, cols });
        if (!moved.ok) throw new Error(moved.problem);
        expect(templates.read(moved.text, r + rows, col + cols)).toEqual(fresh(moved.text));
      }
      expect(templates.work().hits).toBe(before.hits + offsets.length);
    }
    expect(templates.work().parses).toBeGreaterThan(0);
  });

  test('absolute cells and exact syntax reuse the tree across origins', () => {
    const templates = new FormulaTemplates();
    const text = 'SUM($A$1:$XFD$1048576,Rate,$A:$B,$1:$2)';
    const first = templates.read(text, 0, 0);
    expect(first).toEqual(fresh(text));
    expect(templates.read(text, MAX_ROWS - 1, MAX_COLS - 1)).toBe(first);
    expect(templates.work()).toMatchObject({ parses: 1, hits: 1, bindings: 5 });
    const other = new FormulaTemplates();
    expect(other.read(text, 0, 0)).toEqual(first);
    expect(other.work()).toMatchObject({ parses: 1, hits: 0 });
  });

  test('the key distinguishes changes to the origin, spelling, shape, axes and sheet', () => {
    const templates = new FormulaTemplates();
    const texts = [
      'A1',
      'A$1',
      '$A1',
      '$A$1',
      'B1',
      'A2',
      'A1:A1',
      'A1:B1',
      'A1:A2',
      'A:A',
      '1:1',
      'S!A1',
      "'S'!A1",
      's!A1',
      '[1]S!A1',
      '[2]S!A1',
      'S!Rate',
      'S!rate',
      'Rate',
      'T[A1]',
      'T[B1]',
      'A1+1',
      'A1 +1',
      'A1-1',
      'SUM(A1)',
      'sum(A1)',
      '"A1"',
      '"A2"',
      '"a,b"&"c"',
      '"a"&"b,c"',
      "'a,b'!A1+'c'!A1",
      "'a'!A1+'b,c'!A1",
      'XFE1',
      'A1048577',
      '__proto__',
    ];
    for (const text of texts) expect(templates.read(text, 0, 0)).toEqual(fresh(text));
    expect(templates.read('A1', 1, 1)).toEqual(fresh('A1'));
    expect(templates.work()).toMatchObject({ parses: texts.length + 1, hits: 0 });
  });

  test('a shared child uses the translated master despite its own text and stored value', () => {
    // x:f (CT_CellFormula), ECMA-376 Part 1, 18.3.1.40.
    const master = 'Z9+$A9+Z$1+$C$2';
    const child = 'AA10+$A10+AA$1+$C$2';
    const rows =
      row(9, [`<c r="AA9"><f t="shared" si="0" ref="AA9:AB10">${master}</f><v>999</v></c>`]) +
      row(10, ['<c r="AB10"><f t="shared" si="0">BadInput</f><v>888</v></c>']);
    const templates = new FormulaTemplates();
    const { snapshot } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const made = provenCellSource(snapshot, null);
    if (!made.ok) throw new Error(made.refusal);
    expect(snapshot.work().translations).toBe(0);
    expect(templates.work()).toMatchObject({ entries: 0, parses: 0, tokens: 0, codeUnits: 0 });
    const results = [];
    for (const place of made.source.formulas()) {
      const input = made.source.cell(place.sheet, place.row, place.col);
      if (input.kind !== 'formula') throw new Error(input.kind);
      expect(input).toMatchObject({ type: 'shared', stored: null });
      results.push(templates.read(input.text, place.row, place.col));
    }
    expect(results).toEqual([fresh(master), fresh(child)]);
    expect(snapshot.work()).toMatchObject({ translations: 1, translatedUnits: master.length });
    expect(templates.work()).toMatchObject({
      parses: 1,
      hits: 1,
      codeUnits: master.length + child.length,
    });
  });
});

describe('template limits and refusals', () => {
  test('the last permitted token binds without recursion and the byte ceiling stays fixed', () => {
    const templates = new FormulaTemplates(Number.MAX_SAFE_INTEGER);
    const prefix = '1+'.repeat(MAX_FORMULA_TOKENS / 2 - 1);
    const first = prefix + 'A9%';
    const next = prefix + 'A10%';
    expect(templates.read(first, 8, 1)).toEqual(fresh(first));
    expect(templates.read(next, 9, 1)).toEqual(fresh(next));
    expect(templates.work()).toMatchObject({
      parses: 1,
      hits: 1,
      parseTokens: MAX_FORMULA_TOKENS,
      bindings: MAX_FORMULA_TOKENS,
    });
    const changed = prefix + 'B10%';
    expect(templates.read(changed, 9, 1)).toEqual(fresh(changed));
    expect(templates.work()).toMatchObject({ parses: 2, hits: 1, entries: 1, evictions: 1 });
    expect(templates.work().peakBytes).toBeLessThanOrEqual(4 * 1024 * 1024);
  });

  test('both token and parse refusals leave the previous template intact', () => {
    const templates = new FormulaTemplates();
    const first = templates.read('A1+1', 0, 0);
    const texts = [
      '',
      'A1+',
      'A1:Data!B2',
      'A1+1\u0000',
      'R1C1',
      '"open',
      'A1+FALſE',
      '{1,2;3}',
      '_xlfn.(1)',
      '1'.repeat(MAX_FORMULA_LENGTH + 1),
      '1+'.repeat(MAX_FORMULA_TOKENS / 2) + '1',
      '('.repeat(MAX_FORMULA_DEPTH + 1) + '1' + ')'.repeat(MAX_FORMULA_DEPTH + 1),
    ];
    for (const text of texts) {
      expect(parseFormulaText(text).ok).toBe(false);
      expect(templates.read(text, 0, 0)).toBeNull();
    }
    expect(templates.read('A1+1', 0, 0)).toBe(first);
    expect(templates.work()).toMatchObject({ refusals: texts.length, entries: 1, hits: 1 });
  });

  test('invalid origins stop before tokenization', () => {
    const templates = new FormulaTemplates();
    const invalid = [
      [-1, 0],
      [0, -1],
      [1.5, 0],
      [0, NaN],
      [MAX_ROWS, 0],
      [0, MAX_COLS],
    ];
    for (const [r, c] of invalid) expect(templates.read('A1', r, c)).toBeNull();
    expect(templates.work()).toMatchObject({ refusals: invalid.length, tokens: 0, entries: 0 });
  });

  test('the byte limit allows the last entry, evicts the oldest and bypasses larger entries', () => {
    const sample = new FormulaTemplates();
    sample.read('A1+1', 0, 0);
    const bytes = sample.work().retainedBytes;
    const templates = new FormulaTemplates(bytes);
    for (const text of ['A1+1', 'A1+1', 'A1+2', 'A1+2+3', 'A1+2', 'A1+1'])
      expect(templates.read(text, 0, 0)).toEqual(fresh(text));
    expect(templates.work()).toMatchObject({
      entries: 1,
      retainedBytes: bytes,
      peakBytes: bytes,
      parses: 4,
      hits: 2,
      evictions: 2,
      bypasses: 1,
    });
    for (const limit of [0, bytes - 1]) {
      const small = new FormulaTemplates(limit);
      expect(small.read('A1+1', 0, 0)).toEqual(fresh('A1+1'));
      expect(small.read('B2+1', 1, 1)).toEqual(fresh('B2+1'));
      expect(small.work()).toMatchObject({
        entries: 0,
        retainedBytes: 0,
        hits: 0,
        parses: 2,
        bypasses: 2,
      });
    }
  });

  test('many distinct small expressions cannot grow the number of entries', () => {
    const templates = new FormulaTemplates();
    for (let i = 0; i <= 512; i += 1)
      expect(templates.read(String(i), 0, 0)).toEqual(fresh(String(i)));
    expect(templates.work()).toMatchObject({ entries: 512, evictions: 1, parses: 513 });
    expect(templates.read('512', 0, 0)).toEqual(fresh('512'));
    expect(templates.read('0', 0, 0)).toEqual(fresh('0'));
    expect(templates.work()).toMatchObject({ entries: 512, evictions: 2, parses: 514, hits: 1 });
  });
});

test('a large series of lookup calls keeps every key and source position', () => {
  const t = new FormulaTemplates();
  const first = t.read('VLOOKUP(1,A:B,2)', 0, 2);
  for (let i = 1; i <= 1000; i++) {
    const text = `VLOOKUP(${i},A:B,2)`;
    expect(t.read(text, i, 2)).toEqual(fresh(text));
  }
  expect(t.work()).toMatchObject({ entries: 1, parses: 1, hits: 1000 });
  expect(first).toEqual(fresh('VLOOKUP(1,A:B,2)'));
});

test('keep signs, digits, array items and numerical errors distinct when binding a call', () => {
  const t = new FormulaTemplates();
  for (const text of [
    'SUM(A1,-0,1,2)',
    'SUM(A1,-3,123456789012345,0004)',
    'SUM(A1,-4,3,1)',
    'SUM(A1,-2,1E400,2)',
    'SUM(A1,-3,1E5,6)',
    'SUM(A1,-3,0.75,8)',
    'SUM(A1,-3,10000000000000001,2)',
    'SUM(A1,-3,10000000000000002,2)',
    'SUM(A1,{1,2;3,4},56)',
    'SUM(A1,{1,2;3,5},78)',
    'SUM(A1,{1,2;3,4},56)',
    'SUM(A1,1,"22",IF(A1,34,5))',
    'SUM(A1,123,"22",IF(A1,0,67))',
  ]) {
    const parsed = fresh(text);
    expect(parsed).not.toBeNull();
    expect(t.read(text, 0, 1)).toEqual(parsed);
  }
});
