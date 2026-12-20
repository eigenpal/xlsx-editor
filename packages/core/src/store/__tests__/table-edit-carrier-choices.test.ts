// The readings of a formula carrier with `mc:AlternateContent` (change `workbook-table-editing`,
// task 2.1; ECMA-376 Part 3, 7.5 to 7.7 and 9.3). A reader selects the first `mc:Choice` whose
// `Requires` namespaces it understands, else the `mc:Fallback`. The check keeps one running list
// of the conditions under which no earlier `mc:Choice` is selected, so each branch costs work
// bounded by the limit on readings, and a branch that no reader can select is skipped. Each
// carrier is a small synthetic formula.

import { describe, expect, test } from 'bun:test';
import { parseXmlPart } from '../package/tree.ts';
import { carrierReadings } from '../table-edit/carrier-text.ts';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const choice = (requires: string, body: string) =>
  `<mc:Choice Requires="${requires}">${body}</mc:Choice>`;
const alt = (branches: string, fallback = '<mc:Fallback>2</mc:Fallback>') =>
  `<mc:AlternateContent>${branches}${fallback}</mc:AlternateContent>`;

function readings(content: string): readonly string[] | undefined {
  const xml =
    `<f xmlns="${NS}" xmlns:mc="${MC}" xmlns:foo="urn:example:foo" xmlns:bar="urn:example:bar">` +
    `SUM(Fruit[Q${content}ty])</f>`;
  const p = parseXmlPart('/xl/worksheets/sheet1.xml', xml);
  if (!p.ok) throw new Error('parse');
  const out = carrierReadings(p.part.root);
  return out && [...out].sort();
}

/** The sets that a reading builds, counted with a wrapper of the global `Set`. */
function sets(content: string): number {
  const Original = globalThis.Set;
  let made = 0;
  try {
    globalThis.Set = class extends Original<unknown> {
      constructor(entries?: Iterable<unknown> | null) {
        super(entries);
        made += 1;
      }
    } as SetConstructor;
    // One configuration takes every first choice, the other every fallback.
    const got = readings(content);
    expect(got?.map((r) => r.replace(/1+/, '1').replace(/2+/, '2'))).toEqual([
      'SUM(Fruit[Q1ty])',
      'SUM(Fruit[Q2ty])',
    ]);
  } finally {
    globalThis.Set = Original;
  }
  return made;
}

describe('work', () => {
  const sizes = [8, 16, 32, 64];
  test.each([
    [
      'repeated choices',
      (n: number) => alt(Array.from({ length: n }, () => choice('foo', '1')).join('')),
    ],
    [
      'independent alternates',
      (n: number) => Array.from({ length: n }, () => alt(choice('foo', '1'))).join(''),
    ],
  ])('%s cost the same for each more branch', (_, carrier) => {
    const counts = sizes.map((n) => sets(carrier(n)));
    const steps = counts.slice(1).map((c, i) => c - counts[i]!);
    // Each doubling adds twice the work of the doubling before: linear in the branches.
    expect(steps[1]).toBe(2 * steps[0]!);
    expect(steps[2]).toBe(2 * steps[1]!);
  });
});

describe('meaning', () => {
  test('a repeat of an earlier choice is never selected', () => {
    expect(
      readings(alt(choice('foo', 'A') + choice('foo', 'B'), '<mc:Fallback>C</mc:Fallback>'))
    ).toEqual(['SUM(Fruit[QAty])', 'SUM(Fruit[QCty])']);
  });

  test('choices of other namespaces, and of more than one, each give a reading', () => {
    expect(
      readings(alt(choice('foo', 'A') + choice('bar', 'B'), '<mc:Fallback>C</mc:Fallback>'))
    ).toEqual(['SUM(Fruit[QAty])', 'SUM(Fruit[QBty])', 'SUM(Fruit[QCty])']);
    expect(
      readings(alt(choice('foo bar', 'A') + choice('foo', 'B'), '<mc:Fallback>C</mc:Fallback>'))
    ).toEqual(['SUM(Fruit[QAty])', 'SUM(Fruit[QBty])', 'SUM(Fruit[QCty])']);
  });

  test('with no fallback, a reader that selects no choice takes nothing', () => {
    expect(readings(alt(choice('foo', 'A'), ''))).toEqual(['SUM(Fruit[QAty])', 'SUM(Fruit[Qty])']);
  });

  test('two alternates that require one namespace join by configuration', () => {
    expect(readings(alt(choice('foo', '1')) + alt(choice('foo', '1')))).toEqual([
      'SUM(Fruit[Q11ty])',
      'SUM(Fruit[Q22ty])',
    ]);
  });

  test('more readings than the limit give none', () => {
    const many = Array.from({ length: 5 }, (_, i) => alt(choice(`p${i}`, '1'))).join('');
    const xml =
      `<f xmlns="${NS}" xmlns:mc="${MC}" ` +
      Array.from({ length: 5 }, (_, i) => `xmlns:p${i}="urn:example:p${i}"`).join(' ') +
      `>${many}</f>`;
    const p = parseXmlPart('/xl/worksheets/sheet1.xml', xml);
    if (!p.ok) throw new Error('parse');
    expect(carrierReadings(p.part.root)).toBeUndefined();
  });
});
