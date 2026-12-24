// The words of the formula help (`formula-help.ts`) and their catalog, `formulaBar.help`. Each entry
// describes a function of ECMA-376 Part 1, 18.17.7, that the list offers. Its example is a call that
// the signature of the function allows, and each argument that the caret can reach has a note.

import { describe, expect, test } from 'bun:test';
import { en } from '@xlsx-editor.dev/i18n';
import { readFormulaInput } from '../../store/formula/format.ts';
import { PREDEFINED_FUNCTIONS } from '../../store/formula/predefined-functions.generated.ts';
import type { EditorTranslate } from '../cell-input.ts';
import { englishText } from '../english.ts';
import { choiceHelp, exampleParts, hintHelp } from '../formula-help.ts';
import { argumentLabel } from '../formula-labels.ts';
import { formulaHint, formulaSuggestions, neededArgument } from '../formula-suggest.ts';

interface Entry {
  readonly about: string;
  readonly example: string;
  readonly use: string;
  readonly argument?: Readonly<Record<string, string>>;
}
const HELP = en.formulaBar.help;
const ENTRIES = Object.entries(HELP.functions) as [string, Entry][];
const NONE = HELP.noDescription;

const hintOf = (draft: string) => {
  const found = formulaHint(draft, draft.length);
  if (!found) throw new Error(`no hint for ${draft}`);
  return found;
};
/** The help of the call at the end of `draft`. */
const helpAt = (draft: string, t: EditorTranslate = englishText) => hintHelp(hintOf(draft), t);

/** The English catalog with no entry for `name`, as for a function that the catalog does not have. */
const without =
  (name: string): EditorTranslate =>
  (key, params) =>
    key.startsWith(`formulaBar.help.functions.${name}.`) ? key : englishText(key, params);

/** The arguments of the first call to `name` in `example`. */
function argumentsOf(example: string, name: string): string[] {
  const given: string[] = [];
  for (let i = 0; exampleParts(example, name, i)[1]; i += 1)
    given.push(exampleParts(example, name, i)[1]);
  return given;
}

/** Every function with a signature. The list suggests no other function. */
const OFFERED = [...PREDEFINED_FUNCTIONS].filter((name) =>
  formulaHint(`=${name}(`, name.length + 2)
);

/** The labels that the arguments of `name` can have. A list repeats its groups, so 8 are enough. */
function labelsOf(name: string): Set<string> {
  const labels = new Set<string>();
  for (let i = 0; i < 8; i += 1) {
    const { args, active } = hintOf(`=${name}(${','.repeat(i)}`);
    const label = argumentLabel(name, args, active);
    if (label) labels.add(label);
  }
  return labels;
}

const own = (name: string): Readonly<Record<string, string>> =>
  ENTRIES.find((entry) => entry[0] === name)?.[1].argument ?? {};

describe('the catalog of the help', () => {
  test('describes each offered function and no other one, in complete short sentences', () => {
    expect(OFFERED.length).toBeGreaterThan(100);
    expect(ENTRIES.map(([name]) => name).sort()).toEqual([...OFFERED].sort());
    for (const [name, { about, use }] of ENTRIES) {
      expect(about, name).toMatch(/^[A-Z].*\.$/);
      expect(about.length, name).toBeLessThanOrEqual(110);
      expect(use, name).toMatch(/^[A-Z0-9].*[^.]$/);
      expect(use.length, name).toBeLessThanOrEqual(45);
    }
  });

  test('each function that the list suggests has a description and an example', () => {
    const seen = new Set<string>();
    // The list has at most eight rows, so each start of each name is necessary to see every row.
    for (const name of OFFERED)
      for (let end = 1; end <= name.length; end += 1) {
        const draft = `=${name.slice(0, end)}`;
        for (const row of formulaSuggestions(draft, draft.length, draft.length)) {
          seen.add(row.name);
          const help = choiceHelp(row, englishText);
          expect(help.about, row.name).not.toBe(NONE);
          expect(help.example?.join(''), row.name).toContain(`${row.name}(`);
          expect(help.use, row.name).not.toBe('');
        }
      }
    // `LOG10` with no parenthesis is a cell reference (18.17.5.1), and `LOG` suggests it.
    expect([...seen].sort()).toEqual([...OFFERED].sort());
  });

  test.each(ENTRIES)('the example of %s is a call with its required arguments', (name, entry) => {
    const { example } = entry;
    expect(example.startsWith('=')).toBe(true);
    // A user can enter the example as it is.
    expect(readFormulaInput(example.slice(1))).toEqual({ ok: true, text: example.slice(1) });
    // Each call of the example, with the ones inside another call.
    const calls = example.replace(/"[^"]*"/g, '').match(/[A-Z][A-Z0-9]*(?=\()/g) ?? [];
    expect(calls).toContain(name);
    for (const called of new Set(calls)) {
      const given = argumentsOf(example, called);
      expect(example).toContain(`${called}(${given.join(',')})`);
      expect(neededArgument(called, given.length)).toBeNull();
      const last = hintOf(`=${called}(${','.repeat(Math.max(0, given.length - 1))}`);
      if (given.length > 0) expect(last.active).toBeLessThan(last.args.length);
    }
    // The list of the standard has no separator other than the comma (18.17.2.4).
    expect(example).not.toContain(';');
  });

  test.each(ENTRIES)('the help of %s marks each argument of its example', (name, { example }) => {
    argumentsOf(example, name).forEach((argument, i) => {
      const help = helpAt(`=${name}(${','.repeat(i)}`);
      expect(help.example?.[0]).toEndWith(i === 0 ? `${name}(` : ',');
      expect(help.example?.[1]).toBe(argument);
      expect(help.example?.[2]).toMatch(/^[,)]/);
      expect(help.example?.join('')).toBe(example);
      expect(help.note).not.toBe('');
    });
  });

  test('has a note for each argument of each offered function', () => {
    const missing = OFFERED.flatMap((name) =>
      [...labelsOf(name)]
        .filter((label) => !(label in HELP.argument) && !own(name)[label])
        .map((label) => `${name}: ${label}`)
    );
    expect(missing).toEqual([]);
  });

  test('has no note that no argument uses', () => {
    const used = new Set(OFFERED.flatMap((name) => [...labelsOf(name)]));
    expect(Object.keys(HELP.argument).filter((label) => !used.has(label))).toEqual([]);
    for (const [name, { argument = {} }] of ENTRIES)
      expect(
        Object.keys(argument).filter((label) => !labelsOf(name).has(label)),
        name
      ).toEqual([]);
  });
});

describe('the example around its argument', () => {
  test.each([
    ['=IF(A1>0,"a, b",SUM(B1,B2))', 'IF', 0, 'A1>0'],
    ['=IF(A1>0,"a, b",SUM(B1,B2))', 'IF', 1, '"a, b"'],
    ['=IF(A1>0,"a, b",SUM(B1,B2))', 'IF', 2, 'SUM(B1,B2)'],
    // A quotation mark in a text is two marks.
    ['=FIND("""",A1)', 'FIND', 1, 'A1'],
    ['=TEXT("(",")")', 'TEXT', 1, '")"'],
    // The name of another function can end with this name.
    ['=SUMIF(A1:A3,1)+IF(B1,2)', 'IF', 0, 'B1'],
    ['=ROUND(A1,2)', 'ROUND', 2, ''],
    ['=ROUND(A1,2)', 'ROUND', -1, ''],
    ['=TODAY()', 'TODAY', 0, ''],
    ['=SUM(A1', 'SUM', 0, ''],
    ['=1+1', 'SUM', 0, ''],
  ] as const)('%s: argument %#', (text, name, active, expected) => {
    const parts = exampleParts(text, name, active);
    expect(parts[1]).toBe(expected);
    expect(parts.join('')).toBe(text);
  });
});

describe('the help of a row and of a call', () => {
  test('a row has its description and an example with no active argument', () => {
    const [first] = formulaSuggestions('=SUMI', 5, 5);
    expect(choiceHelp(first!, englishText)).toEqual({
      about: 'Adds the cells that match one condition.',
      example: ['=SUMIF(B2:B20,"Travel",D2:D20)', '', ''],
      use: 'Total travel cost',
      note: '',
    });
  });

  test('a call has the note and the example of the argument at the caret', () => {
    const help = helpAt('=SUMIF(A1:A9,');
    expect(help.example).toEqual(['=SUMIF(B2:B20,', '"Travel"', ',D2:D20)']);
    expect(help.note).toBe(HELP.argument.condition);
  });

  test('a function can have its own note for an argument', () => {
    expect(helpAt('=SUMIF(').note).toBe(HELP.functions.SUMIF.argument.range);
    expect(helpAt('=SUMPRODUCT(').note).not.toBe(HELP.functions.SUMIF.argument.range);
  });

  test('a function with no entry says so, and keeps the note of its argument', () => {
    const none = { about: NONE, example: null, use: '' };
    const partial = without('SQRT');
    expect(helpAt('=SQRT(', partial)).toEqual({ ...none, note: HELP.argument.number });
    const row = formulaSuggestions('=SQRT', 5, 5)[0]!;
    expect(choiceHelp(row, partial)).toEqual({ ...none, note: '' });
    expect(helpAt('=SUM(', partial).about).toBe(HELP.functions.SUM.about);
  });

  test('an argument past the last one has no note', () => {
    const help = helpAt('=ROUND(1,2,');
    expect(help.note).toBe('');
    expect(help.example?.[1]).toBe('');
  });

  test('a catalog with no help shows no key as a description, an example, or a note', () => {
    const keys: EditorTranslate = (key) => key;
    const help = helpAt('=SUMIF(', keys);
    expect(help).toEqual({
      about: 'formulaBar.help.noDescription',
      example: null,
      use: '',
      note: '',
    });
  });
});
