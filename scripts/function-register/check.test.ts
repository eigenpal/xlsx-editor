// The register check passes on the repository and finds each fault: a changed table without a
// version bump, a stale generated module, a wrong standard name or treatment count, a changed
// investigation list, a handler outside the first set or with no ordinary case, and evidence that
// is stale, missing, outside the repository or without its test. Small, trusted, in memory.
import { describe, expect, test } from 'bun:test';
import { resultProblems } from './observe';
import { syntaxProblems } from './syntax';
import { readFormulaInput, moveCopiedFormula } from '../../packages/core/src/store/formula/format';
import { createHash } from 'node:crypto';
import { FUNCTION_REGISTER, INVENTORY } from '../../packages/server/src/function-register/index';
import { EVIDENCE } from '../../packages/server/src/function-register/evidence/index';
import type {
  EvidenceRecord,
  InventoryRow,
} from '../../packages/server/src/function-register/types';
import { changes, committed, decide, formatted, moduleText } from './build';
import {
  allProblems,
  engineProblems,
  evidenceProblems,
  inventoryProblems,
  moduleProblems,
  repoReader,
  separateProblems,
} from './check';
import {
  FUNCTIONS_MD,
  OUT,
  PREDEFINED,
  REGISTER_MD,
  inventoryDigest,
  predefinedNames,
  quotedUnder,
  readText,
  registerRows,
} from './parse';

const registerMd = readText(REGISTER_MD);
const functionsMd = readText(FUNCTIONS_MD);
const predefined = predefinedNames(readText(PREDEFINED));
const rows = registerRows(registerMd).rows;

describe('the repository', () => {
  test('passes every check', () => {
    expect(allProblems(repoReader())).toEqual([]);
  });

  test('the table rows equal the generated inventory, and the module is current', () => {
    expect(rows).toEqual(INVENTORY.map((r) => ({ ...r })));
    expect(moduleProblems(registerMd, readText(OUT))).toEqual([]);
    expect(quotedUnder(functionsMd, 'Additional cases to investigate')).toHaveLength(19);
  });
});

describe('formula entry stays separate from execution', () => {
  test('rejects a signature that names another function, with or without a saved prefix', () => {
    const entry = FUNCTION_REGISTER.entries.get('LET')!;
    for (const spelling of [
      'SUM',
      '_xlfn.SUM',
      '_xlfn._xlws.SUM',
      '_xlpm.LET',
      '_xlfn._xlfn.LET',
      '_xlfn.LET',
    ]) {
      const row = {
        ...entry,
        signatures: [
          {
            id: 'one',
            source: 'synthetic review',
            minArgs: 1,
            maxArgs: 1,
            optional: [],
            modes: ['default'],
            review: {
              spelling,
              aliases: [],
              argumentKinds: ['number'],
              evaluationOrder: 'left to right',
              resultShape: 'scalar',
              dependencies: 'arguments',
              volatility: 'Inputs' as const,
              cost: 'one step per argument',
            },
          },
        ],
      };
      expect(syntaxProblems({ ...FUNCTION_REGISTER, list: [row] })).toEqual(
        spelling === '_xlfn.LET' ? [] : ['LET/one: saved spelling differs from input']
      );
    }
  });
  test('rejects a missing text argument, a duplicated prefix and an untranslated path input', () => {
    const faults = syntaxProblems(
      FUNCTION_REGISTER,
      (text) =>
        ['DBCS()', '_xlfn._xlfn.ENCODEURL(A1)'].includes(text)
          ? { ok: true, text }
          : readFormulaInput(text),
      (text, offset) =>
        text === '_xlfn.FILTERXML(A1,"/r")' ? { ok: true, text } : moveCopiedFormula(text, offset)
    );
    expect(new Set(faults)).toEqual(
      new Set([
        'DBCS: missing arguments accepted',
        '_xlfn._xlfn.ENCODEURL: expected unsupported-function on entry',
        'FILTERXML: wrong copied spelling',
        'filterxml: wrong copied spelling',
        '_xlfn.FILTERXML: wrong copied spelling',
      ])
    );
  });
  test('detects a missing sheet prefix, a stale lookup reference and an extra argument', () => {
    const faults = syntaxProblems(
      FUNCTION_REGISTER,
      (text) => {
        if (text === 'FILTER(a1,TRUE,0)') return { ok: true, text: '_xlfn.FILTER(A1,TRUE,0)' };
        if (text === 'RANDARRAY(1,1,1,1,1,1)') return { ok: true, text };
        return readFormulaInput(text);
      },
      (text, offset) =>
        text.startsWith('_xlfn.XLOOKUP(') ? { ok: true, text } : moveCopiedFormula(text, offset)
    );
    expect(new Set(faults)).toEqual(
      new Set([
        'FILTER: wrong entry spelling',
        'RANDARRAY: too many arguments accepted',
        'XLOOKUP: wrong copied spelling',
        'xlookup: wrong copied spelling',
        '_xlfn.XLOOKUP: wrong copied spelling',
      ])
    );
  });

  test('refuses a new spelling, an incorrect translation and an unverified extension', () => {
    const changed = {
      ...FUNCTION_REGISTER,
      list: FUNCTION_REGISTER.list.map((row) =>
        row.key === 'LET' ? { ...row, status: 'verified' as const } : row
      ),
    };
    const problems = syntaxProblems(
      changed,
      (text) => (text === '_xlfn.SUM(A1)' ? { ok: true, text } : readFormulaInput(text)),
      (text, offset) => (text === 'ACOS(A1)' ? { ok: true, text } : moveCopiedFormula(text, offset))
    );
    expect(new Set(problems)).toEqual(
      new Set([
        'LET: verified without input syntax',
        '_xlfn.SUM: expected unsupported-function on entry',
        'ACOS: wrong copied spelling',
        'acos: wrong copied spelling',
      ])
    );
  });
});

describe('the table reader', () => {
  const head = registerMd.slice(0, registerMd.indexOf('| `'));
  const table = (line: string) => `${head}${line}\n`;
  test('a row outside the vocabulary or the layout stops the build', () => {
    const good =
      '| `ABS` | Math and trigonometry | 18.17.7.1 | First set | Inputs | Arguments | General |';
    expect(registerRows(table(good)).rows).toHaveLength(1);
    for (const [bad, text] of [
      [good.replace('First set', 'Firstset'), 'unknown treatment'],
      [good.replace('Inputs', 'Always'), 'unknown recheck'],
      [good.replace('18.17.7.1', '18.17.7'), 'definition'],
      [good.replace(' General |', ''), 'seven fields'],
      [good.replace('`ABS`', '`A BS`'), 'identifier'],
      [`${good}\n${good.replace('`ABS`', '`abs`')}`, 'duplicate'],
    ])
      expect(() => registerRows(table(bad!))).toThrow(text);
  });
});

describe('versioned build', () => {
  test('a changed table needs the next version; an unchanged one keeps it', () => {
    const d = 'b'.repeat(64);
    expect(decide(null, d, null)).toEqual({ ok: true, version: 1 });
    expect(decide({ version: 3, digest: d }, d, null)).toEqual({ ok: true, version: 3 });
    expect(decide({ version: 3, digest: d }, d, 4)).toMatchObject({ ok: false });
    expect(decide({ version: 3, digest: 'c'.repeat(64) }, d, null)).toMatchObject({
      ok: false,
      reason: 'the inventory changed: review it, then pass --version 4',
    });
    expect(decide({ version: 3, digest: 'c'.repeat(64) }, d, 5)).toMatchObject({ ok: false });
    expect(decide({ version: 3, digest: 'c'.repeat(64) }, d, 4)).toEqual({ ok: true, version: 4 });
  });

  test('the build lists added, removed and changed identifiers', () => {
    const edited = rows
      .filter((r) => r.name !== 'ABS')
      .map((r) => (r.name === 'SUM' ? { ...r, cost: 'Order' as const } : r));
    edited.push({ ...rows[0]!, name: 'NEWNAME' });
    expect(changes(rows, edited)).toEqual({
      added: ['NEWNAME'],
      removed: ['ABS'],
      changed: ['SUM'],
    });
  });

  test('a changed table or a stale module is a problem', () => {
    const generated = readText(OUT);
    const changed = registerMd.replace(
      '| `SUM` | Math and trigonometry | 18.17.7.306 |',
      '| `SUM` | Statistical | 18.17.7.306 |'
    );
    expect(changed).not.toBe(registerMd);
    const candidate = registerRows(changed);
    const regenerated = formatted(moduleText(candidate.rows, 1, inventoryDigest(candidate.lines)));
    expect(moduleProblems(changed, regenerated).join()).toContain('approved revision');
    expect(moduleProblems(changed, generated)).toEqual([
      'the table changed: review it and run the build with --version 2',
    ]);
    expect(moduleProblems(registerMd, generated.replace("'ABS|", "'ABS |"))).toEqual([
      'the inventory module is not current: run the build',
    ]);
    expect(moduleProblems(registerMd, null)).toEqual(['the inventory module is missing']);
    const { lines } = registerRows(registerMd);
    expect(committed(generated)).toEqual({ version: 1, digest: inventoryDigest(lines) });
    expect(() => formatted(`${'x'.repeat(101)}\n`)).toThrow('passes 100 columns');
    expect(moduleText(rows, 1, inventoryDigest(lines))).toBe(generated);
  });
});

describe('inventory, separate cases and engine faults', () => {
  const swap = (name: string, patch: Partial<InventoryRow>) =>
    rows.map((r) => (r.name === name ? { ...r, ...patch } : r));

  test('the standard names, treatments, first set and inert names are fixed', () => {
    expect(inventoryProblems(rows, predefined)).toEqual([]);
    expect(
      inventoryProblems(swap('SUM', { definition: '18.17.7.305' }), predefined).join()
    ).toContain('SUM: not the name of 18.17.7.305');
    expect(
      inventoryProblems(
        rows.filter((r) => r.name !== 'ZTEST'),
        predefined
      ).join()
    ).toContain('ZTEST: not a standard entry');
    expect(
      inventoryProblems(swap('HYPERLINK', { treatment: 'Local' }), predefined).join()
    ).toContain('HYPERLINK: not inert');
    expect(inventoryProblems(swap('ACOT', { treatment: 'Inert' }), predefined).join()).toContain(
      'ACOT: inert'
    );
    expect(inventoryProblems(swap('ABS', { treatment: 'Local' }), predefined).join()).toContain(
      'the first set differs'
    );
    expect(
      inventoryProblems(swap('ACOT', { definition: '18.17.7.4' }), predefined).join()
    ).toContain('extension: 178');
    // One row moves between two non-fixed treatments: only the planned counts catch it.
    expect(inventoryProblems(swap('MROUND', { treatment: 'Field' }), predefined)).toEqual([
      'treatment Local: 473, planned 474',
      'treatment Field: 10, planned 9',
    ]);
  });

  test('the investigations equal functions.md and stay outside the register', () => {
    expect(separateProblems(functionsMd, INVENTORY)).toEqual([]);
    expect(separateProblems(functionsMd.replace('`PY`', 'PY'), INVENTORY).join()).toContain(
      'differ from functions.md'
    );
    const held = [...INVENTORY, { ...INVENTORY[0]!, name: 'Series' }];
    expect(separateProblems(functionsMd, held).join()).toContain('SERIES: also a register entry');
  });

  test('handlers and the first set match, and each handler has an ordinary case', () => {
    const names = INVENTORY.filter((r) => r.treatment === 'First set').map((r) => r.name);
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE)).toEqual([]);
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['OFFSET', 'INDIRECT'])).toEqual([]);
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['CALL'])).not.toEqual([]);
    const recordHandlers = [
      '.GETFIELDS',
      'ENTITY',
      'FIELDVALUE',
      'ISFORMULA',
      'FORMULATEXT',
      'SHEET',
      'SHEETS',
      'CELL',
      'INFO',
      'PHONETIC',
    ];
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['CUBESET'])).not.toEqual([]);
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, recordHandlers)).toEqual([]);
    for (const handler of recordHandlers) {
      const missing = EVIDENCE.filter((r) => r.name.toUpperCase() !== handler);
      expect(engineProblems(names, FUNCTION_REGISTER, missing, [handler])).toEqual([
        'connected handler ' + handler + ': no passing ordinary case',
      ]);
    }
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['WEBSERVICE'])).not.toEqual([]);
    expect(
      engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['.GETFIELDS', '.GETFIELDS'])
    ).not.toEqual([]);
    expect(
      engineProblems(
        names,
        FUNCTION_REGISTER,
        EVIDENCE.filter((r) => r.name !== 'OFFSET'),
        ['OFFSET']
      )
    ).not.toEqual([]);
    expect(engineProblems(names, FUNCTION_REGISTER, EVIDENCE, ['ABS'])).not.toEqual([]);
    expect(engineProblems([...names, 'ACOT'], FUNCTION_REGISTER, EVIDENCE).join()).toContain(
      'handler ACOT: not a first set entry'
    );
    expect(
      engineProblems(
        names.filter((n) => n !== 'ABS'),
        FUNCTION_REGISTER,
        EVIDENCE
      )
    ).toEqual(['ABS: a first set entry with no handler']);
    const without = EVIDENCE.filter((r) => !(r.name === 'TRIM' && r.kind === 'ordinary'));
    expect(engineProblems(names, FUNCTION_REGISTER, without)).toEqual([
      'handler TRIM: no passing ordinary case',
    ]);
  });
});

describe('evidence faults', () => {
  const text = "test('ok title', () => {});\n";
  const sha = createHash('sha256').update(text).digest('hex');
  const record = (file: string, title = 'ok title', digest = sha): EvidenceRecord => ({
    name: 'SUM',
    signature: null,
    mode: null,
    kind: 'ordinary',
    result: 'pass',
    test: { file, title, sha256: digest },
  });
  const read = (file: string) => (file === 'packages/x.test.ts' ? text : null);

  test('a comment, a skipped suite, a computed name and duplicate titles cannot prove a case', () => {
    const file = 'packages/x.test.ts';
    for (const bad of [
      '// ' + text,
      `describe.skip('skip',()=>{${text}})`,
      text.replace("'ok title'", "'ok title'+' extra'"),
      text + text,
    ]) {
      const current = createHash('sha256').update(bad).digest('hex');
      expect(evidenceProblems([record(file, 'ok title', current)], () => bad)).not.toEqual([]);
    }
  });

  test('the result must match one successful test with an assertion', () => {
    const file = 'packages/x.test.ts';
    const item = '<testcase file="packages/x.test.ts" name="ok title" assertions="1"/>';
    const check = (body: string) =>
      resultProblems(
        [record(file)],
        '<testsuites><testsuite>' + body + '</testsuite></testsuites>'
      );
    expect(check(item)).toEqual([]);
    for (const bad of [
      '',
      item + item,
      item.replace('x.test', 'y.test'),
      item.replace('ok title', 'extra'),
      item.replace('="1"', '="0"'),
      item.replace('/>', '><skipped/></testcase>'),
      item.replace('/>', '><failure/></testcase>'),
    ])
      expect(check(bad)).not.toEqual([]);
  });

  test('a current record passes', () => {
    expect(evidenceProblems([record('packages/x.test.ts')], read)).toEqual([]);
  });

  test('stale, missing, private and untitled records fail', () => {
    expect(
      evidenceProblems([record('packages/x.test.ts', 'ok title', 'd'.repeat(64))], read).join()
    ).toContain(`stale, packages/x.test.ts now has digest ${sha}`);
    expect(evidenceProblems([record('packages/y.test.ts')], read).join()).toContain(
      'does not exist'
    );
    for (const file of ['local/x.test.ts', '../x.test.ts', '/tmp/x.test.ts', 'packages/../x.ts'])
      expect(evidenceProblems([record(file)], read).join()).toContain(
        'not a committed repository path'
      );
    expect(evidenceProblems([record('packages/x.test.ts', 'other title')], read).join()).toContain(
      'has no test with this title'
    );
  });

  test('the committed evidence names real tests with current digests', () => {
    expect(evidenceProblems(EVIDENCE, repoReader())).toEqual([]);
    expect(new Set(EVIDENCE.map((r) => r.test.file)).size).toBe(67);
  });
});
