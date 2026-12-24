/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The function register derives each status from proof only (server-workbook-calculation task
// 4.1): the committed register has no verified entry, and a synthetic register reaches `verified`
// only with a reviewed signature and every required case of every mode. Small and in memory.
import { describe, expect, test } from 'bun:test';
import { coverageReport, coverageText } from '../coverage';
import { FUNCTION_REGISTER, INVENTORY, INVENTORY_SHA256, REGISTER_VERSION } from '../index';
import { inventoryRow } from '../inventory';
import { ownerOf } from '../owners';
import {
  buildRegister,
  registerProblems,
  requiredKinds,
  signatureKey,
  type RegisterInput,
} from '../register';
import type { CaseKind, EvidenceRecord, InventoryRow, Signature } from '../types';

const SHA = 'a'.repeat(64);
const row = (
  name: string,
  treatment: InventoryRow['treatment'],
  family = 'Logical'
): InventoryRow => ({
  name,
  family,
  definition: 'extension',
  treatment,
  recheck: treatment === 'Inert' ? 'Never' : 'Inputs',
  references: 'Arguments',
  cost: treatment === 'Inert' ? 'Refuse' : 'General',
});
const sig = (id: string, optional: number[] = [], modes = ['default']): Signature => ({
  id,
  source: 'synthetic review',
  minArgs: Math.max(1, ...optional.map((i) => i + 1)) - optional.length,
  maxArgs: Math.max(1, ...optional.map((i) => i + 1)),
  review: {
    spelling: 'LOC',
    aliases: [],
    argumentKinds: Array<string>(Math.max(1, ...optional.map((i) => i + 1))).fill('number'),
    evaluationOrder: 'left to right',
    resultShape: 'scalar',
    dependencies: 'arguments',
    volatility: 'Inputs',
    cost: 'one step per argument',
  },
  optional,
  modes,
});
const rec = (
  name: string,
  kind: CaseKind,
  signature: string | null = 'default',
  mode: string | null = 'default',
  result: EvidenceRecord['result'] = 'pass'
): EvidenceRecord => ({
  name,
  signature,
  mode: signature === null ? null : mode,
  kind,
  result,
  test: { file: 'synthetic.test.ts', title: `${name} ${kind} ${mode}`, sha256: SHA },
});
const BASE: CaseKind[] = [
  'ordinary',
  'boundary',
  'error',
  'coercion',
  'array-or-reference',
  'save',
];
function pin<T extends Pick<EvidenceRecord, 'name' | 'signature' | 'signatureKey'>>(
  r: T,
  over: Partial<RegisterInput>
): T {
  const s = over.signatures?.get(r.name)?.find((s) => s.id === r.signature);
  return !s || r.signatureKey !== undefined ? r : { ...r, signatureKey: signatureKey(s) };
}
const input = (over: Partial<RegisterInput>): RegisterInput => ({
  inventory: [row('LOC', 'Local'), row('SNAP', 'Snapshot'), row('INERTX', 'Inert')],
  signatures: new Map(),
  ...over,
  evidence: (over.evidence ?? []).map((r) => pin(r, over)),
  inapplicable: (over.inapplicable ?? []).map((r) => pin(r, over)),
});
const statusOf = (i: RegisterInput, key: string) =>
  buildRegister(i, { version: 1, digest: SHA }).entries.get(key)!;

describe('review controls', () => {
  const base = sig('default');
  const signatures = new Map([['LOC', [base]]]);
  test('each bound case pins the signature, including spelling and execution rules', () => {
    const judged = input({ signatures, evidence: BASE.map((k) => rec('LOC', k)) });
    expect(statusOf(judged, 'LOC').status).toBe('verified');
    for (const change of [
      { minArgs: 2, maxArgs: 2, review: { ...base.review!, argumentKinds: ['number', 'number'] } },
      { review: { ...base.review!, cost: 'one step' } },
      { review: { ...base.review!, spelling: '_xlfn.LOC' } },
      { review: { ...base.review!, aliases: ['OLD'] } },
    ]) {
      expect(() =>
        statusOf({ ...judged, signatures: new Map([['LOC', [{ ...base, ...change }]]]) }, 'LOC')
      ).toThrow('changed signature');
    }
    const proposed = input({
      signatures: new Map([['LOC', [{ ...base, review: null }]]]),
      evidence: judged.evidence.map(({ signatureKey: _, ...r }) => r),
    });
    expect(statusOf(proposed, 'LOC').status).toBe('partial');
  });
  test('a reason cannot replace evidence of use, preservation or refusal', () => {
    for (const [name, kind] of [
      ['LOC', 'ordinary'],
      ['LOC', 'save'],
      ['SNAP', 'input-absent'],
      ['INERTX', 'no-action'],
      ['INERTX', 'preserved'],
      ['LOC', 'optional:1:empty'],
      ['LOC', 'optional:1:omitted'],
    ] as const) {
      const params = input({
        signatures: new Map([[name, [sig('default', [1])]]]),
        inapplicable: [
          { name, kind, mode: 'default', signature: 'default', reason: 'a reviewed statement' },
        ],
      });
      expect(registerProblems(params).join()).toContain('must run');
    }
  });
  test('a skip blocks a restriction even with two other passes', () => {
    const e = [
      rec('INERTX', 'no-action', null),
      rec('INERTX', 'preserved', null),
      {
        ...rec('INERTX', 'no-action', null, null, 'skip'),
        test: { file: 'two.test.ts', title: 'another', sha256: SHA },
      },
    ];
    expect(statusOf(input({ evidence: e }), 'INERTX').next).toContain('skip');
  });
  test('the next missing or failed mode owns the exception', () => {
    const s = {
      ...sig('default', [], ['scalar', 'spill']),
      review: { ...base.review!, owners: [['spill', '4.5']] as const },
    };
    for (const result of [null, 'fail'] as const) {
      const evidence = BASE.map((k) => rec('LOC', k, 'default', 'scalar'));
      if (result) evidence.push(rec('LOC', 'ordinary', 'default', 'spill', result));
      const i = input({ signatures: new Map([['LOC', [s]]]), evidence });
      const report = coverageReport(buildRegister(i, { version: 1, digest: SHA }));
      expect(report.exceptions.find((x) => x.name === 'LOC')?.owner).toBe('4.5');
    }
    const i = input({
      inventory: [row('INERTX', 'Inert')],
      signatures: new Map([['INERTX', [{ ...base, review: null }]]]),
      evidence: [rec('INERTX', 'no-action'), rec('INERTX', 'preserved')],
    });
    expect(coverageReport(buildRegister(i, { version: 1, digest: SHA })).complete).toBe(false);
  });

  test('the report counts records and gives the owner and gaps of each mode', () => {
    const two = {
      ...rec('LOC', 'ordinary'),
      test: { file: 'other.test.ts', title: 'other case', sha256: SHA },
    };
    const skipped = {
      ...rec('LOC', 'ordinary', 'default', 'default', 'skip'),
      test: { file: 'third.test.ts', title: 'skipped case', sha256: SHA },
    };
    const i = input({
      signatures: new Map([
        ['LOC', [{ ...base, review: { ...base.review!, owners: [['default', '4.5']] } }]],
      ]),
      evidence: [...BASE.map((k) => rec('LOC', k)), two, skipped],
    });
    const report = coverageReport(buildRegister(i, { version: 1, digest: SHA }));
    expect(report.signatures).toEqual({ reviewed: 1, modes: 1, completeModes: 0 });
    expect(report.modes).toMatchObject([
      { name: 'LOC', signature: 'default', mode: 'default', owner: '4.5', missing: [], gaps: 1 },
    ]);
    expect(report.evidence).toMatchObject({ records: 8, passing: 7, gaps: 1 });
  });
  test('signature and identifier checks also apply before the first case', () => {
    const inventory = [
      { ...row('ABS', 'First set'), definition: '18.17.7.1' },
      row('abs', 'Local'),
    ];
    const changed = { ...base, source: '18.17.7.278', maxArgs: 1.5 };
    const errors = registerProblems(
      input({ inventory, signatures: new Map([['ABS', [changed]]]) })
    ).join();
    expect(errors).toContain('duplicate identifier');
    expect(errors).toContain('argument counts');
    expect(errors).toContain('wrong source');
    for (const name of ['COUNTIF', 'SUMIFS', 'AVERAGEIF', 'MAXIFS'])
      expect(FUNCTION_REGISTER.entries.get(name)?.owner).toBe('4.2');
    for (const name of ['LET', 'LAMBDA', 'FILTER', 'MAP'])
      expect(FUNCTION_REGISTER.entries.get(name)?.owner).toBe('4.5');
  });
});

describe('the committed register', () => {
  test('the version, the digest and the 535 identifiers', () => {
    expect(REGISTER_VERSION).toBe(1);
    expect(INVENTORY_SHA256).toMatch(/^[0-9a-f]{64}$/);
    expect(INVENTORY.length).toBe(535);
    expect(FUNCTION_REGISTER.entries.size).toBe(535);
    expect(FUNCTION_REGISTER.entries.get('BETA.DIST')?.name).toBe('BETA.DIST');
    expect(FUNCTION_REGISTER.entries.get('.GETFIELDNAMES')?.name).toBe('.GetFieldNames');
  });

  test('no entry is verified; the first set is partial; inert entries are prohibited', () => {
    const r = coverageReport(FUNCTION_REGISTER);
    expect(r.byStatus).toEqual({
      planned: 256,
      partial: 253,
      verified: 0,
      'input-required': 21,
      prohibited: 5,
    });
    expect(r.verified).toEqual({ count: 0, of: 535 });
    expect(r.complete).toBe(false);
    expect(r.exceptions.length).toBe(530);
    for (const e of FUNCTION_REGISTER.list) {
      if (e.treatment === 'First set') {
        expect(e.status).toBe('partial');
        expect(e.unbound.some((x) => x.kind === 'ordinary')).toBe(true);
        expect(e.next).toBe(`review a signature from ${e.definition}`);
      }
      if (e.treatment === 'Inert') expect(e.status).toBe('prohibited');
      expect(e.status).not.toBe('verified');
    }
    expect(r.evidence).toMatchObject({ gaps: 0, unbound: r.evidence.passing });
    expect(r.separate).toEqual({ investigations: 17, helpers: 2, prohibited: 1 });
    expect(coverageText(r)).toContain('verified coverage: 0 of 535');
  });

  test('owners follow the treatment, then the family', () => {
    expect(FUNCTION_REGISTER.entries.get('VLOOKUP')?.owner).toBe('4.2');
    expect(FUNCTION_REGISTER.entries.get('ROUND')?.owner).toBe('4.3');
    expect(FUNCTION_REGISTER.entries.get('BETA.DIST')?.owner).toBe('4.4');
    expect(FUNCTION_REGISTER.entries.get('HYPERLINK')?.owner).toBe('4.6');
    expect(() => ownerOf(row('X', 'Local', 'Unknown family'))).toThrow('no owner');
    expect(ownerOf(row('X', 'Snapshot', 'Unknown family'))).toBe('4.6');
  });

  test('a generated line outside the vocabulary cannot load', () => {
    expect(inventoryRow('ABS|Math|18.17.7.1|First set|Inputs|Arguments|General').name).toBe('ABS');
    for (const bad of [
      'ABS|Math|18.17.7.1|First|Inputs|Arguments|General',
      'ABS|Math|18.17.7|First set|Inputs|Arguments|General',
      'ABS|Math|18.17.7.1|First set|Inputs|Arguments',
      '|Math|extension|Local|Inputs|Arguments|General',
    ])
      expect(() => inventoryRow(bad)).toThrow('bad inventory line');
  });
});

describe('status derivation', () => {
  const full = (name: string, kinds: CaseKind[], s = 'default', mode = 'default') =>
    kinds.map((k) => rec(name, k, s, mode));

  test('verified needs a reviewed signature and every required kind of every mode', () => {
    const signatures = new Map([['LOC', [sig('default', [], ['exact', 'approximate'])]]]);
    const exact = full('LOC', BASE, 'default', 'exact');
    expect(statusOf(input({ signatures, evidence: exact }), 'LOC')).toMatchObject({
      status: 'partial',
      next: 'default/approximate: add the ordinary case',
    });
    const both = [...exact, ...full('LOC', BASE, 'default', 'approximate')];
    expect(statusOf(input({ signatures, evidence: both }), 'LOC')).toMatchObject({
      status: 'verified',
      next: null,
    });
    // The same records with no reviewed signature are partial only.
    const unbound = BASE.map((k) => rec('LOC', k, null));
    expect(statusOf(input({ evidence: unbound }), 'LOC')).toMatchObject({
      status: 'partial',
      next: 'review a signature from independent evidence',
    });
    expect(statusOf(input({}), 'LOC').status).toBe('planned');
  });

  test('a failed or skipped case blocks verified and names itself', () => {
    const signatures = new Map([['LOC', [sig('default')]]]);
    for (const result of ['fail', 'skip'] as const) {
      const evidence = [
        ...full(
          'LOC',
          BASE.filter((k) => k !== 'save')
        ),
        rec('LOC', 'save', 'default', 'default', result),
      ];
      const e = statusOf(input({ signatures, evidence }), 'LOC');
      expect(e.status).toBe('partial');
      expect(e.next).toBe(`fix the ${result} case "LOC save default"`);
      // Every required kind passes, and one more record of the same kind fails or is skipped.
      const extra = {
        ...rec('LOC', 'ordinary', 'default', 'default', result),
        test: { file: 'synthetic.test.ts', title: 'LOC ordinary second', sha256: SHA },
      };
      const blocked = statusOf(
        input({ signatures, evidence: [...full('LOC', BASE), extra] }),
        'LOC'
      );
      expect(blocked.status).toBe('partial');
      expect(blocked.next).toBe(`fix the ${result} case "LOC ordinary second"`);
    }
  });

  test('each optional position needs an omitted and an empty case', () => {
    const signatures = new Map([['LOC', [sig('default', [2])]]]);
    const s = signatures.get('LOC')![0]!;
    expect(requiredKinds(row('LOC', 'Local'), s)).toEqual([
      ...BASE,
      'optional:2:omitted',
      'optional:2:empty',
    ]);
    expect(statusOf(input({ signatures, evidence: full('LOC', BASE) }), 'LOC').next).toBe(
      'default/default: add the optional:2:omitted case'
    );
    const all = full('LOC', [...BASE, 'optional:2:omitted', 'optional:2:empty']);
    expect(statusOf(input({ signatures, evidence: all }), 'LOC').status).toBe('verified');
  });

  test('a reviewed reason can replace a case that does not apply', () => {
    const signatures = new Map([['LOC', [sig('default')]]]);
    const evidence = full(
      'LOC',
      BASE.filter((k) => k !== 'array-or-reference')
    );
    const inapplicable = [
      {
        name: 'LOC',
        signature: 'default',
        mode: 'default',
        kind: 'array-or-reference' as const,
        reason: 'the only argument is a scalar',
      },
    ];
    expect(statusOf(input({ signatures, evidence }), 'LOC').status).toBe('partial');
    const e = statusOf(input({ signatures, evidence, inapplicable }), 'LOC');
    expect(e.status).toBe('verified');
    expect(e.modes[0]).toMatchObject({ inapplicable: ['array-or-reference'], missing: [] });
  });

  test('an input entry stays input-required until the refusal without input passes', () => {
    const signatures = new Map([['SNAP', [sig('default')]]]);
    expect(statusOf(input({ signatures, evidence: full('SNAP', BASE) }), 'SNAP').status).toBe(
      'input-required'
    );
    const all = full('SNAP', [...BASE, 'input-absent']);
    expect(statusOf(input({ signatures, evidence: all }), 'SNAP').status).toBe('verified');
  });

  test('an inert entry stays prohibited; its proof only clears the exception', () => {
    const signatures = new Map([['INERTX', [sig('default')]]]);
    expect(statusOf(input({}), 'INERTX')).toMatchObject({
      status: 'prohibited',
      next: 'execution is prohibited; add preserved and no-action cases',
    });
    expect(
      statusOf(input({ signatures, evidence: [rec('INERTX', 'preserved')] }), 'INERTX').next
    ).toBe('execution is prohibited; add no-action cases');
    const proof = [rec('INERTX', 'preserved'), rec('INERTX', 'no-action')];
    expect(statusOf(input({ signatures, evidence: proof }), 'INERTX')).toMatchObject({
      status: 'prohibited',
      next: null,
    });
    const unbound = [rec('INERTX', 'preserved', null), rec('INERTX', 'no-action', null)];
    const proven = statusOf(input({ evidence: unbound }), 'INERTX');
    expect(proven).toMatchObject({ status: 'prohibited', next: null });
    const report = coverageReport(
      buildRegister(input({ evidence: unbound }), { version: 1, digest: SHA })
    );
    expect(report.exceptions.map((x) => x.name)).toEqual(['LOC', 'SNAP']);
  });
});

describe('register problems', () => {
  const signatures = new Map([['LOC', [sig('default', [1])]]]);
  const problems = (over: Partial<RegisterInput>) =>
    registerProblems(input({ signatures, ...over }));

  test('a consistent input has none', () => {
    expect(
      problems({ evidence: [rec('LOC', 'ordinary'), rec('LOC', 'optional:1:empty')] })
    ).toEqual([]);
  });

  test('each record and signature must name what the register holds', () => {
    const cases: [Partial<RegisterInput>, string][] = [
      [{ evidence: [rec('NOPE', 'ordinary')] }, 'does not hold NOPE'],
      [{ evidence: [rec('LOC', 'ordinary', 'other')] }, 'unknown signature other'],
      [{ evidence: [rec('LOC', 'ordinary', 'default', 'fast')] }, 'unknown mode'],
      [{ evidence: [rec('LOC', 'optional:2:empty')] }, 'kind optional:2:empty'],
      [{ evidence: [rec('LOC', 'input-absent')] }, 'kind input-absent'],
      [{ evidence: [rec('LOC', 'ordinary'), rec('LOC', 'ordinary')] }, 'duplicate evidence'],
      [
        {
          evidence: [
            { ...rec('LOC', 'ordinary'), test: { file: 'a.ts', title: 't', sha256: 'x' } },
          ],
        },
        'digest',
      ],
      [
        { evidence: [{ ...rec('LOC', 'ordinary', null), mode: 'default' }] },
        'a mode without a signature',
      ],
      [{ evidence: [rec('INERTX', 'ordinary', null)] }, 'does not apply to Inert'],
      [{ signatures: new Map([['NOPE', [sig('default')]]]) }, 'signatures for NOPE'],
      [{ signatures: new Map([['LOC', [sig('a'), sig('a')]]]) }, 'duplicate signature a'],
      [{ signatures: new Map([['LOC', [{ ...sig('a'), minArgs: 4 }]]]) }, 'argument counts'],
      [{ signatures: new Map([['LOC', [{ ...sig('a'), modes: [] }]]]) }, 'modes'],
      [
        { signatures: new Map([['LOC', [{ ...sig('a', [3]), maxArgs: 3 }]]]) },
        'optional positions',
      ],
      [{ signatures: new Map([['LOC', [{ ...sig('a'), source: ' ' }]]]) }, 'no source'],
      [
        {
          inapplicable: [
            { name: 'LOC', signature: 'default', mode: 'default', kind: 'save', reason: 'short' },
          ],
        },
        'no reviewed reason',
      ],
      [
        {
          evidence: [rec('LOC', 'save')],
          inapplicable: [
            {
              name: 'LOC',
              signature: 'default',
              mode: 'default',
              kind: 'save',
              reason: 'the result is never saved',
            },
          ],
        },
        'a passing case exists',
      ],
      [
        {
          inapplicable: [
            {
              name: 'LOC',
              signature: 'nope',
              mode: 'default',
              kind: 'save',
              reason: 'a long enough reason',
            },
          ],
        },
        'unknown',
      ],
    ];
    for (const [over, text] of cases) expect(problems(over).join('; ')).toContain(text);
    expect(() => buildRegister(input({ evidence: [rec('NOPE', 'ordinary')] }))).toThrow(
      'does not hold NOPE'
    );
  });
});
