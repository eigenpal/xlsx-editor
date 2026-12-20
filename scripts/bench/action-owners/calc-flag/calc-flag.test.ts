// Tests of the stale calculation flag checks (`index.ts`): the listed site against the inventory
// of the working tree, the cases on the real site, the record binding, and the fault controls.
// Each fault replaces the site in this test only, so a check that cannot tell a broken edit from
// a correct one fails here. No source file changes.

import { describe, expect, test } from 'bun:test';
import {
  buildInventory,
  subjectsOf,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import {
  mainWorkbookPart,
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { child } from '../../../../packages/core/src/store/package/query.ts';
import type { Element } from '../../../../packages/core/src/store/package/tree.ts';
import {
  withFullCalcOnLoad,
  withFullCalcOnLoadPart,
} from '../../../../packages/core/src/store/store/calc.ts';
import { CASES, SITE, observe, outcomeOf, type Flag, type FlagCase } from './cases.ts';
import { runCases, runChecks, verifyRuns } from './index.ts';

const ROOT = new URL('../../../../', import.meta.url).pathname;
let inventory: Inventory | undefined;
const head = (): Inventory =>
  (inventory ??= buildInventory(workingTree(ROOT), { cache: new Map() }));

const byCheck = (check: string): FlagCase => CASES.find((k) => k.check === check)!;

/** The outcome of each case with `flag` in place of the site, by check ID. */
const outcomes = (flag?: Flag) =>
  Object.fromEntries(runCases(CASES, flag).map((r) => [r.k.check, r.actual]));

/** The package with the workbook part root `root`. */
function withRoot(pkg: XlsxPackage, root: Element): XlsxPackage {
  const part = xmlPartOf(pkg, mainWorkbookPart(pkg))!;
  const parts = new Map(pkg.parts);
  parts.set(part.partName, { kind: 'xml', partName: part.partName, xml: { ...part, root } });
  return { parts };
}

describe('the site', () => {
  test('the inventory lists it as a core consumer in the active state', () => {
    const s = subjectsOf(head()).get(SITE);
    expect(s?.kind).toBe('consumer');
    expect(s?.adapters).toEqual(['core']);
    expect(s?.states).toEqual(['active']);
  }, 60_000);

  test('every case observes its expected outcome on the real site', () => {
    const runs = runCases();
    expect(runs.map((r) => [r.k.check, r.actual])).toEqual(CASES.map((k) => [k.check, k.expected]));
    expect(verifyRuns(runs)).toEqual([]);
    // Cold and warm, each outcome, and a positive case and a control.
    expect(new Set(CASES.map((k) => k.warm))).toEqual(new Set([true, false]));
    expect(new Set(CASES.map((k) => k.expected)).size).toBe(5);
    for (const k of CASES) expect(k.check).toMatch(/^calc-flag\.(cold|warm)\.[a-z0-9-]+$/);
    expect(new Set(CASES.map((k) => k.check)).size).toBe(CASES.length);
  });

  test('the part helper counts fewer slots for a set flag than for an edit', () => {
    const slots = (check: string) => observe(byCheck(check))?.['slots'];
    expect(slots('calc-flag.warm.existing-one')).toBe(6);
    expect(slots('calc-flag.cold.flag-absent')).toBe(15);
    expect(slots('calc-flag.cold.flag-false')).toBe(18);
    // A pinned count of another workbook shape fails.
    const absent = byCheck('calc-flag.cold.flag-absent');
    const kept = { ...absent, want: { ...absent.want, slots: 6 } };
    expect(outcomeOf(kept, observe(kept))).toBe('mismatch.slots');
  });
});

describe('the record binding', () => {
  test('runChecks gives one verified record per case, bound to the head fingerprint', async () => {
    const { records, errors } = await runChecks(head(), false);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(CASES.length);
    const fingerprint = subjectsOf(head()).get(SITE)!.fingerprint;
    for (const r of records) {
      expect(r.subject.id).toBe(SITE);
      expect(r.fingerprint).toBe(fingerprint);
      expect(r.actual).toBe(r.expected);
      expect(r.inputDigest).toMatch(/^[0-9a-f]{64}$/);
    }
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    // No path or other dynamic text in a record.
    expect(JSON.stringify(records)).not.toContain(ROOT);
  }, 60_000);

  test('a site that is missing or changed its states gives an error and no record', async () => {
    const inv = head();
    const without = { ...inv, consumers: inv.consumers.filter((c) => c.id !== SITE) };
    expect(await runChecks(without, false)).toEqual({
      records: [],
      errors: ['calc-flag: the inventory does not list the site'],
    });
    const changed = {
      ...inv,
      consumers: inv.consumers.map((c) =>
        c.id === SITE ? { ...c, states: ['active', 'disposed'] as const } : c
      ),
    } as Inventory;
    expect((await runChecks(changed, false)).errors).toEqual([
      'calc-flag: the inventory lists another kind, adapters or states',
    ]);
  }, 60_000);

  test('a failed case becomes a failing record and an error', async () => {
    const runs = runCases(CASES, () => undefined);
    const { records, errors } = await runChecks(head(), false, runs);
    expect(records).toHaveLength(CASES.length);
    expect(records.filter((r) => r.actual !== r.expected)).toHaveLength(5);
    expect(errors).toContain('calc-flag: calc-flag.cold.flag-absent mismatch.changed');
  }, 60_000);
});

describe('fault controls', () => {
  test('a site that never edits fails every positive case, and the controls alone fail', () => {
    const got = outcomes(() => undefined);
    for (const k of CASES)
      expect(got[k.check]).toBe(k.role === 'positive' ? 'mismatch.changed' : k.expected);
    const controls = runCases(
      CASES.filter((k) => k.role === 'control'),
      () => undefined
    );
    expect(verifyRuns(controls)).toContain('calc-flag: no positive case and control');
  });

  test('a new calcPr at the end of the workbook fails the position check', () => {
    const appended: Flag = (pkg) => {
      const next = withFullCalcOnLoad(pkg);
      if (!next) return undefined;
      const root = xmlPartOf(next, mainWorkbookPart(next))!.root;
      const calcPr = child(root, 'x:calcPr')!;
      const others = root.children.filter((n) => n !== calcPr);
      return withRoot(next, { ...root, children: [...others, calcPr] });
    };
    const got = outcomes(appended);
    expect(got['calc-flag.cold.position-before-ole-size']).toBe('mismatch.order');
    // With nothing after `x:calcPr`, the end is its schema position.
    expect(got['calc-flag.warm.position-last']).toBe('calc-pr-added');
  });

  test('a copy of a workbook whose flag holds fails the existing flag checks', () => {
    const always: Flag = (pkg) =>
      withFullCalcOnLoad(pkg) ??
      (xmlPartOf(pkg, mainWorkbookPart(pkg)) ? { parts: new Map(pkg.parts) } : undefined);
    const got = outcomes(always);
    expect(got['calc-flag.warm.existing-one']).toBe('mismatch.changed');
    expect(got['calc-flag.cold.existing-true']).toBe('mismatch.changed');
    expect(got['calc-flag.cold.missing-part']).toBe('refused');
  });

  test('a second flag attribute fails the attribute check', () => {
    const added: Flag = (pkg) => {
      const part = xmlPartOf(pkg, mainWorkbookPart(pkg));
      const calcPr = part && child(part.root, 'x:calcPr');
      if (!part || !calcPr || calcPr.attrs.every((a) => a.local !== 'fullCalcOnLoad'))
        return withFullCalcOnLoad(pkg);
      const flagged = {
        ...calcPr,
        attrs: [...calcPr.attrs, { ns: '', local: 'fullCalcOnLoad', value: '1' }],
      };
      const children = part.root.children.map((n) => (n === calcPr ? flagged : n));
      return withRoot(pkg, { ...part.root, children });
    };
    const got = outcomes(added);
    // The index reads the first `@fullCalcOnLoad`, which still says `0`.
    expect(got['calc-flag.cold.flag-false']).toBe('mismatch.after');
    // The flag `1` already holds: the fault adds a duplicate, which the copy shows.
    expect(got['calc-flag.warm.existing-one']).toBe('mismatch.changed');
  });

  test('a flag that drops the other attributes of calcPr fails the attribute check', () => {
    const dropped: Flag = (pkg) => {
      const next = withFullCalcOnLoad(pkg);
      if (!next) return undefined;
      const root = xmlPartOf(next, mainWorkbookPart(next))!.root;
      const calcPr = child(root, 'x:calcPr')!;
      const only = { ...calcPr, attrs: calcPr.attrs.filter((a) => a.local === 'fullCalcOnLoad') };
      return withRoot(next, {
        ...root,
        children: root.children.map((n) => (n === calcPr ? only : n)),
      });
    };
    const got = outcomes(dropped);
    expect(got['calc-flag.cold.flag-absent']).toBe('mismatch.calcpr');
    expect(got['calc-flag.cold.flag-false']).toBe('mismatch.calcpr');
    // A new `x:calcPr` holds only the flag.
    expect(got['calc-flag.cold.position-before-ole-size']).toBe('calc-pr-added');
  });

  test('an edit of the old part in place fails cold on the old index and warm on the copy', () => {
    const inPlace: Flag = (pkg) => {
      const part = xmlPartOf(pkg, mainWorkbookPart(pkg));
      const next = part && withFullCalcOnLoadPart(part);
      if (!part || !next) return undefined;
      // The fault: the old part takes the new root, and no part is copied.
      Object.assign(part, { root: next.root });
      return { parts: new Map(pkg.parts) };
    };
    const got = outcomes(inPlace);
    expect(got['calc-flag.cold.flag-absent']).toBe('mismatch.old');
    expect(got['calc-flag.warm.flag-absent']).toBe('mismatch.copied');
    expect(got['calc-flag.warm.position-last']).toBe('mismatch.copied');
  });

  test('a site that throws without a workbook part is incomplete', () => {
    const throws: Flag = (pkg) => {
      if (!xmlPartOf(pkg, mainWorkbookPart(pkg))) throw new Error('fault');
      return withFullCalcOnLoad(pkg);
    };
    const got = outcomes(throws);
    expect(got['calc-flag.cold.missing-part']).toBe('incomplete');
    expect(got['calc-flag.warm.unread-part']).toBe('incomplete');
    expect(got['calc-flag.cold.flag-absent']).toBe('flag-added');
  });
});
