// The store evidence (change `workbook-action-performance`, tasks 1.2, 1.3, 2.2, 2.3, 4.3 and 4.4):
// every consumer at the covered functions, of the store, the layout, the automation host and the
// server runtime, has a verified check with its calls and a fault control,
// and the verifier refuses a missing record, an unverified outcome, a missing call, a check
// without a fault control, and a site that no check covers. The input digest covers the
// executed calls: an input that keeps the outcome still changes the digest.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { buildInventory } from '../action-inventory/inventory.ts';
import { workingTree } from '../action-inventory/source-tree.ts';
import type { ConsumerSite } from '../action-inventory/types.ts';
import { arrayFormulaIn, withPart } from '../../../packages/core/src/store/store/cells.ts';
import { structureBlocker } from '../../../packages/core/src/store/structure/structure.ts';
import { touchedPartViolation } from '../../../packages/core/src/store/store/part-checks.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import type { PackagePart, XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import {
  STORE_CASES,
  STORE_CHECK_IDS,
  STORE_CONSUMERS,
  storeChecks,
  verifyStoreChecks,
  type StoreCase,
  type StoreCheck,
} from './store-checks.ts';
import { GEOMETRY_WINDOW, geometryCases, type GeometryWindow } from './geometry-checks.ts';
import type { Call } from './kit.ts';
import { buildXlsx } from '../../fixtures/builder.ts';
import { readXlsx } from '../../../packages/core/src/store/package/package.ts';

const ROOT = join(import.meta.dir, '../../..');
const IDS = Object.keys(STORE_CONSUMERS);
/** The `path#symbol` of each covered site. */
const SITES = new Set(IDS.map((id) => id.slice('consumer:'.length).split(':')[0]!));

let records: StoreCheck[];
let consumers: readonly ConsumerSite[];

beforeAll(() => {
  records = storeChecks();
  consumers = buildInventory(workingTree(ROOT)).consumers;
});

describe('store evidence', () => {
  test('every covered consumer site has a verified check, its calls and a fault control', () => {
    expect(verifyStoreChecks(records)).toEqual([]);
    for (const id of IDS) expect(records.some((r) => r.id === id)).toBe(true);
  });

  test('the covered IDs are exactly the consumers at the covered sites, of every owner', () => {
    const current = consumers
      .filter((c) => SITES.has(c.site))
      .map((c) => c.id)
      .sort();
    expect([...IDS].sort()).toEqual(current);
    for (const c of consumers.filter((x) => IDS.includes(x.id))) {
      expect(c.adapters).toEqual(['core']);
      expect(c.states).toEqual(['active']);
    }
  });

  test('the records are the same on each run, and every check is in the allowlist', () => {
    expect(storeChecks()).toEqual(records);
    expect(new Set(records.map((r) => r.check))).toEqual(new Set(STORE_CHECK_IDS));
    for (const r of records) expect(r.inputDigest).toMatch(/^[0-9a-f]{64}$/);
  });
});

describe('the verifier refuses', () => {
  const id = IDS[0]!;
  const first = () => records.find((r) => r.id === id)!;

  test('a site without a record', () => {
    const problems = verifyStoreChecks(records.filter((r) => r.id !== id));
    expect(problems).toContain(`${id}: no record`);
  });

  test('an outcome that is not the expected one', () => {
    const bad = records.map((r) => (r === first() ? { ...r, actual: 'error' } : r));
    expect(verifyStoreChecks(bad)).toContain(`${id} ${first().check}: outcome is not verified`);
  });

  test('a record without a required call', () => {
    const name = STORE_CONSUMERS[id]![0]!;
    const calls = { ...first().calls };
    delete calls[name];
    const bad = records.map((r) => (r === first() ? { ...r, calls } : r));
    expect(verifyStoreChecks(bad)).toContain(`${id} ${first().check}: no call of ${name}`);
  });

  test('a site with one outcome only', () => {
    const bad = records.filter((r) => r.id !== id || r === first());
    expect(verifyStoreChecks(bad)).toContain(`${id}: no fault control with another outcome`);
  });

  test('a changed site that no check covers', () => {
    const other =
      'consumer:packages/core/src/store/store/calc.ts#workbookHasFormula:store.styleLists:1';
    expect(verifyStoreChecks(records, [...IDS, other])).toContain(
      `${other}: no check covers the site`
    );
  });

  test('a check outside the allowlist, a duplicate and a bad digest', () => {
    const extra = { ...first(), check: 'store.unknown', inputDigest: 'x' };
    const problems = verifyStoreChecks([...records, extra, first()]);
    expect(problems).toContain(`${id} store.unknown: check is not in the allowlist`);
    expect(problems).toContain(`${id} store.unknown: input digest is not SHA-256`);
    expect(problems).toContain(`${id} ${first().check}: duplicate record`);
  });
});

describe('the input digest covers the executed calls', () => {
  const caseOf = (check: string) => STORE_CASES.find((k) => k.check === check)!;
  const original = (check: string) => records.find((r) => r.check === check)!;
  /** The first record of a check whose run is replaced. */
  const mutated = (check: string, run: StoreCase['run']) =>
    storeChecks([{ ...caseOf(check), run }])[0]!;
  const sheetOf = (pkg: XlsxPackage) => {
    const part = pkg.parts.get(workbookIndex(pkg)!.sheets[0]!.partName!)!;
    if (part.kind !== 'xml') throw new Error('the first sheet is not XML');
    return part;
  };

  /** The mutation keeps the verified outcome and changes the digest. */
  function expectSameOutcome(check: string, run: StoreCase['run']): void {
    const before = original(check);
    const after = mutated(check, run);
    expect(after.actual).toBe(after.expected);
    expect(after.expected).toBe(before.expected);
    expect(after.inputDigest).not.toBe(before.inputDigest);
  }

  test('other bounds outside every range', () => {
    expectSameOutcome('store.cells.array-formula-in.outside', ([pkg], call) =>
      call('arrayFormulaIn', arrayFormulaIn)(sheetOf(pkg!).xml, 0, 0, 0, 0)
    );
  });

  test('other bounds inside the same range', () => {
    expectSameOutcome('store.cells.array-formula-in.meets', ([pkg], call) => {
      const inRange = call('arrayFormulaIn', arrayFormulaIn);
      return [inRange(sheetOf(pkg!).xml, 0, 5, 0, 5), inRange(sheetOf(pkg!).xml, 3, 2, 3, 2)];
    });
  });

  test('another sheet name with the same result', () => {
    expectSameOutcome('store.structure.rows-in-order', ([pkg], call) =>
      call('structureBlocker', structureBlocker)(pkg!, 'T')
    );
  });

  test('a package composed of other parts with the same result', () => {
    expectSameOutcome('store.part-checks.sheet-row', ([before, edited], call) => {
      const name = sheetOf(before!).partName;
      const styles = workbookIndex(edited!)!.stylesPart!;
      const after = withPart(withPart(before!, sheetOf(edited!)), edited!.parts.get(styles)!);
      return call('touchedPartViolation', touchedPartViolation)(before!, after, [name]);
    });
  });

  test('another window of a geometry layout with the same result, or another profile', () => {
    const before = storeChecks(geometryCases());
    // A larger window, scrolled: the first rows keep their sizes, and the digest changes.
    const view = { width: 800, height: 400, scrollX: 120, scrollY: 160 };
    const moved = storeChecks(geometryCases({ ...GEOMETRY_WINDOW, view }));
    expect(moved.length).toBe(before.length);
    for (const [i, r] of moved.entries()) {
      expect({ check: r.check, actual: r.actual }).toEqual({
        check: before[i]!.check,
        actual: before[i]!.actual,
      });
      expect(r.actual).toBe(r.expected);
      expect(r.inputDigest).not.toBe(before[i]!.inputDigest);
    }
    // Another profile is another input: the digest changes, and the sizes snap to its pixels,
    // so the records are not verified.
    const profile = { ...GEOMETRY_WINDOW.profile, pixelsPerInch: 144 };
    for (const [i, r] of storeChecks(geometryCases({ ...GEOMETRY_WINDOW, profile })).entries()) {
      expect(r.inputDigest).not.toBe(before[i]!.inputDigest);
      expect(r.actual).not.toBe(r.expected);
    }
    // Another measurer identity is refused, so no record can claim the fixed one.
    const other = { ...GEOMETRY_WINDOW, measurer: 'other' } as unknown as GeometryWindow;
    for (const r of storeChecks(geometryCases(other))) expect(r.actual).toBe('error');
  });

  test('each layout call of a geometry check passes its window as arguments', () => {
    const view = { width: 640, height: 320, scrollX: 40, scrollY: 80 };
    const w: GeometryWindow = { ...GEOMETRY_WINDOW, view };
    for (const k of geometryCases(w)) {
      const read = readXlsx(buildXlsx(k.books[0]!));
      if (!read.ok) throw new Error('the check workbook did not read');
      const layouts: unknown[][] = [];
      const call: Call = (name, fn) => {
        return (...args) => {
          if (name.startsWith('layout')) layouts.push(args.slice(-4));
          return fn(...args);
        };
      };
      k.run([read.pkg], call);
      // The cold check lays out once; each edit check lays out before and after its edit.
      expect(layouts.length).toBe(k.check === 'layout.geometry.cold' ? 1 : 2);
      for (const args of layouts) expect(args).toEqual([w.sheet, view, w.profile, w.measurer]);
    }
  });

  test('an argument without a known origin fails the check', () => {
    const r = mutated('store.part-checks.sheet-row', ([before, edited], call) => {
      const part = sheetOf(edited!);
      const copy: PackagePart = { ...part };
      return call('touchedPartViolation', touchedPartViolation)(before!, withPart(before!, copy), [
        part.partName,
      ]);
    });
    expect(r.actual).toBe('error');
    expect(verifyStoreChecks([r], [r.id])).toContain(`${r.id} ${r.check}: outcome is not verified`);
  });
});
