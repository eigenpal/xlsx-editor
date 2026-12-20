// The drawing checks: every covered site has a verified positive case and a fault control in
// each required state, the sites are in the inventory with their kind, adapters and states,
// `runChecks` binds each record to the current fingerprint, and the verifier refuses missing or
// wrong observations. The fault doubles below are harness-only: each wraps a production function
// with a behavioral fault, and the fixed expectation of the case fails.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  buildInventory,
  subjectsOf,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import type {
  PackagePart,
  XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { applySheetOp } from '../../../../packages/core/src/store/structure/sheet-ops.ts';
import { structureBlocker } from '../../../../packages/core/src/store/structure/structure.ts';
import { DrawingPreviewCache } from '../../../../packages/core/src/store/drawing-preview/preview-cache.ts';
import type { SheetOp } from '../../../../packages/core/src/store/structure/sheet-ops.ts';
import {
  CHART_PART,
  CHECK_IDS,
  DISPOSE,
  MOVE,
  SITES,
  SOURCE_CASES,
  STRUCTURE,
  type OwnerCase,
} from './cases.ts';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { runChecks } from './index.ts';

const ROOT = join(import.meta.dir, '../../../..');
const IDS = Object.keys(SITES);

let head: Inventory;
let records: CheckRecord[];

beforeAll(() => {
  head = buildInventory(workingTree(ROOT));
  records = runCases(SOURCE_CASES);
});

const caseOf = (check: string) => SOURCE_CASES.find((k) => k.check === check)!;
/** The first record of `check` with its run replaced. */
const mutated = (check: string, run: OwnerCase['run']) => runCases([{ ...caseOf(check), run }])[0]!;

describe('drawing checks', () => {
  test('every site has a verified check, its calls and a fault control in each state', () => {
    expect(verifyChecks(records)).toEqual([]);
    for (const id of IDS) expect(records.some((r) => r.id === id)).toBe(true);
    const states = new Set(records.filter((r) => r.id === DISPOSE).map((r) => r.state));
    expect([...states].sort()).toEqual(['active', 'disposed']);
  });

  test('the revision cases reach the verdict memo of the structure check', () => {
    const calls = (check: string) => records.find((r) => r.check === check)!.calls;
    expect(calls('drawings.structure.revision-reuses-verdicts')).toMatchObject({
      structureBlocker: 2,
      structureSheetReuses: 2,
      structureLinkedRecords: 1,
      structureLinkedLookups: 4,
    });
    expect(calls('drawings.structure.revision-rechecks-linked-part')).toMatchObject({
      structureBlocker: 2,
      structureSheetReuses: 1,
      structureSheetVisits: 3,
      structureLinkedRecords: 2,
      structureLinkedLookups: 3,
    });
  });

  test('the sites are in the inventory with their kind, adapters and states', () => {
    const subjects = subjectsOf(head);
    for (const id of IDS) {
      const s = subjects.get(id)!;
      expect(s.kind).toBe(SITES[id]!.kind);
      expect([...s.adapters]).toEqual([...SITES[id]!.adapters]);
      expect([...s.states]).toEqual([...SITES[id]!.states]);
    }
    // The preview cache folder has one site: the release of its cache.
    const preview = [...subjects.values()]
      .filter((s) => s.owner.startsWith('packages/core/src/store/drawing-preview/'))
      .map((s) => s.id);
    expect(preview).toEqual([DISPOSE]);
  });

  test('the records are the same on each run, and every check is in the allowlist', () => {
    expect(runCases(SOURCE_CASES)).toEqual(records);
    expect(new Set(records.map((r) => r.check))).toEqual(new Set(CHECK_IDS));
    for (const k of CHECK_IDS) expect(k.startsWith('drawings.')).toBe(true);
  });
});

describe('runChecks', () => {
  test('binds every record to the current fingerprint, with digest outcome codes', async () => {
    const out = await runChecks(head, false);
    expect(out.errors).toEqual([]);
    expect(out.records).toHaveLength(records.length);
    const subjects = subjectsOf(head);
    for (const r of out.records) {
      const s = subjects.get(r.subject.id)!;
      expect(r.subject.kind).toBe(s.kind);
      expect(r.fingerprint).toBe(s.fingerprint);
      expect(r.adapter).toBe('core');
      expect(r.actual).toBe(r.expected);
      expect(r.expected).toMatch(/^v-[0-9a-f]{40}$/);
    }
    expect((await runChecks(head, true)).records).toEqual(out.records);
  });

  test('a site that the inventory does not list is an error that names no path', async () => {
    const drop = { ...head, routes: head.routes.filter((r) => r.id !== DISPOSE) };
    const out = await runChecks(drop, false);
    expect(out.errors).toEqual([
      'drawings.site.preview-dispose: the inventory does not list the site',
    ]);
    expect(out.records.some((r) => r.subject.id === DISPOSE)).toBe(false);
  });

  test('a site with fewer states is an error', async () => {
    const other = {
      ...head,
      routes: head.routes.map((r) =>
        r.id === DISPOSE ? { ...r, states: ['active'] as const } : r
      ),
    };
    expect((await runChecks(other, false)).errors).toEqual([
      'drawings.site.preview-dispose: the inventory lists another kind, adapters or states',
    ]);
  });
});

describe('a behavioral fault fails its case', () => {
  test('a move that does not read the chart parts', () => {
    const blind = (pkg: XlsxPackage, op: SheetOp) => {
      const parts = new Map(pkg.parts);
      parts.delete(CHART_PART);
      return applySheetOp({ parts }, op);
    };
    const r = mutated('drawings.sheet-ops.move-chart-span', ([pkg], call) => {
      const out = call('applySheetOp', blind)(pkg!, { op: 'moveSheet', sheet: 'C', index: 1 });
      return out.ok ? { ok: true } : { ok: false, code: out.rejection.code };
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [MOVE])).toContain(
      'drawings.site.move-sheet drawings.sheet-ops.move-chart-span: outcome is not verified'
    );
  });

  test('a structure check that does not follow the links of a drawing', () => {
    const shallow = (pkg: XlsxPackage, sheet: string) => {
      const parts = new Map(pkg.parts);
      parts.delete('/xl/drawings/_rels/drawing2.xml.rels');
      return structureBlocker({ parts }, sheet);
    };
    const r = mutated('drawings.structure.linked-part-names-sheet', ([pkg], call) => {
      const b = call('structureBlocker', shallow)(pkg!, 'S');
      return b ? { code: b.code, kind: b.about?.kind ?? null, name: b.about?.name ?? null } : null;
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [STRUCTURE])).toContain(
      'drawings.site.structure-blocker drawings.structure.linked-part-names-sheet: outcome is not verified'
    );
  });

  test('a structure check that answers a revision from the earlier one', () => {
    const r = mutated('drawings.structure.revision-rechecks-linked-part', ([pkg], call) => {
      // The fault: the revision is never read, as a verdict reused past a changed linked part.
      const stale = (_revision: XlsxPackage, sheet: string) => structureBlocker(pkg!, sheet);
      const check = call('structureBlocker', stale);
      return [check(pkg!, 'S'), check(pkg!, 'S')].map((b) => (b ? b.code : null));
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [STRUCTURE])).toContain(
      'drawings.site.structure-blocker drawings.structure.revision-rechecks-linked-part: outcome is not verified'
    );
  });

  test('a revision that does not keep the linked parts by identity', () => {
    const r = mutated('drawings.structure.revision-reuses-verdicts', ([pkg, other], call) => {
      // The fault: the revision copies every part, so no record or verdict can be reused.
      const parts = new Map([...pkg!.parts].map(([n, part]) => [n, { ...part }] as const));
      parts.set('/xl/styles.xml', other!.parts.get('/xl/styles.xml')!);
      const revision: XlsxPackage = { parts };
      const check = call('structureBlocker', structureBlocker);
      return [check(pkg!, 'S'), check(revision, 'S')].map((b) => (b ? b.code : null));
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [STRUCTURE])).toContain(
      'drawings.site.structure-blocker drawings.structure.revision-reuses-verdicts: outcome is not verified'
    );
  });

  test('a structure check that skips a linked part that is not text', () => {
    const lenient = (pkg: XlsxPackage, sheet: string) => {
      // The fault: a part that the scan cannot read counts as text with no name in it.
      const parts = new Map(pkg.parts);
      const item = parts.get('/xl/custom/item1.xml')!;
      const bytes = new TextEncoder().encode('<d/>');
      parts.set(item.partName, { kind: 'binary', partName: item.partName, bytes });
      return structureBlocker({ parts }, sheet);
    };
    const r = mutated('drawings.structure.linked-part-unchecked', ([pkg], call) => {
      const b = call('structureBlocker', lenient)(pkg!, 'S');
      return b ? { code: b.code, kind: b.about?.kind ?? null, name: b.about?.name ?? null } : null;
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [STRUCTURE])).toContain(
      'drawings.site.structure-blocker drawings.structure.linked-part-unchecked: outcome is not verified'
    );
  });

  test('a dispose that keeps the entries', () => {
    const r = mutated('drawings.preview-cache.dispose-releases-entries', ([pkg], call) => {
      const cache = call('DrawingPreviewCache', () => new DrawingPreviewCache())();
      const part = pkg!.parts.get(CHART_PART)!;
      const read = (p: PackagePart) => {
        const x = cache.xml(p);
        return 'root' in x ? x.root.local : x.reason;
      };
      const first = read(part);
      const before = { size: cache.size(), retained: cache.retainedBytes() };
      // The fault: the owner's dispose does nothing.
      call('dispose', () => undefined)();
      const after = { size: cache.size(), retained: cache.retainedBytes() };
      return { first, before, after, again: read(part), size: cache.size() };
    });
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks([r], [DISPOSE])).toContain(
      'drawings.site.preview-dispose drawings.preview-cache.dispose-releases-entries: outcome is not verified'
    );
  });
});

describe('the input digest covers the executed calls', () => {
  test('another sheet name with the same outcome changes the digest', () => {
    const before = records.find((r) => r.check === 'drawings.sheet-ops.add-no-workbook')!;
    const after = mutated('drawings.sheet-ops.add-no-workbook', ([pkg], call) => {
      const parts = new Map(pkg!.parts);
      parts.delete('/xl/workbook.xml');
      const out = call('applySheetOp', applySheetOp)(
        { parts },
        { op: 'addSheet', name: 'M', index: 1 }
      );
      return out.ok ? null : { ok: false, code: out.rejection.code, kind: null };
    });
    expect(after.actual).toBe(after.expected);
    expect(after.inputDigest).not.toBe(before.inputDigest);
  });
});

describe('the verifier refuses', () => {
  const first = () => records.find((r) => r.id === DISPOSE && r.state === 'disposed')!;

  test('a state without a record', () => {
    const bad = records.filter((r) => r.id !== DISPOSE || r.state !== 'disposed');
    const problems = verifyChecks(bad);
    expect(problems).toContain('drawings.site.preview-dispose: no record in state disposed');
    expect(problems).toContain('drawings.site.preview-dispose: no fault control in state disposed');
  });

  test('a record without a required call', () => {
    const calls = { ...first().calls };
    delete calls.dispose;
    const bad = records.map((r) => (r === first() ? { ...r, calls } : r));
    expect(verifyChecks(bad)).toContain(
      `drawings.site.preview-dispose ${first().check}: no call of dispose`
    );
  });

  test('an outcome that is not the expected one', () => {
    const bad = records.map((r) => (r === first() ? { ...r, actual: 'error' } : r));
    expect(verifyChecks(bad)).toContain(
      `drawings.site.preview-dispose ${first().check}: outcome is not verified`
    );
  });

  test('a check outside the allowlist, a duplicate and a bad digest, with no path', () => {
    const extra = { ...first(), check: 'drawings.unknown', inputDigest: 'x' };
    const problems = verifyChecks([...records, extra, first()]);
    expect(problems).toContain('drawings.site.preview-dispose: check is not in the allowlist');
    expect(problems).toContain(
      'drawings.site.preview-dispose drawings.unknown: input digest is not SHA-256'
    );
    expect(problems).toContain(`drawings.site.preview-dispose ${first().check}: duplicate record`);
    for (const p of problems) expect(p).not.toContain('packages/');
  });
});
