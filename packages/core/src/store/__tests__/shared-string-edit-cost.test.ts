// The cost of a text edit in the shared string table (change `workbook-action-performance`,
// task 2.2): an append reads no existing item, copies no text index, and makes one copy of the
// child list of `x:sst` (`CT_Sst`, ECMA-376 Part 1, 18.4.9). The storage is the same as before
// the change: each sequence below compares every append with the append of the revision before
// it, kept here as the reference, on the same input revision.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { children, child, attr, textOf } from '../package/query.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { saveXlsx } from '../package-write/save.ts';
import { sharedStringItems, workbookIndex } from '../workbook/workbook-index.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { encodeXstring } from '../workbook/xstring.ts';
import { sharedStringListTestRecorder } from '../workbook/shared-string-list.ts';
import { workProbeTestRecorder, type WorkCounts } from '../work-probe.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { CellInput, WorkbookOp } from '../store/ops.ts';
import { IdSource, smlElement, textNode } from '../store/tree-edit.ts';
import { NS } from '../package/namespaces.ts';
import {
  plainText,
  sharedStringIndices,
  sharedStringTextIndexForTest,
} from '../store/shared-strings.ts';
import {
  TextIndexRevision,
  textIndexSizeForTest,
  textIndexTestRecorder,
} from '../store/shared-string-text-index.ts';

const probe = workProbeTestRecorder();
const lists = sharedStringListTestRecorder();
const index = textIndexTestRecorder();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function sstOf(pkg: XlsxPackage): XmlPart {
  return xmlPartOf(pkg, workbookIndex(pkg)!.sharedStringsPart)!;
}

const append = (pkg: XlsxPackage, texts: readonly string[]) => {
  const r = sharedStringIndices(pkg, workbookIndex(pkg)!, texts);
  if ('code' in r) throw new Error(r.detail);
  return r;
};

/**
 * The append of the revision before this change, without its counters: a fresh scan of the
 * items for each call, and a fresh search for `x:extLst`. The reference for each comparison.
 */
function referenceAppend(
  part: XmlPart,
  texts: readonly string[]
): { part: XmlPart; indices: Map<string, number> } {
  const map = new Map<string, number>();
  let i = 0;
  for (const item of part.root.children) {
    if (item.type !== 'element' || item.kind !== 'stringItem') continue;
    const plain = plainText(item);
    if (plain !== undefined && !map.has(plain)) map.set(plain, i);
    i += 1;
  }
  const indices = new Map<string, number>();
  const ids = new IdSource(part);
  const added: Element[] = [];
  let count = i;
  for (const text of texts) {
    if (indices.has(text)) continue;
    const encoded = encodeXstring(text);
    const hit = map.get(encoded);
    if (hit !== undefined) {
      indices.set(text, hit);
      continue;
    }
    const preserve = encoded !== encoded.trim();
    const t = smlElement(
      ids,
      't',
      'stringItem',
      preserve ? [{ ns: NS.xml, local: 'space', prefix: 'xml', value: 'preserve' }] : [],
      [textNode(ids, encoded)]
    );
    added.push(smlElement(ids, 'si', 'sst', [], [t]));
    map.set(encoded, count);
    indices.set(text, count);
    count += 1;
  }
  if (added.length === 0) return { part, indices };
  const kids = part.root.children;
  const extAt = kids.findIndex((n) => n.type === 'element' && n.local === 'extLst');
  const at = extAt < 0 ? kids.length : extAt;
  const root: Element = {
    ...part.root,
    children: [...kids.slice(0, at), ...added, ...kids.slice(at)],
  };
  return { part: { partName: part.partName, root, nextId: ids.next }, indices };
}

/** A deterministic generator (mulberry32), so each failure names its seed. */
function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// Plain text, a duplicate, the text of a rich and of a phonetic item, white space that needs
// `xml:space`, an escape sequence that the encoding must escape again, and a control character.
const POOL = ['alpha', 'beta', 'rich', 'phon', ' pad ', '_x0041_', 'ctl\u0001', 'a&b<c>', ''];
const RAW_ITEMS = [
  '<si><r><t>rich</t></r></si>',
  '<si><t>phon</t><rPh sb="0" eb="1"><t>x</t></rPh></si>',
];
const EXT = '<extLst><ext uri="urn:test"/></extLst>';

/** A table with duplicates, a rich item, a phonetic item, and, for odd seeds, `x:extLst`. */
function seededTable(seed: number, rand: () => number): XlsxPackage {
  const strings = Array.from({ length: 1 + Math.floor(rand() * 6) }, () =>
    rand() < 0.5 ? POOL[Math.floor(rand() * 3)]! : `s${Math.floor(rand() * 4)}`
  );
  return open({
    sheets: [{ name: 'S', rows: '' }],
    strings,
    rawStrings: seed % 2 === 1 ? [...RAW_ITEMS, EXT] : RAW_ITEMS,
  });
}

const sameIndices = (a: ReadonlyMap<string, number>, b: ReadonlyMap<string, number>) =>
  expect([...a]).toEqual([...b]);

/**
 * Runs the seeded sequences and gives the first difference from the reference of each seed:
 * the indices, the saved XML of the table, the next node id, or the item list. Empty on a pass.
 */
function sequenceDifferences(seeds: number, steps = 12): string[] {
  const out: string[] = [];
  for (let seed = 1; seed <= seeds; seed += 1) {
    const rand = random(seed);
    const revs = [seededTable(seed, rand)];
    for (let step = 0; step < steps; step += 1) {
      // Mostly the last revision, sometimes an earlier one: a refused or replaced edit.
      const from = rand() < 0.7 ? revs.at(-1)! : revs[Math.floor(rand() * revs.length)]!;
      const texts = Array.from({ length: 1 + Math.floor(rand() * 3) }, () =>
        rand() < 0.6 ? POOL[Math.floor(rand() * POOL.length)]! : `n${seed}.${step}`
      );
      const ref = referenceAppend(sstOf(from), texts);
      const got = append(from, texts);
      const part = sstOf(got.pkg);
      const items = sharedStringItems(got.pkg, workbookIndex(got.pkg)!);
      const expected = children(part.root, 'x:si');
      const problem =
        JSON.stringify([...got.indices]) !== JSON.stringify([...ref.indices])
          ? 'indices'
          : (ref.part === sstOf(from)) !== (got.pkg === from)
            ? 'new revision'
            : serializeXmlPart(part) !== serializeXmlPart(ref.part)
              ? 'table XML'
              : part.nextId !== ref.part.nextId
                ? 'next id'
                : items.length !== expected.length ||
                    items.some((item, k) => item !== expected[k]) ||
                    sharedStringItems(got.pkg, workbookIndex(got.pkg)!) !== items
                  ? 'item list'
                  : undefined;
      if (problem) {
        out.push(`seed ${seed}, step ${step}: ${problem}`);
        break;
      }
      revs.push(got.pkg);
    }
  }
  return out;
}

/** FNV-1a over UTF-16 code units, written again here: the hash that the index uses. */
function fnv(text: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i += 1) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  return h >>> 0;
}

/** Two distinct texts with one 32-bit hash, found by search: they share a bucket of the index. */
const COLLISION: readonly [string, string] = (() => {
  const seen = new Map<number, string>();
  for (let i = 0; ; i += 1) {
    const t = `c${i}`;
    const h = fnv(t);
    const other = seen.get(h);
    if (other !== undefined) return [other, t];
    seen.set(h, t);
  }
})();

describe('the text index of the shared string table', () => {
  test('a text keeps its first position, and an append leaves its revision as it was', () => {
    const base = TextIndexRevision.empty().append(['a', undefined, 'b', 'a']);
    expect([base.count, base.find('a'), base.find('b'), base.find('c')]).toEqual([
      4,
      0,
      2,
      undefined,
    ]);
    const next = base.append(['c', 'a']);
    expect([next.count, next.find('c'), next.find('a')]).toEqual([6, 4, 0]);
    expect([base.find('c'), textIndexSizeForTest(base).texts]).toEqual([undefined, 2]);
  });

  test('two appends to one revision are independent, and each costs only its path', () => {
    let base = TextIndexRevision.empty();
    base = base.append(Array.from({ length: 5_000 }, (_, k) => `t${k}`));
    index.reset();
    const left = base.append(['x', 'y']);
    const leftWork = { nodes: index.nodes, slots: index.slots, appended: index.appended };
    index.reset();
    const right = base.append(['y']);
    expect([left.find('x'), left.find('y'), right.find('y'), right.find('x')]).toEqual([
      5_000,
      5_001,
      5_000,
      undefined,
    ]);
    expect([base.find('x'), base.find('y')]).toEqual([undefined, undefined]);
    // At most 7 branch copies of at most 32 slots for each new text, whatever the table size.
    expect(leftWork.appended).toBe(2);
    expect(leftWork.nodes).toBeLessThanOrEqual(2 * 8);
    expect(leftWork.slots).toBeLessThanOrEqual(2 * 8 * 32);
    expect(index.appended).toBe(1);
    expect(index.nodes).toBeLessThanOrEqual(8);
    expect(index.slots).toBeLessThanOrEqual(8 * 32);
    // The measured copies of this table are pinned (task 2.4): a deeper path shows here.
    expect([leftWork.nodes, leftWork.slots, index.nodes, index.slots]).toEqual([5, 100, 3, 66]);
  });

  test('texts of one hash share a bucket, which an append copies and never changes', () => {
    const [p, q] = COLLISION;
    expect(p).not.toBe(q);
    expect(fnv(p)).toBe(fnv(q));
    const one = TextIndexRevision.empty().append([p, 'other']);
    const two = one.append([q, p]);
    expect([two.find(p), two.find(q), one.find(q)]).toEqual([0, 2, undefined]);
    const three = two.append(['z']);
    index.reset();
    const four = two.append([`${q}!`, q]);
    expect([four.find(q), three.find(`${q}!`), two.find(`${q}!`)]).toEqual([
      2,
      undefined,
      undefined,
    ]);
    expect(index.appended).toBe(1);
  });

  test('the index reaches only the texts of its revision', () => {
    let rev = TextIndexRevision.empty().append(['a', undefined]);
    for (let k = 0; k < 50; k += 1) rev = rev.append([`t${k % 10}`]);
    const size = textIndexSizeForTest(rev);
    expect(size).toMatchObject({ positions: 52, texts: 11 });
    expect([...size.index.texts].sort()).toEqual(
      ['a', ...Array.from({ length: 10 }, (_, k) => `t${k}`)].sort()
    );
  });
});

describe('an append keeps the storage of the reference append', () => {
  test('200 seeded sequences, with appends to earlier revisions, match the reference', () => {
    expect(sequenceDifferences(200)).toEqual([]);
  });

  /** Runs the sequences with `append` replaced by `fault`, and restores it. */
  function withAppendFault(
    fault: (
      this: TextIndexRevision,
      append: TextIndexRevision['append'],
      texts: readonly (string | undefined)[]
    ) => TextIndexRevision
  ): string[] {
    const original = Object.getOwnPropertyDescriptor(TextIndexRevision.prototype, 'append')!;
    const append = original.value as TextIndexRevision['append'];
    TextIndexRevision.prototype.append = function (this: TextIndexRevision, texts) {
      return fault.call(this, append, texts);
    };
    try {
      return sequenceDifferences(40);
    } finally {
      Object.defineProperty(TextIndexRevision.prototype, 'append', original);
    }
  }

  test('the comparison detects an index that every revision shares', () => {
    // The fault: each revision reads the index of the latest append, as one mutable index
    // shared by every revision of a table would.
    const find = Object.getOwnPropertyDescriptor(TextIndexRevision.prototype, 'find')!;
    const own = find.value as TextIndexRevision['find'];
    let latest: TextIndexRevision | undefined;
    TextIndexRevision.prototype.find = function (this: TextIndexRevision, t: string) {
      return own.call(this, t) ?? (latest ? own.call(latest, t) : undefined);
    };
    let found: string[];
    try {
      found = withAppendFault(function (append, texts) {
        latest = append.call(this, texts);
        return latest;
      });
    } finally {
      Object.defineProperty(TextIndexRevision.prototype, 'find', find);
    }
    expect(found.length).toBeGreaterThan(0);
    expect(sequenceDifferences(40)).toEqual([]);
  });

  test('the comparison detects an append that loses the first position of a text', () => {
    // The fault: the index of the new revision forgets every text, so a duplicate is appended.
    const found = withAppendFault(function (append, texts) {
      return append.call(TextIndexRevision.empty(), [
        ...Array.from({ length: this.count }, () => undefined),
        ...texts,
      ]);
    });
    expect(found.length).toBeGreaterThan(0);
    expect(sequenceDifferences(40)).toEqual([]);
  });

  test('an append to an earlier revision reads no item and keeps the later revision exact', () => {
    const base = open({ sheets: [{ name: 'S', rows: '' }], strings: ['a'] });
    const left = append(base, ['x']).pkg;
    append(base, ['y']);
    probe.reset();
    const got = append(left, ['y', 'x']);
    const ref = referenceAppend(sstOf(left), ['y', 'x']);
    sameIndices(got.indices, ref.indices);
    expect(serializeXmlPart(sstOf(got.pkg))).toBe(serializeXmlPart(ref.part));
    expect(probe.snapshot()).toMatchObject({
      sharedStringIndexBuilds: 0,
      sharedStringIndexItems: 0,
    });
  });
});

const set = (ref: string, value: CellInput, sheet = 'S'): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value,
});
const text = (value: string): CellInput => ({ type: 'string', value });

/** The text of the shared string that a cell names. */
function cellText(pkg: XlsxPackage, row0: number, col0: number): string | undefined {
  const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!;
  const el = sheetIndex(part).cells.get(cellKey(row0, col0))?.el;
  if (!el || attr(el, 't') !== 's') return undefined;
  const item = sharedStringItems(pkg, workbookIndex(pkg)!)[Number(textOf(child(el, 'x:v')))];
  return item && textOf(item);
}

function reopened(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error('reopen');
  return read.pkg;
}

/** A table of `n` texts that no edit uses, and a sheet of one cell. */
function unrelated(n: number, raw: readonly string[] = []): XlsxPackage {
  return open({
    strings: Array.from({ length: n }, (_, k) => `unrelated ${k}`),
    rawStrings: raw,
    sheets: [{ name: 'S', rows: row(1, [c('A1', 0, { t: 's' })]) }],
  });
}

interface EditWork {
  readonly probe: WorkCounts;
  readonly listBuilds: number;
  readonly listVisits: number;
  readonly listCopies: number;
  readonly listCopiedItems: number;
  readonly appended: number;
  readonly indexNodes: number;
  readonly indexSlots: number;
}

function measured(run: () => void): EditWork {
  probe.reset();
  lists.reset();
  index.reset();
  run();
  return {
    probe: probe.snapshot(),
    listBuilds: lists.builds,
    listVisits: lists.visits,
    listCopies: lists.givenCopies,
    listCopiedItems: lists.givenItems,
    appended: index.appended,
    indexNodes: index.nodes,
    indexSlots: index.slots,
  };
}

/**
 * The work of a text edit that is more than its stable cost: an append of `added` new texts to a
 * table of `before` children reads no item and rebuilds no list. It copies the child list once,
 * and the item list once more only when a child is not an `x:si` (`items` of them, else 0). Its
 * index work is at most 8 branches of 32 slots for each new text. Empty on a pass. A reduction
 * in one count cannot cancel an excess in another.
 */
function stableEditExcess(work: EditWork, before: number, added: number, items = 0): string[] {
  const out: string[] = [];
  const want: Record<string, number> = {
    sharedStringIndexBuilds: 0,
    sharedStringIndexItems: 0,
    sharedStringCopies: added > 0 ? 1 : 0,
    sharedStringItemsCopied: added > 0 ? before + added : 0,
  };
  for (const [k, v] of Object.entries(want)) {
    const got = work.probe[k as keyof WorkCounts];
    if (got !== v) out.push(`${k}: ${got} != ${v}`);
  }
  const exact: Record<string, [number, number]> = {
    listBuilds: [work.listBuilds, 0],
    listVisits: [work.listVisits, 0],
    listCopies: [work.listCopies, added > 0 && items > 0 ? 1 : 0],
    listCopiedItems: [work.listCopiedItems, added > 0 ? items : 0],
    appended: [work.appended, added],
  };
  for (const [k, [got, v]] of Object.entries(exact))
    if (got !== v) out.push(`${k}: ${got} != ${v}`);
  if (work.indexNodes > 8 * added) out.push(`indexNodes: ${work.indexNodes} > ${8 * added}`);
  if (work.indexSlots > 8 * 32 * added)
    out.push(`indexSlots: ${work.indexSlots} > ${8 * 32 * added}`);
  return out;
}

describe('a text edit costs the same in a large unrelated table', () => {
  for (const n of [1_000, 20_000]) {
    test(`200 appends to a table of ${n} items read no item and copy the child list once each`, () => {
      const store = new WorkbookDocumentStore(unrelated(n));
      // The first edit reads the opened table once: the one build of its text index.
      const first = measured(() =>
        expect(store.transact([set('B1', text('new 0'))]).ok).toBe(true)
      );
      expect(first.probe).toMatchObject({ sharedStringIndexBuilds: 1, sharedStringIndexItems: n });
      for (let k = 1; k < 200; k += 1) {
        const work = measured(() =>
          expect(store.transact([set('B1', text(`new ${k}`))]).ok).toBe(true)
        );
        expect({ k, excess: stableEditExcess(work, n + k, 1) }).toEqual({ k, excess: [] });
        expect(cellText(store.package, 0, 1)).toBe(`new ${k}`);
      }
      // A text that the table holds reuses its item: no copy, no index write.
      const reuse = measured(() =>
        expect(store.transact([set('C1', text(`unrelated ${n - 1}`))]).ok).toBe(true)
      );
      expect(stableEditExcess(reuse, n + 200, 0)).toEqual([]);
      expect(cellText(store.package, 0, 2)).toBe(`unrelated ${n - 1}`);
      // One entry for each distinct text of the revision, none for earlier revisions.
      const textIndex = sharedStringTextIndexForTest(sstOf(store.package))!;
      expect(textIndexSizeForTest(textIndex)).toMatchObject({
        positions: n + 200,
        texts: n + 200,
      });
      const back = reopened(store.package);
      expect(sharedStringItems(back, workbookIndex(back)!)).toHaveLength(n + 200);
      expect(cellText(back, 0, 1)).toBe('new 199');
      expect(attr(sstOf(back).root, 'uniqueCount')).toBe(String(n + 200));
      expect(attr(sstOf(back).root, 'count')).toBe('3');
    }, 60_000);
  }

  test('a batch of new texts appends them in one copy, in order, and reuses duplicates', () => {
    const n = 5_000;
    const store = new WorkbookDocumentStore(unrelated(n));
    store.transact([set('B1', text('warm'))]);
    const work = measured(() =>
      expect(
        store.transact([
          set('B2', text('x')),
          set('B3', text('unrelated 7')),
          set('B4', text('y')),
          set('B5', text('x')),
        ]).ok
      ).toBe(true)
    );
    expect(stableEditExcess(work, n + 1, 2)).toEqual([]);
    expect([1, 2, 3, 4].map((r) => cellText(store.package, r, 1))).toEqual([
      'x',
      'unrelated 7',
      'y',
      'x',
    ]);
  });
});

describe('the negative controls fail the stable cost check', () => {
  test('a lost record of the table revision reads every item again', () => {
    const n = 5_000;
    const store = new WorkbookDocumentStore(unrelated(n));
    store.transact([set('B1', text('warm'))]);
    const pkg = store.package;
    // The fault: the same table in a new part object, which has no record.
    const name = workbookIndex(pkg)!.sharedStringsPart!;
    const parts = new Map(pkg.parts);
    parts.set(name, { kind: 'xml', partName: name, xml: { ...sstOf(pkg) } });
    const faulty = { ...pkg, parts } as XlsxPackage;
    const work = measured(() => append(faulty, ['new']));
    const excess = stableEditExcess(work, n + 1, 1);
    expect(excess.slice(0, 3)).toEqual([
      'sharedStringIndexBuilds: 1 != 0',
      `sharedStringIndexItems: ${n + 1} != 0`,
      // The rebuilt index writes each text again.
      `appended: ${n + 2} != 1`,
    ]);
    // A rebuild makes a branch for each group of texts, and copies none.
    expect(excess.slice(3).map((e) => e.split(':')[0])).toEqual(['indexNodes']);
    // Without the fault the same append passes.
    expect(
      stableEditExcess(
        measured(() => append(pkg, ['new'])),
        n + 1,
        1
      )
    ).toEqual([]);
  });

  test('a revision with no given item list scans every child on a read', () => {
    const n = 2_000;
    const pkg = append(unrelated(n), ['given']).pkg;
    const name = workbookIndex(pkg)!.sharedStringsPart!;
    const parts = new Map(pkg.parts);
    parts.set(name, { kind: 'xml', partName: name, xml: { ...sstOf(pkg) } });
    const faulty = { ...pkg, parts } as XlsxPackage;
    const work = measured(() => sharedStringItems(faulty, workbookIndex(faulty)!));
    expect(stableEditExcess(work, 0, 0)).toEqual([
      'listBuilds: 1 != 0',
      `listVisits: ${n + 1} != 0`,
    ]);
    expect(
      stableEditExcess(
        measured(() => sharedStringItems(pkg, workbookIndex(pkg)!)),
        0,
        0
      )
    ).toEqual([]);
  });

  test('an unaccounted item list copy fails the check', () => {
    const n = 1_000;
    const store = new WorkbookDocumentStore(unrelated(n, [EXT]));
    store.transact([set('B1', text('warm'))]);
    const work = measured(() => expect(store.transact([set('B1', text('next'))]).ok).toBe(true));
    // With `x:extLst`, the item list is a second array: it passes only when it is counted.
    expect(stableEditExcess(work, n + 2, 1)).toEqual([
      'listCopies: 1 != 0',
      `listCopiedItems: ${n + 2} != 0`,
    ]);
    expect(stableEditExcess(work, n + 2, 1, n + 2)).toEqual([]);
    expect(cellText(store.package, 0, 1)).toBe('next');
  });
});

describe('a table with x:extLst', () => {
  test('an append fills the item list in the copy pass, and a read scans no child', () => {
    const n = 20_000;
    const store = new WorkbookDocumentStore(unrelated(n, [EXT]));
    expect(store.transact([set('B1', text('warm'))]).ok).toBe(true);
    for (let k = 0; k < 20; k += 1) {
      const work = measured(() =>
        expect(store.transact([set('B1', text(`ext ${k}`))]).ok).toBe(true)
      );
      // The children: n items, the warm item, k earlier items, and `x:extLst`.
      expect({ k, excess: stableEditExcess(work, n + 2 + k, 1, n + 2 + k) }).toEqual({
        k,
        excess: [],
      });
    }
    const items = sharedStringItems(store.package, workbookIndex(store.package)!);
    expect(items).toEqual(children(sstOf(store.package).root, 'x:si'));
    expect(items.at(-1) && textOf(items.at(-1)!)).toBe('ext 19');
    expect(sstOf(store.package).root.children.at(-1)).toMatchObject({ local: 'extLst' });
  }, 60_000);
});

describe('rollback, undo and redo keep the table exact', () => {
  test('a refused transaction leaves the table as it was, and the next edit takes its position', () => {
    const n = 50;
    const store = new WorkbookDocumentStore(unrelated(n));
    store.transact([set('B1', text('kept'))]);
    const before = store.package;
    // The string append runs, then the op on a missing sheet refuses the whole transaction.
    const refused = measured(() =>
      expect(
        store.transact([set('B2', text('rolled back')), set('A1', text('x'), 'Missing')]).ok
      ).toBe(false)
    );
    expect(store.package).toBe(before);
    expect(refused.appended).toBe(1);
    const next = measured(() => expect(store.transact([set('B2', text('after'))]).ok).toBe(true));
    // The position of the refused text goes to the next text, at the cost of any append.
    expect(stableEditExcess(next, n + 1, 1)).toEqual([]);
    expect(cellText(store.package, 1, 1)).toBe('after');
    const items = sharedStringItems(store.package, workbookIndex(store.package)!);
    expect(items.map((i) => textOf(i)).slice(n)).toEqual(['kept', 'after']);
    const back = reopened(store.package);
    expect(
      sharedStringItems(back, workbookIndex(back)!)
        .map((i) => textOf(i))
        .slice(n)
    ).toEqual(['kept', 'after']);
  });

  test('undo and redo restore the cells, and later edits append after every kept item', () => {
    const store = new WorkbookDocumentStore(unrelated(10));
    expect(store.transact([set('B1', text('u1'))]).ok).toBe(true);
    expect(store.undo().ok).toBe(true);
    expect(cellText(store.package, 0, 1)).toBeUndefined();
    expect(store.redo().ok).toBe(true);
    expect(cellText(store.package, 0, 1)).toBe('u1');
    expect(store.undo().ok).toBe(true);
    // A new edit after an undo: the kept item of `u1` keeps its position (design D2).
    const work = measured(() => expect(store.transact([set('B1', text('u2'))]).ok).toBe(true));
    expect(stableEditExcess(work, 11, 1)).toEqual([]);
    expect(store.transact([set('B2', text('u1'))]).ok).toBe(true);
    const texts = sharedStringItems(store.package, workbookIndex(store.package)!).map((i) =>
      textOf(i)
    );
    expect(texts.slice(10)).toEqual(['u1', 'u2']);
    expect([cellText(store.package, 0, 1), cellText(store.package, 1, 1)]).toEqual(['u2', 'u1']);
    expect(store.undo().ok).toBe(true);
    expect(store.undo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    const back = reopened(store.package);
    expect([cellText(back, 0, 1), cellText(back, 1, 1)]).toEqual(['u2', 'u1']);
  });

  test('rich items, phonetic items, duplicates and x:extLst survive appends, save and reopen', () => {
    const pkg = open({
      sheets: [{ name: 'S', rows: '' }],
      strings: ['dup', 'dup'],
      rawStrings: [...RAW_ITEMS, EXT],
    });
    const store = new WorkbookDocumentStore(pkg);
    for (const [k, value] of ['rich', 'phon', 'dup', 'new'].entries())
      expect(store.transact([set(`A${k + 1}`, text(value))]).ok).toBe(true);
    const back = reopened(store.package);
    const root = sstOf(back).root;
    const kids = root.children.filter((n): n is Element => n.type === 'element');
    expect(kids.map((n) => n.local)).toEqual(['si', 'si', 'si', 'si', 'si', 'si', 'si', 'extLst']);
    const items = sharedStringItems(back, workbookIndex(back)!);
    // `rich` and `phon` match no rich or phonetic item, and `dup` takes its first position.
    expect(items.map((i) => plainText(i))).toEqual([
      'dup',
      'dup',
      undefined,
      undefined,
      'rich',
      'phon',
      'new',
    ]);
    expect([0, 1, 2, 3].map((r) => cellText(back, r, 0))).toEqual(['rich', 'phon', 'dup', 'new']);
    const a3 = sheetIndex(xmlPartOf(back, workbookIndex(back)!.sheets[0]!.partName)!).cells.get(
      cellKey(2, 0)
    )!.el;
    expect(textOf(child(a3, 'x:v'))).toBe('0');
    expect(attr(root, 'uniqueCount')).toBe('7');
  });
});

describe('the text index releases what it does not need', () => {
  /**
   * The revisions of the table that are still reachable after 20 appends, when only the last
   * package is kept. `chain` is the negative control: it links each revision to the one before.
   */
  function aliveAfterAppends(chain?: WeakMap<XmlPart, XmlPart>): {
    alive: number;
    last: XlsxPackage;
  } {
    const refs: WeakRef<XmlPart>[] = [];
    let last: XlsxPackage | undefined;
    (() => {
      let pkg = unrelated(200);
      for (let k = 0; k < 20; k += 1) {
        const before = sstOf(pkg);
        refs.push(new WeakRef(before));
        pkg = append(pkg, [`r${k}`]).pkg;
        chain?.set(sstOf(pkg), before);
      }
      last = pkg;
    })();
    for (let k = 0; k < 4; k += 1) Bun.gc(true);
    return { alive: refs.filter((r) => r.deref() !== undefined).length, last: last! };
  }

  test('an earlier revision of the table is not kept alive by a later one', () => {
    const { alive, last } = aliveAfterAppends();
    // The latest revision still reads its texts from the one shared index.
    expect(sharedStringTextIndexForTest(sstOf(last))!.find('r19')).toBe(219);
    // A conservative collector can keep a few objects of the stack; a chain keeps all 20.
    expect(alive).toBeLessThan(5);
    // The negative control: a chain from each revision to the one before keeps every one.
    const chain = new WeakMap<XmlPart, XmlPart>();
    const chained = aliveAfterAppends(chain);
    expect(chained.alive).toBe(20);
    expect(sstOf(chained.last)).toBeDefined();
  });

  const many = (prefix: string, n: number) =>
    Array.from({ length: n }, (_, i) => `${prefix}-${i}-${'t'.repeat(256)}`);

  /** The texts that the index of the current table revision of `store` reaches. */
  const reached = (store: WorkbookDocumentStore) =>
    [
      ...textIndexSizeForTest(sharedStringTextIndexForTest(sstOf(store.package))!).index.texts,
    ].sort();

  /**
   * How many objects that `make` returns are still reachable after collection, over `runs`
   * calls. Each call runs in its own frame and only weak references leave it, so a stale
   * reference on the stack keeps at most a few. `keep` is the negative control: a strong
   * reference keeps every one.
   */
  function aliveAfter(runs: number, make: () => object[], keep?: object[]): number {
    const refs: WeakRef<object>[] = [];
    const once = () => {
      for (const o of make()) {
        keep?.push(o);
        refs.push(new WeakRef(o));
      }
    };
    for (let k = 0; k < runs; k += 1) once();
    for (let k = 0; k < 4; k += 1) Bun.gc(true);
    return refs.filter((r) => r.deref() !== undefined).length;
  }

  /** A store with a table of two items, after one edit, and the work of its next append. */
  function warmStore() {
    const store = new WorkbookDocumentStore(unrelated(1));
    expect(store.transact([set('B1', text('warm'))]).ok).toBe(true);
    return store;
  }
  /** The shared string work of the next append of `store`. */
  const nextAppend = (store: WorkbookDocumentStore) => {
    const work = measured(() => expect(store.transact([set('B2', text('next'))]).ok).toBe(true));
    const probeWork = Object.fromEntries(
      Object.entries(work.probe).filter(([k]) => k.startsWith('sharedString'))
    );
    return { ...work, probe: probeWork };
  };

  test('a refused transaction of 512 new texts leaves none of them reachable', () => {
    const store = warmStore();
    const control = warmStore();
    const before = store.package;
    const texts = reached(store);
    const writes = many('refused', 512).map((t, i) => set(`C${i + 1}`, text(t)));
    const refused = measured(() =>
      expect(store.transact([...writes, set('A1', text('x'), 'Missing')]).ok).toBe(false)
    );
    expect(refused.appended).toBe(512);
    expect(store.package).toBe(before);
    expect(reached(store)).toEqual(texts);
    // The next append costs what it costs in a store that refused nothing.
    expect(nextAppend(store)).toEqual(nextAppend(control));
    expect(cellText(store.package, 1, 1)).toBe('next');
    expect(reached(store)).toEqual([...texts, 'next'].sort());
  });

  test('a test run of an append is released, and a strong reference keeps it', () => {
    const store = warmStore();
    const trial = () => {
      const part = sstOf(append(store.package, many('trial', 256)).pkg);
      return [part, sharedStringTextIndexForTest(part)!];
    };
    // Ten runs of two objects: a conservative collector can keep a few objects of the stack.
    expect(aliveAfter(10, trial)).toBeLessThan(5);
    expect(aliveAfter(10, trial, [])).toBe(20);
    expect(reached(store)).toEqual(['unrelated 0', 'warm']);
  });

  test('a second store that edits the same package and is dropped leaves the first exact', () => {
    const main = warmStore();
    const control = warmStore();
    const side = () => {
      const other = new WorkbookDocumentStore(main.package);
      const writes = many('side', 128).map((t, i) => set(`C${i + 1}`, text(t)));
      expect(other.transact(writes).ok).toBe(true);
      expect(cellText(other.package, 100, 2)).toBe(many('side', 128)[100]);
      return [other, other.package, sstOf(other.package)];
    };
    expect(aliveAfter(4, side)).toBeLessThan(4);
    expect(reached(main)).toEqual(['unrelated 0', 'warm']);
    expect(cellText(main.package, 100, 2)).toBeUndefined();
    expect(nextAppend(main)).toEqual(nextAppend(control));
    // The negative control: the side store kept alive stays reachable, and the first is still exact.
    expect(aliveAfter(2, side, [])).toBe(6);
    expect(reached(main)).toEqual(['next', 'unrelated 0', 'warm']);
  });

  test('the list of a revision is its child list, so a read makes no copy', () => {
    const pkg = append(unrelated(30), ['z']).pkg;
    const part = sstOf(pkg);
    const items = sharedStringItems(pkg, workbookIndex(pkg)!);
    expect(items).toBe(part.root.children as readonly Node[] as readonly Element[]);
  });
});

describe('a shipped build of the text index', () => {
  test('keeps no work count of an append', async () => {
    const build = async (shipping: boolean) => {
      const r = await Bun.build({
        entrypoints: [`${import.meta.dir}/../store/shared-string-text-index.ts`],
        target: 'browser',
        format: 'esm',
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
      });
      if (!r.success) throw new Error('the build failed');
      return (await Promise.all(r.outputs.map((o) => o.text()))).join('\n');
    };
    const [shipped, development] = [await build(true), await build(false)];
    const updates = [
      /\.nodes\s*(\+=|\+\+)|\+\+\s*\w+\.nodes/,
      /\.slots\s*\+=/,
      /written\s*(\+=|\+\+)|\+\+\s*written/,
      /appended\s*\+=/,
      /nodesMade\s*\+=/,
      /slotsCopied\s*\+=/,
    ];
    for (const pattern of updates) {
      const name = String(pattern);
      expect({ name, shipped: pattern.test(shipped) }).toEqual({ name, shipped: false });
      expect({ name, development: pattern.test(development) }).toEqual({ name, development: true });
    }
  }, 60_000);
});
