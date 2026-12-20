// Tests of the report checks: the fixed site list against the inventory of this checkout, the
// records and their binding, the fault controls, and the shipped bundle. A fault control puts a
// faulty function in place of one production function in the runtime of the checks, or turns on
// a fault of the harness spy; it never changes a tracked source.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
} from '../../action-inventory/index.ts';
import {
  createStoreAutomationHost,
  openAutomationHost,
} from '../../../../packages/core/src/automation/host.ts';
import { editingOf } from '../../../../packages/core/src/editor/cell-editing.ts';
import { readXlsx, WorkbookDocumentStore } from '../../../../packages/core/src/store/index.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { saveXlsx } from '../../../../packages/core/src/store/package-write/save.ts';
import { workbookIndex } from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import {
  rangeChanged,
  storedCellsIn,
} from '../../../../packages/core/src/store/pivot/pivot-cells.ts';
import { pivotCacheInvalidations } from '../../../../packages/core/src/store/pivot/pivot-invalidation.ts';
import { previewWithBudget } from '../../../../packages/core/src/store/pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../../../../packages/core/src/store/pivot/pivot-records.ts';
import { createRuntime } from '../../../../packages/editor-api/src/runtime/runtime.ts';
import { readZip, writeZip } from '../../../../packages/ooxml-core/src/zip.ts';
import { CALLER_CASES } from './caller-cases.ts';
import { SOURCE_CASES, sourceRuntime, type SourceRuntime } from './cases.ts';
import { setSubscribeLeakFault } from './editor-cases.ts';
import { runCases, verifyRecords, type CheckRecord, type OwnerCase } from './engine.ts';
import { CHECK_IDS, runChecks, runRecords, siteProblems } from './index.ts';
import { INVALIDATION_CASES } from './invalidation-cases.ts';
import { SESSION_TEMPLATE_CASES } from './session-cases.ts';
import { bundleText, keepsProbes, loadShipped, SHIPPED_CASES, shippedRuntime } from './shipped.ts';
import {
  CACHE_RECORDS,
  FACTS_OPENED,
  HOST_BOOK,
  HOST_STYLES,
  INDEX_SHIPPED,
  INVALID_BOOK,
  INVALID_OPENED,
  INVALID_STRINGS_OPENED,
  inPivotSources,
  PREVIEW_BOOK,
  STATE_INDEX,
  LOAD_BOOK,
  LOAD_SUBSCRIBE,
  ownedCaller,
  PREVIEW_OPENED,
  RANGE_BEFORE,
  SAVE_ROUTE,
  SERVER_BOOK,
  SESSION_SOURCE,
  TEMPLATE_BOOK,
  TEMPLATE_RESETS_BOOK,
  TEMPLATE_SHEET,
  SITES,
  STATE_LOCK_STYLES,
  STORED_CELLS,
} from './sites.ts';

const ROOT = join(import.meta.dir, '../../../..');
const ALLOWED = new Set(CHECK_IDS);

let head: Inventory;
beforeAll(() => {
  head = buildInventory(workingTree(ROOT), { cache: new Map() });
});

/** The records of `cases` with one production function replaced. */
const faulty = (
  patch: Partial<SourceRuntime>,
  cases: readonly OwnerCase<SourceRuntime>[] = SOURCE_CASES
): Promise<CheckRecord[]> => runCases(cases, { ...sourceRuntime(), ...patch });

/**
 * A host over `bytes` whose save writes the edited package and skips the save copy: the fault
 * that the save-time invalidation fixes. The rest of the host is the production host.
 */
function hostWithoutSaveCopy(
  bytes: Uint8Array | ArrayBuffer
): ReturnType<typeof openAutomationHost> {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('a generated workbook does not open');
  const store = new WorkbookDocumentStore(read.pkg);
  const host = createStoreAutomationHost(store);
  return {
    ok: true,
    host: { ...host, save: () => ({ ok: true, bytes: saveXlsx(store.package) }) },
  };
}

/** The checks whose records failed for `id`. */
const failedChecks = (records: readonly CheckRecord[], id: string) =>
  [
    ...new Set(records.filter((r) => r.id === id && r.actual !== r.expected).map((r) => r.check)),
  ].sort();

describe('the fixed site list', () => {
  test('lists the report preview sites of this checkout, each reached as the inventory says', () => {
    expect(head.complete).toBe(true);
    const listed = Object.keys(SITES).sort();
    expect(listed).toHaveLength(38);
    const inSources = head.consumers.filter((c) => inPivotSources(c.id)).map((c) => c.id);
    const callers = head.consumers.filter((c) => ownedCaller(c.id)).map((c) => c.id);
    expect(inSources).toHaveLength(22);
    expect(callers).toHaveLength(11);
    const routes = head.routes.filter((r) => SITES[r.id]).map((r) => r.id);
    expect(routes).toEqual([SAVE_ROUTE]);
    // The save copy callers of the file session and of templates, which the `files` owner
    // also checks: listed one by one, with no owned prefix.
    const saveCopyCallers = [SESSION_SOURCE, TEMPLATE_BOOK, TEMPLATE_RESETS_BOOK, TEMPLATE_SHEET];
    for (const id of saveCopyCallers) expect(head.consumers.some((c) => c.id === id)).toBe(true);
    expect([...inSources, ...callers, ...saveCopyCallers, ...routes].sort()).toEqual(listed);
    expect(head.dynamic.filter((d) => inPivotSources(d.id) || ownedCaller(d.id))).toEqual([]);
    expect(siteProblems(head)).toEqual([]);
  });

  test('a renamed, rerouted, or added site fails, and the error names no path', () => {
    const change = (id: string, patch: object): Inventory => ({
      ...head,
      consumers: head.consumers.map((c) => (c.id === id ? { ...c, ...patch } : c)),
    });
    const renamed = change(CACHE_RECORDS, { id: CACHE_RECORDS.replace(/:1$/, ':9') });
    const rerouted = change(STORED_CELLS, { via: [] });
    const browserOnly = change(RANGE_BEFORE, { adapters: ['react'] });
    const callerRerouted = change(HOST_STYLES, { via: [] });
    const callerAdded = change(HOST_BOOK, { id: HOST_BOOK.replace(/:1$/, ':2') });
    const noRoute: Inventory = { ...head, routes: head.routes.filter((r) => r.id !== SAVE_ROUTE) };
    const problems = [renamed, rerouted, browserOnly, callerRerouted, callerAdded, noRoute].flatMap(
      siteProblems
    );
    expect(problems).toEqual([
      `${SITES[CACHE_RECORDS]!.label}: the inventory does not list the site`,
      'reports: a report preview site has no check',
      `${SITES[STORED_CELLS]!.label}: the inventory reaches the reader another way`,
      `${SITES[RANGE_BEFORE]!.label}: the inventory lists other adapters or states`,
      `${SITES[HOST_STYLES]!.label}: the inventory reaches the reader another way`,
      `${SITES[HOST_BOOK]!.label}: the inventory does not list the site`,
      'reports: a report preview site has no check',
      `${SITES[SAVE_ROUTE]!.label}: the inventory does not list the site`,
    ]);
    for (const p of problems) expect(p).not.toMatch(/packages|\/|#/);
  });
});

describe('runChecks', () => {
  test('gives a verified record for every site, bound to its current fingerprint', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(parseEvidence({ schema: 1, records }).ok).toBe(true);
    const subjects = subjectsOf(head);
    expect(new Set(records.map((r) => r.subject.id))).toEqual(new Set(Object.keys(SITES)));
    for (const [id, site] of Object.entries(SITES))
      for (const state of site.states)
        expect(records.some((r) => r.subject.id === id && r.state === state)).toBe(true);
    for (const r of records) {
      expect(r.fingerprint).toBe(subjects.get(r.subject.id)!.fingerprint);
      expect(r.adapter).toBe('core');
      expect(SITES[r.subject.id]!.states).toContain(r.state);
      expect(r.check).toStartWith('reports.');
      expect(r.expected).toMatch(/^v-[0-9a-f]{40}$/);
      expect(r.actual).toBe(r.expected);
    }
    // Each site has at least two outcomes, so a constant answer cannot pass.
    for (const id of Object.keys(SITES))
      expect(
        new Set(records.filter((r) => r.subject.id === id).map((r) => r.expected)).size
      ).toBeGreaterThan(1);
  });

  test('the same inputs give the same records; browser adds nothing', async () => {
    const a = await runChecks(head, false);
    const b = await runChecks(head, true);
    expect(b).toEqual(a);
  });

  test('a site that the inventory drops gives no record and an error', async () => {
    const dropped: Inventory = {
      ...head,
      consumers: head.consumers.filter((c) => c.id !== CACHE_RECORDS),
    };
    const { records, errors } = await runChecks(dropped, false);
    expect(records.some((r) => r.subject.id === CACHE_RECORDS)).toBe(false);
    expect(errors).toEqual([
      `${SITES[CACHE_RECORDS]!.label}: the inventory does not list the site`,
    ]);
  });

  test('every check ID is unique and names its owner', () => {
    expect(new Set(CHECK_IDS).size).toBe(CHECK_IDS.length);
    for (const id of CHECK_IDS) expect(id).toMatch(/^reports\.[a-z]+\.[a-z0-9-]+$/);
  });
});

describe('fault controls', () => {
  test('a stored cell count that is one too high fails the stored cell site', async () => {
    const records = await faulty({
      storedCellsIn: (part, box, budget) => {
        const r = storedCellsIn(part, box, budget);
        return { ...r, count: r.count + 1 };
      },
    });
    expect(failedChecks(records, STORED_CELLS)).toEqual([
      'reports.cells.stored',
      'reports.cells.stored-budget',
      'reports.cells.stored-warm',
      'reports.cells.stored-wrapped',
    ]);
    expect(verifyRecords(records, ALLOWED)).toContain(
      `${SITES[STORED_CELLS]!.label} reports.cells.stored: the outcome is not verified`
    );
  });

  test('a comparison that ignores the old revision fails the old revision site', async () => {
    const records = await faulty({
      rangeChanged: (_before, after, box, budget, strings) =>
        rangeChanged(after, after, box, budget, { before: strings.after, after: strings.after }),
    });
    expect(failedChecks(records, RANGE_BEFORE)).toEqual([
      'reports.cells.range-edited',
      'reports.cells.range-removed',
      'reports.cells.range-same',
      'reports.cells.range-strings-renamed',
      'reports.cells.range-strings-same',
    ]);
  });

  test('a preview that drops the opened package loses the session and reopened results', async () => {
    const records = await faulty({
      previewWithBudget: (pkg, _opened, budget) => previewWithBudget(pkg, undefined, budget),
    });
    expect(failedChecks(records, PREVIEW_OPENED)).toEqual([
      'reports.preview.reopened-renamed',
      'reports.preview.reopened-strings',
      'reports.preview.session-output',
      'reports.preview.session-outside',
      'reports.preview.session-source',
      'reports.preview.session-strings',
      'reports.preview.session-strings-same',
    ]);
    expect(failedChecks(records, FACTS_OPENED)).toHaveLength(7);
  });

  test('a records read that ignores the caps fails the records site', async () => {
    const records = await faulty({
      readPivotCacheRecords: (pkg, part) => readPivotCacheRecords(pkg, part),
    });
    expect(failedChecks(records, CACHE_RECORDS)).toEqual(['reports.records.limit']);
  });

  test('a throw gives the outcome error, never a pass', async () => {
    const records = await faulty({
      formulaIn: () => {
        throw new Error('fault');
      },
    });
    const formula = records.filter((r) => r.check.startsWith('reports.cells.formula'));
    expect(formula.length).toBeGreaterThan(0);
    for (const r of formula) expect(r.actual).toBe('error');
  });

  test('an invalidation that ignores the opened package flags nothing and visits nothing', async () => {
    const records = await faulty(
      { pivotCacheInvalidations: (pkg) => pivotCacheInvalidations(pkg, pkg) },
      INVALIDATION_CASES
    );
    // Every case of the opened package fails: each flags, walks or checks a sheet.
    expect(failedChecks(records, INVALID_OPENED)).toEqual(
      INVALIDATION_CASES.filter((k) => k.ids.includes(INVALID_OPENED))
        .map((k) => k.check)
        .sort()
    );
    expect(failedChecks(records, INVALID_STRINGS_OPENED)).toEqual([
      'reports.invalid.strings-moved',
      'reports.invalid.strings-renamed',
      'reports.invalid.strings-same',
      'reports.invalid.strings-session',
    ]);
    // A package with no workbook part flags nothing either way: the case passes.
    expect(failedChecks(records, INVALID_BOOK)).not.toContain('reports.invalid.no-workbook');
  });

  test('an invalidation that reads the opened string table for both revisions fails', async () => {
    // The fault of the content check before the fix: a change of the table alone is not seen.
    const opened = (pkg: XlsxPackage, was: XlsxPackage): XlsxPackage => {
      const name = workbookIndex(was)?.sharedStringsPart;
      const part = name ? was.parts.get(name) : undefined;
      return name && part ? { parts: new Map(pkg.parts).set(name, part) } : pkg;
    };
    const records = await faulty(
      { pivotCacheInvalidations: (pkg, was) => pivotCacheInvalidations(opened(pkg, was), was) },
      INVALIDATION_CASES
    );
    // `strings-same` fails too: its labels name other indexes, which the old table resolves to
    // other items. `strings-moved` names an index past the old table, so it still flags.
    expect(failedChecks(records, INVALID_BOOK)).toEqual([
      'reports.invalid.strings-output-only',
      'reports.invalid.strings-renamed',
      'reports.invalid.strings-same',
      'reports.invalid.strings-session',
    ]);
  });

  test('a content check that compares a shared sheet part for each alias fails', async () => {
    const records = await faulty(
      {
        pivotCacheInvalidations: (pkg, was) => {
          const seen = new Set<string>();
          for (const sheet of workbookIndex(pkg)?.sheets ?? [])
            if (sheet.partName && seen.has(sheet.partName)) pkg.parts.get(sheet.partName);
            else if (sheet.partName) seen.add(sheet.partName);
          return pivotCacheInvalidations(pkg, was);
        },
      },
      INVALIDATION_CASES
    );
    expect(failedChecks(records, INVALID_BOOK)).toEqual(['reports.invalid.alias-sheet']);
  });

  test('a notice that shows unreadable output as stored fails the wrapped case only', async () => {
    const records = await faulty(
      {
        sheetState: (...args) => {
          const state = sourceRuntime().sheetState(...args);
          const n = state.pivotNotice;
          return n?.kind === 'unavailable'
            ? { ...state, pivotNotice: { ...n, kind: 'stored' as const } }
            : state;
        },
      },
      CALLER_CASES.filter((k) => k.check.startsWith('reports.state.'))
    );
    expect(failedChecks(records, STATE_INDEX)).toEqual(['reports.state.wrapped']);
  });

  test('a preview that keeps the owner of a decoded name collision fails', async () => {
    // One faulty answer for each answer, so a kept preview stays the same object.
    const kept = new WeakMap<object, ReturnType<typeof previewWithBudget>>();
    const records = await faulty({
      previewWithBudget: (...args) => {
        const p = previewWithBudget(...args);
        const hit = kept.get(p);
        if (hit) return hit;
        const out = {
          ...p,
          tables: p.tables.map((t) => ({
            ...t,
            problems: t.problems.filter((x) => x.code !== 'ambiguous-sheet'),
          })),
        };
        kept.set(p, out);
        return out;
      },
    });
    expect(failedChecks(records, PREVIEW_BOOK)).toEqual(['reports.preview.decoded-collision']);
  });

  test('a sheet state that drops the lock fails the locked cell case only', async () => {
    const records = await faulty(
      {
        sheetState: (...args) => ({
          ...sourceRuntime().sheetState(...args),
          activeCellLocked: false,
          selectionContentLocked: false,
        }),
      },
      CALLER_CASES.filter((k) => k.check.startsWith('reports.state.'))
    );
    expect(failedChecks(records, STATE_LOCK_STYLES)).toEqual(['reports.state.locked']);
  });

  test('a load that keeps no opened package fails the load with reports', async () => {
    const rt = sourceRuntime();
    const records = await faulty(
      {
        readWorkbookForLoad: async (...args) => {
          const read = await rt.readWorkbookForLoad(...args);
          return read?.ok ? { ...read, facts: { ...read.facts, openedPackage: null } } : read;
        },
      },
      CALLER_CASES.filter((k) => k.check.startsWith('reports.load.'))
    );
    expect(failedChecks(records, LOAD_BOOK)).toEqual(['reports.load.reports']);
  });

  test('a host or server save that skips the save copy fails the edited saves only', async () => {
    const records = await faulty(
      {
        openAutomationHost: hostWithoutSaveCopy,
        createServer: async (bytes) => {
          const opened = hostWithoutSaveCopy(bytes);
          if (!opened.ok) throw new Error('a generated workbook does not open');
          return createRuntime(opened.host);
        },
      },
      CALLER_CASES.filter((k) => /^reports\.(host|server)\./.test(k.check))
    );
    expect(failedChecks(records, HOST_BOOK)).toEqual(['reports.host.write-save']);
    expect(failedChecks(records, SERVER_BOOK)).toEqual(['reports.server.write-save']);
  });

  test('an editor save that skips the save copy fails the edited save only', async () => {
    const rt = sourceRuntime();
    const records = await faulty(
      {
        createXlsxEditor: (...args) => {
          const editor = rt.createXlsxEditor(...args);
          editor.save = () => {
            const store = editingOf(editor)?.target?.store;
            return store ? saveXlsx(store.package) : null;
          };
          return editor;
        },
      },
      CALLER_CASES.filter((k) => k.check.startsWith('reports.editor.save-'))
    );
    expect(failedChecks(records, SAVE_ROUTE)).toEqual(['reports.editor.save-edited']);
  });

  test('a file session save that skips the save copy fails the stale session saves', async () => {
    // A harness fault for this test only: the save copy of every store is its package, as the
    // session wrote before it took the save copy. The original is restored after the run.
    const proto = WorkbookDocumentStore.prototype;
    const original = proto.saveCopy;
    proto.saveCopy = function (this: WorkbookDocumentStore) {
      return this.package;
    };
    let records: CheckRecord[];
    try {
      records = await faulty(
        {},
        SESSION_TEMPLATE_CASES.filter((k) => k.check.startsWith('reports.session.'))
      );
    } finally {
      proto.saveCopy = original;
    }
    // `template-reset` makes its workbook through `workbookFromTemplate`, which takes the save
    // copy as well. The controls, and the cases that write nothing, pass.
    expect(failedChecks(records, SESSION_SOURCE)).toEqual([
      'reports.session.autosave-destination',
      'reports.session.manual-source',
      'reports.session.recovery-restore',
      'reports.session.reopened',
      'reports.session.template-reset',
    ]);
  });

  test('a template that loses the cache flag fails the source resets only', async () => {
    const rt = sourceRuntime();
    const dec = new TextDecoder();
    const enc = new TextEncoder();
    const records = await faulty(
      {
        workbookFromTemplate: (...args) => {
          const made = rt.workbookFromTemplate(...args);
          if (!made.ok) return made;
          // The bytes of the new workbook, with `@invalid` taken off each cache definition.
          const zip = readZip(made.bytes);
          if (!zip.ok) throw new Error('the new workbook does not unzip');
          const entries = new Map(zip.entries);
          for (const [name, bytes] of entries)
            if (/pivotCacheDefinition\d+\.xml$/.test(name))
              entries.set(name, enc.encode(dec.decode(bytes).replace(' invalid="1"', '')));
          return { ...made, bytes: new Uint8Array(writeZip(entries)) };
        },
      },
      SESSION_TEMPLATE_CASES.filter((k) => k.check.startsWith('reports.template.'))
    );
    expect(failedChecks(records, TEMPLATE_BOOK)).toEqual([
      'reports.template.reset-range',
      'reports.template.reset-source',
    ]);
  });

  test('a session subscription that its unsubscribe keeps alive fails the lifecycle', async () => {
    setSubscribeLeakFault(true);
    let records: CheckRecord[];
    try {
      records = await faulty(
        {},
        SESSION_TEMPLATE_CASES.filter((k) =>
          [
            'reports.session.inactive',
            'reports.session.reopened',
            'reports.session.disposed',
          ].includes(k.check)
        )
      );
    } finally {
      setSubscribeLeakFault(false);
    }
    expect(failedChecks(records, SESSION_SOURCE)).toEqual([
      'reports.session.disposed',
      'reports.session.inactive',
      'reports.session.reopened',
    ]);
  });

  test('a subscription that its unsubscribe keeps alive fails the lifecycle cases', async () => {
    setSubscribeLeakFault(true);
    let records: CheckRecord[];
    try {
      records = await faulty(
        {},
        CALLER_CASES.filter((k) => k.check.startsWith('reports.editor.subscribe-'))
      );
    } finally {
      setSubscribeLeakFault(false);
    }
    expect(failedChecks(records, LOAD_SUBSCRIBE)).toEqual([
      'reports.editor.subscribe-disposed',
      'reports.editor.subscribe-inactive',
      'reports.editor.subscribe-reopened',
    ]);
  });

  test('missing records, one outcome only, or a missing observation fail', async () => {
    const { records } = await runRecords();
    expect(verifyRecords(records, ALLOWED)).toEqual([]);
    const label = SITES[STORED_CELLS]!.label;
    expect(
      verifyRecords(
        records.filter((r) => r.id !== STORED_CELLS),
        ALLOWED
      )
    ).toEqual([`${label}: no record`, `${label}: no fault control with another outcome`]);
    const one = records.filter((r) => r.id !== STORED_CELLS || r.check === 'reports.cells.stored');
    expect(verifyRecords(one, ALLOWED)).toEqual([
      `${label}: no fault control with another outcome`,
    ]);
    const unobserved = records.map((r) =>
      r.id === STORED_CELLS && r.check === 'reports.cells.stored'
        ? { ...r, calls: { storedCellsIn: 1 } }
        : r
    );
    expect(verifyRecords(unobserved, ALLOWED)).toEqual([
      `${label} reports.cells.stored: no observed outputCellsRead`,
    ]);
    const lifecycle = SITES[LOAD_SUBSCRIBE]!.label;
    const noReopened = records.filter((r) => r.id !== LOAD_SUBSCRIBE || r.state !== 'reopened');
    expect(verifyRecords(noReopened, ALLOWED)).toEqual([
      `${lifecycle}: no record in state reopened`,
    ]);
    const otherState = records.map((r) =>
      r.id === SAVE_ROUTE && r.check === 'reports.editor.save-edited'
        ? { ...r, state: 'active' as const }
        : r
    );
    expect(verifyRecords(otherState, ALLOWED)).toEqual([
      `${SITES[SAVE_ROUTE]!.label}: a record is in a state that the site does not need`,
    ]);
    const stranger = [...records, { ...records[0]!, check: 'other.check' }];
    expect(verifyRecords(stranger, ALLOWED)).toContain(
      `${SITES[records[0]!.id]!.label}: a check is not in the list`
    );
  });

  test('the input digest follows the workbook bytes and the arguments', async () => {
    const [stored] = SOURCE_CASES.filter((k) => k.check === 'reports.cells.stored');
    const rt = sourceRuntime();
    const digestOf = async (k: typeof stored) => (await runCases([k!], rt))[0]!.inputDigest;
    const base = await digestOf(stored);
    expect(await digestOf(stored)).toBe(base);
    const [edited] = SOURCE_CASES.filter((k) => k.check === 'reports.cells.range-edited');
    expect(await digestOf({ ...stored!, books: [edited!.books[1]!] })).not.toBe(base);
    const [budget] = SOURCE_CASES.filter((k) => k.check === 'reports.cells.stored-budget');
    expect(await digestOf({ ...stored!, run: budget!.run })).not.toBe(base);
    // A caller case digests the arguments of its calls: another server body is another input.
    const [read, empty] = CALLER_CASES.filter((k) => k.check.startsWith('reports.server.read'));
    const [a, b] = await Promise.all([digestOf(read), digestOf({ ...read!, run: empty!.run })]);
    expect(a).not.toBe(b);
  });
});

describe('the shipped run', () => {
  test('the shipping define removes every guarded work probe, and only the define does', async () => {
    expect(keepsProbes(await bundleText(false))).toBe(true);
    expect(keepsProbes(await bundleText(true))).toBe(false);
  });

  test('the shipped branch builds the index and moves no guarded counter', async () => {
    const m = await loadShipped(await bundleText(true));
    const records = await runCases(SHIPPED_CASES, shippedRuntime(m));
    expect(records.map((r) => r.id)).toEqual([INDEX_SHIPPED, INDEX_SHIPPED]);
    for (const r of records) {
      expect(r.actual).toBe(r.expected);
      // The bundle-only probe sees one index build of six cells; the guarded counters stay 0.
      expect(r.calls).toMatchObject({
        shipped: 1,
        shippedIndexCalls: 1,
        shippedIndexCells: 6,
        storedCellsIn: 1,
      });
      expect(r.calls.coldIndexCells).toBeUndefined();
      expect(r.calls.sheetIndexBuilds).toBeUndefined();
    }
    // The same walks in the sources count the cold index, so they give other outcomes.
    const source = await runCases(SHIPPED_CASES, { ...sourceRuntime(), mode: 'shipped' });
    for (const r of source) expect(r.actual).not.toBe(r.expected);
  });
});
