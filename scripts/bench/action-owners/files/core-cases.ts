// The core checks of the file session step: each runs the production function on generated
// workbooks and records what it observed, at each state of its subject. A listener site counts
// its live listeners and the work that a change starts while active, after another document
// replaced its own (inactive), after a new open (reopened), and after close or destroy
// (disposed). A read site records the exact inventory or refusal of a positive and of a refused
// or other variant. The expected observations are written in `CORE_CHECKS` before the run.
//
// Each scenario takes harness faults. A fault changes only the harness: a spy whose unsubscribe
// does nothing, a save source that drops its listener, or a session listener added twice. A
// fault run must observe another outcome than the expected one (`CORE_CONTROLS`).

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import {
  createXlsxEditor,
  flushEditor,
} from '../../../../packages/core/src/editor/create-editor.ts';
import { editingOf } from '../../../../packages/core/src/editor/cell-editing.ts';
import { createWorkbookFileSession } from '../../../../packages/core/src/editor/file-session.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import { memoryRecoveryStore } from '../../../../packages/core/src/store/file/save-session.ts';
import {
  inspectWorkbookFile,
  inspectWorkbookPackage,
  type WorkbookFileInspection,
} from '../../../../packages/core/src/store/file/file-inventory.ts';
import { workbookFromTemplate } from '../../../../packages/core/src/store/file/new-workbook.ts';
import { checkOutput } from '../../../../packages/core/src/store/file/openable-output.ts';
import { readXlsx, type XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { readZip } from '../../../../packages/ooxml-core/src/zip.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import type { SubjectState } from '../../action-inventory/index.ts';
import { customXmlBook, entryCount, hiddenBook, plainBook, template } from './fixtures.ts';
import { installOnSpy, installStoreSpy, recordedSchedule, type StoreSpy } from './spies.ts';
import {
  memoryDestination,
  saveScenario,
  SAVE_SCENARIO,
  type Faults,
  type Observed,
} from './save-cases.ts';
import * as S from './subjects.ts';
import { EVENT_SCENARIO, eventChecks, eventInputs, eventScenario } from './event-cases.ts';

export type { Faults } from './save-cases.ts';

/** One executed check: the subject sites and states that it observes, and its expected outcome. */
export interface FileCheck {
  readonly check: string;
  readonly scenario: string;
  readonly subjects: readonly (readonly [string, SubjectState])[];
  readonly expected: unknown;
}

// The font package is a dependency of the core package: resolve it from there.
const fontsDir = join(
  dirname(
    Bun.resolveSync(
      '@docx-editor.dev/fonts/package.json',
      join(import.meta.dir, '../../../../packages/core/src')
    )
  ),
  'assets'
);
let fonts: FontSource[] | null = null;
/** The packaged substitute face, read once. */
export function substituteFonts(): FontSource[] {
  fonts ??= [
    {
      family: 'Carlito',
      bold: false,
      italic: false,
      bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
      origin: 'substitute',
    },
  ];
  return fonts;
}

/** A mounted editor in its own happy-dom window. `close` destroys it and closes the window. */
async function withEditor<T>(run: (editor: XlsxEditorInstance) => Promise<T>): Promise<T> {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: substituteFonts() });
  try {
    editor.attach(host);
    return await run(editor);
  } finally {
    editor.destroy();
    await win.happyDOM.close();
  }
}

const shownStore = (editor: XlsxEditorInstance) => editingOf(editor)?.target?.store ?? null;
const clear = (
  store: { transact: (ops: never[], o: object) => { ok: boolean } } | null,
  ref: string
) =>
  store?.transact([{ op: 'clearValues', sheet: 'S', ref } as never], { origin: 'system' }).ok ??
  false;

// ------------------------------------------------------------------ file session listeners

const SESSION_SCENARIO = 'session';

/**
 * One editor and one file session with recovery autosave on a recorded schedule. Another caller
 * loads while nothing is bound (inactive), the session opens and saves (active), another caller
 * loads (the binding ends), the session opens a new document and saves (reopened), and the
 * session closes, also during an open (disposed).
 */
async function sessionScenario(f: Faults): Promise<Observed> {
  const books = [plainBook(1), plainBook(2), plainBook(3), plainBook(4), plainBook(6)];
  const [a, b, c, d, e] = books as [Uint8Array, Uint8Array, Uint8Array, Uint8Array, Uint8Array];
  const out: Observed = {};
  const spy = installStoreSpy(f.leakStoreListener);
  try {
    await withEditor(async (editor) => {
      const on = installOnSpy(editor, f.leakEditorListener);
      const timer = recordedSchedule();
      const session = createWorkbookFileSession(editor, {
        id: 'files',
        recovery: { store: memoryRecoveryStore(), maxCopies: 4, maxBytes: 1 << 20 },
        autosave: { mode: 'recovery', delayMs: 60_000, schedule: timer.schedule },
      });
      let notes = 0;
      session.subscribe(() => (notes += 1));
      if (f.duplicateSessionListener) session.subscribe(() => (notes += 1));
      const created = on.live;

      // Inactive: another caller loads while the session binds nothing.
      on.resetPeak();
      let n = notes;
      await editor.load(a);
      out['files.session.on-load.inactive'] = {
        created,
        live: on.live,
        notes: notes - n,
        detached: session.state().detached,
        save: session.state().save,
      };
      out['files.session.on-open.inactive'] = { peak: on.peak, live: on.live };

      // Active: the session opens, edits arm autosave, a save publishes, another load detaches.
      const destB = memoryDestination(b);
      on.resetPeak();
      const opened = await session.open(b, { destination: destB.destination, version: 'v1' });
      flushEditor(editor);
      const storeB = shownStore(editor);
      out['files.session.on-open.active'] = { ok: opened.ok, peak: on.peak, live: on.live };
      let arms = timer.arms;
      const edited = editor.enterValue('7').ok;
      out['files.session.store.active'] = {
        live: spy.live(storeB),
        edited,
        arms: timer.arms - arms,
      };
      n = notes;
      const saved = await session.save();
      out['files.session.saves.active'] = {
        ok: saved.ok,
        notes: notes - n,
        savedRevision: session.state().save?.savedRevision ?? null,
        writes: destB.writes,
      };
      n = notes;
      const cancels = timer.cancels;
      await editor.load(c);
      out['files.session.on-load.active'] = {
        live: on.live,
        notes: notes - n,
        detached: session.state().detached,
        save: session.state().save,
        code: (await session.save()).ok === false ? 'refused' : 'saved',
      };
      arms = timer.arms;
      n = notes;
      const cleared = clear(storeB as never, 'A1');
      out['files.session.store.inactive'] = {
        live: spy.live(storeB),
        cleared,
        arms: timer.arms - arms,
      };
      out['files.session.saves.inactive'] = {
        notes: notes - n,
        save: session.state().save,
        cancels: timer.cancels - cancels,
      };

      // Reopened: a new document binds once more, with one listener of each kind.
      const destD = memoryDestination(null);
      on.resetPeak();
      const reopened = await session.open(d, { destination: destD.destination });
      flushEditor(editor);
      const storeD = shownStore(editor);
      out['files.session.on-open.reopened'] = { ok: reopened.ok, peak: on.peak, live: on.live };
      arms = timer.arms;
      const editedD = editor.enterValue('8').ok;
      out['files.session.store.reopened'] = {
        live: spy.live(storeD),
        old: spy.live(storeB),
        edited: editedD,
        arms: timer.arms - arms,
      };
      n = notes;
      const savedD = await session.save();
      out['files.session.saves.reopened'] = {
        ok: savedD.ok,
        notes: notes - n,
        savedRevision: session.state().save?.savedRevision ?? null,
        writes: destD.writes,
      };
      n = notes;
      await editor.load(e);
      out['files.session.on-load.reopened'] = {
        live: on.live,
        notes: notes - n,
        detached: session.state().detached,
      };

      // Disposed: close a bound session, then close a second session during its open.
      const last = await session.open(a);
      flushEditor(editor);
      const storeA = shownStore(editor);
      n = notes;
      session.close();
      const closeNotes = notes - n;
      arms = timer.arms;
      const editedA = editor.enterValue('9').ok;
      out['files.session.store.disposed'] = {
        open: last.ok,
        live: spy.live(storeA),
        edited: editedA,
        arms: timer.arms - arms,
      };
      n = notes;
      const refused = await session.save();
      out['files.session.saves.disposed'] = {
        closeNotes,
        code: refused.ok ? 'saved' : refused.code,
        notes: notes - n,
        save: session.state().save,
      };
      n = notes;
      await editor.load(b);
      out['files.session.on-load.disposed'] = {
        live: on.live,
        notes: notes - n,
        detached: session.state().detached,
      };
      const second = createWorkbookFileSession(editor);
      const pending = second.open(c);
      const during = on.live;
      second.close();
      const afterClose = on.live;
      const result = await pending;
      out['files.session.on-open.disposed'] = {
        during,
        afterClose,
        code: result.ok ? 'opened' : result.code,
        live: on.live,
      };
      on.restore();
    });
  } finally {
    spy.restore();
  }
  return out;
}

// ------------------------------------------------------------------ editor load listener

const LOAD_SCENARIO = 'load';

/** One editor: a direct change of the shown store reaches it; another store's never does. */
async function loadScenario(f: Faults): Promise<Observed> {
  const [a, b] = [plainBook(1), plainBook(2)];
  const out: Observed = {};
  const spy: StoreSpy = installStoreSpy(f.leakStoreListener);
  try {
    let storeA2: ReturnType<typeof shownStore> = null;
    let notes = 0;
    await withEditor(async (editor) => {
      editor.subscribe(() => (notes += 1));
      await editor.load(a);
      flushEditor(editor);
      const storeA = shownStore(editor);
      let n = notes;
      const clearedA = clear(storeA as never, 'A1');
      out['files.load.store.active'] = {
        live: spy.live(storeA),
        cleared: clearedA,
        revision: editor.snapshot().revision,
        notes: notes - n,
      };
      await editor.load(b);
      flushEditor(editor);
      const storeB = shownStore(editor);
      n = notes;
      const clearedOld = clear(storeA as never, 'B1');
      out['files.load.store.inactive'] = {
        live: spy.live(storeA),
        shown: spy.live(storeB),
        cleared: clearedOld,
        revision: editor.snapshot().revision,
        notes: notes - n,
      };
      await editor.load(a);
      flushEditor(editor);
      storeA2 = shownStore(editor);
      n = notes;
      const clearedA2 = clear(storeA2 as never, 'A1');
      out['files.load.store.reopened'] = {
        live: spy.live(storeA2),
        old: spy.live(storeA) + spy.live(storeB),
        distinct: storeA2 !== storeA,
        cleared: clearedA2,
        revision: editor.snapshot().revision,
        notes: notes - n,
      };
    });
    // `withEditor` destroyed the editor.
    const n = notes;
    const clearedAfter = clear(storeA2 as never, 'B1');
    out['files.load.store.disposed'] = {
      live: spy.live(storeA2),
      cleared: clearedAfter,
      notes: notes - n,
    };
    // The direct load of another editor: a workbook opens; then bytes that are no package fail,
    // and the failed load closes the open workbook (`Editor.load` keeps nothing).
    await withEditor(async (editor) => {
      const opened = await editor.load(a);
      const store = shownStore(editor);
      out['files.load.route.opened'] = {
        status: opened.status,
        revision: opened.revision,
        failure: opened.failure,
        live: spy.live(store),
      };
      const failed = await editor.load(new TextEncoder().encode('a,b'));
      out['files.load.route.refused'] = {
        status: failed.status,
        code: failed.failure?.code ?? null,
        live: spy.live(store),
        shown: shownStore(editor) === null,
      };
    });
  } finally {
    spy.restore();
  }
  return out;
}

// ------------------------------------------------------------------ inventory of an open

const INDEX_SCENARIO = 'session-index';

const inventoryCode = (r: WorkbookFileInspection | { ok: false; code: string; detail?: string }) =>
  r.ok
    ? {
        ok: true,
        variant: r.variant,
        features: r.features.map((x) => [x.feature, x.handling, x.count]),
        parts: r.parts,
        kept: r.partsKeptAsBytes,
        saveRefusal: r.saveRefusal,
      }
    : { ok: false, code: r.code, detail: r.detail ?? null };

/** A session opens a file with kept content, and a workbook from a macro-enabled template. */
async function indexScenario(): Promise<Observed> {
  const out: Observed = {};
  await withEditor(async (editor) => {
    const session = createWorkbookFileSession(editor);
    const opened = await session.open(customXmlBook());
    out['files.session.index.custom-xml'] = opened.ok
      ? inventoryCode(opened.inventory)
      : { ok: false, code: opened.code };
    const made = await session.openFromTemplate(template({ macro: true }));
    out['files.session.index.macro-template'] = made.ok
      ? inventoryCode(made.inventory)
      : { ok: false, code: made.code };
    session.close();
  });
  return out;
}

// ------------------------------------------------------------------ file inventory

const INVENTORY_SCENARIO = 'inventory';

/** `pkg` without its package relationships: no relationship names a Workbook part. */
function withoutWorkbook(pkg: XlsxPackage): XlsxPackage {
  const parts = new Map(pkg.parts);
  for (const name of [...parts.keys()])
    if (name.toLowerCase() === '/_rels/.rels') parts.delete(name);
  return { parts };
}

function inventoryScenario(): Observed {
  const read = readXlsx(customXmlBook());
  if (!read.ok) throw new Error('the generated workbook does not open');
  return {
    'files.inventory.file.custom-xml': inventoryCode(inspectWorkbookFile(customXmlBook())),
    'files.inventory.file.macro-template': inventoryCode(
      inspectWorkbookFile(template({ macro: true }))
    ),
    'files.inventory.package.custom-xml': inventoryCode(inspectWorkbookPackage(read.pkg)),
    'files.inventory.package.no-workbook': inventoryCode(
      inspectWorkbookPackage(withoutWorkbook(read.pkg))
    ),
    'files.output.opens': checkOutput(plainBook(1)),
    'files.output.no-visible-worksheet': checkOutput(hiddenBook()),
  };
}

// ------------------------------------------------------------------ new workbook from a template

const TEMPLATE_SCENARIO = 'template';

const sheetText = (bytes: Uint8Array) => {
  const zip = readZip(bytes);
  const data = zip.ok ? zip.entries.get('/xl/worksheets/sheet1.xml') : undefined;
  return data ? new TextDecoder().decode(data) : '';
};

function templateScenario(): Observed {
  const index = sheetIndexTestRecorder();
  const out: Observed = {};
  const source = template();
  index.reset();
  const made = workbookFromTemplate(source, [{ sheet: 'S', ref: 'A1' }]);
  const builds = index.builds;
  out['files.template.reset'] = made.ok
    ? {
        ok: true,
        resetRanges: made.resetRanges,
        variant: inventoryCode(inspectWorkbookFile(made.bytes)),
        input: sheetText(made.bytes).includes('<v>5</v>'),
        kept: sheetText(made.bytes).includes('<v>2</v>'),
        sourceKept: sheetText(source) === sheetText(template()),
        indexed: builds > 0,
      }
    : { ok: false, code: made.code };
  index.reset();
  const formula = workbookFromTemplate(template({ formula: true }), [{ sheet: 'S', ref: 'A1:B1' }]);
  out['files.template.reset-formula'] = formula.ok
    ? { ok: true }
    : { ok: false, code: formula.code, detail: formula.detail ?? null, indexed: index.builds > 0 };
  const workbook = workbookFromTemplate(plainBook(1));
  out['files.template.not-template'] = workbook.ok
    ? { ok: true }
    : { ok: false, code: workbook.code, detail: workbook.detail ?? null };
  const macro = workbookFromTemplate(template({ macro: true }), []);
  out['files.template.macro'] = macro.ok
    ? {
        ok: true,
        resetRanges: macro.resetRanges,
        variant: inventoryCode(inspectWorkbookFile(macro.bytes)),
      }
    : { ok: false, code: macro.code };
  return out;
}

// ------------------------------------------------------------------ the table

const LIFE = ['active', 'inactive', 'reopened', 'disposed'] as const;
const life = (
  prefix: string,
  scenario: string,
  subject: string,
  expected: Record<(typeof LIFE)[number], unknown>
): FileCheck[] =>
  LIFE.map((state) => ({
    check: `${prefix}.${state}`,
    scenario,
    subjects: [[subject, state]],
    expected: expected[state],
  }));

// The read keeps each XML part that the engine does not model as bytes (`readXlsx`): the Custom
// XML Data Storage part is the one such part.
const CUSTOM_XML = (parts: number) => ({
  ok: true,
  variant: 'workbook',
  features: [['custom-xml', 'inert', 1]],
  parts,
  kept: 1,
  saveRefusal: null,
});
const MACRO_TEMPLATE = (variant: string, parts: number) => ({
  ok: true,
  variant,
  features: [],
  parts,
  kept: 0,
  saveRefusal: null,
});
const RESET_SITES = [S.RESETS_SHEET, S.RESETS_BOOK, S.TEMPLATE_SHEET, S.TEMPLATE_RESETS_BOOK];
const active = (ids: readonly string[]) => ids.map((id) => [id, 'active'] as const);

/**
 * The fixed checks with their expected outcomes. The part counts are the ZIP entries of the
 * generated bytes, counted apart from the inventory. Exported for the tests.
 */
export function coreChecks(): FileCheck[] {
  const xmlParts = entryCount(customXmlBook());
  const macroParts = entryCount(template({ macro: true }));
  const none = null;
  return [
    ...eventChecks(),
    ...life('files.session.on-load', SESSION_SCENARIO, S.SESSION_ON_LOAD, {
      inactive: { created: 1, live: 1, notes: 0, detached: false, save: none },
      active: { live: 1, notes: 1, detached: true, save: none, code: 'refused' },
      reopened: { live: 1, notes: 1, detached: true },
      disposed: { live: 0, notes: 0, detached: false },
    }),
    ...life('files.session.on-open', SESSION_SCENARIO, S.SESSION_ON_OPEN, {
      inactive: { peak: 1, live: 1 },
      active: { ok: true, peak: 2, live: 1 },
      reopened: { ok: true, peak: 2, live: 1 },
      disposed: { during: 2, afterClose: 1, code: 'session-closed', live: 0 },
    }),
    ...life('files.session.store', SESSION_SCENARIO, S.SESSION_STORE, {
      // The editor and the save source of the binding each hold one listener of the store.
      active: { live: 2, edited: true, arms: 1 },
      inactive: { live: 0, cleared: true, arms: 0 },
      reopened: { live: 2, old: 0, edited: true, arms: 1 },
      disposed: { open: true, live: 1, edited: true, arms: 0 },
    }),
    ...life('files.session.saves', SESSION_SCENARIO, S.SESSION_SAVES, {
      // A save sets `saving`, the saved revision, and `saving` again: three notes.
      active: { ok: true, notes: 3, savedRevision: 1, writes: 1 },
      inactive: { notes: 0, save: none, cancels: 1 },
      reopened: { ok: true, notes: 3, savedRevision: 1, writes: 1 },
      disposed: { closeNotes: 1, code: 'session-closed', notes: 0, save: none },
    }),
    ...life('files.load.store', LOAD_SCENARIO, S.LOAD_STORE, {
      active: { live: 1, cleared: true, revision: 1, notes: 1 },
      inactive: { live: 0, shown: 1, cleared: true, revision: 0, notes: 0 },
      reopened: { live: 1, old: 0, distinct: true, cleared: true, revision: 1, notes: 1 },
      disposed: { live: 0, cleared: true, notes: 0 },
    }),
    {
      check: 'files.load.route.opened',
      scenario: LOAD_SCENARIO,
      subjects: [[S.EDITOR_LOAD, 'editable']],
      expected: { status: 'ready', revision: 0, failure: null, live: 1 },
    },
    {
      check: 'files.load.route.refused',
      scenario: LOAD_SCENARIO,
      subjects: [[S.EDITOR_LOAD, 'editable']],
      expected: { status: 'failed', code: 'package', live: 0, shown: true },
    },
    {
      check: 'files.output.opens',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.OUTPUT_CHECK]),
      expected: { ok: true, parts: entryCount(plainBook(1)) },
    },
    {
      check: 'files.output.no-visible-worksheet',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.OUTPUT_CHECK]),
      expected: { ok: false, reason: 'no-visible-worksheet' },
    },
    {
      check: 'files.session.index.custom-xml',
      scenario: INDEX_SCENARIO,
      subjects: active([S.SESSION_INDEX]),
      expected: CUSTOM_XML(xmlParts),
    },
    {
      check: 'files.session.index.macro-template',
      scenario: INDEX_SCENARIO,
      subjects: active([S.SESSION_INDEX]),
      expected: MACRO_TEMPLATE('macroWorkbook', macroParts),
    },
    {
      check: 'files.inventory.file.custom-xml',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.INSPECT_FILE, S.INVENTORY_OF]),
      expected: CUSTOM_XML(xmlParts),
    },
    {
      check: 'files.inventory.file.macro-template',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.INSPECT_FILE, S.INVENTORY_OF]),
      expected: MACRO_TEMPLATE('macroTemplate', macroParts),
    },
    {
      check: 'files.inventory.package.custom-xml',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.INSPECT_PACKAGE, S.INVENTORY_OF]),
      expected: CUSTOM_XML(xmlParts),
    },
    {
      check: 'files.inventory.package.no-workbook',
      scenario: INVENTORY_SCENARIO,
      subjects: active([S.INSPECT_PACKAGE, S.INVENTORY_OF]),
      expected: { ok: false, code: 'not-a-workbook', detail: 'no workbook part' },
    },
    {
      check: 'files.template.reset',
      scenario: TEMPLATE_SCENARIO,
      subjects: active([S.TEMPLATE_BOOK, ...RESET_SITES]),
      expected: {
        ok: true,
        resetRanges: 1,
        variant: MACRO_TEMPLATE('workbook', entryCount(template())),
        input: false,
        kept: true,
        sourceKept: true,
        indexed: true,
      },
    },
    {
      check: 'files.template.reset-formula',
      scenario: TEMPLATE_SCENARIO,
      subjects: active([S.TEMPLATE_BOOK, ...RESET_SITES]),
      expected: { ok: false, code: 'reset-formula', detail: 'S!B1', indexed: true },
    },
    {
      check: 'files.template.not-template',
      scenario: TEMPLATE_SCENARIO,
      subjects: active([S.TEMPLATE_BOOK]),
      expected: {
        ok: false,
        code: 'not-a-template',
        detail: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      },
    },
    {
      check: 'files.template.macro',
      scenario: TEMPLATE_SCENARIO,
      subjects: active([S.TEMPLATE_BOOK, S.RESETS_BOOK, S.TEMPLATE_RESETS_BOOK]),
      expected: {
        ok: true,
        resetRanges: 0,
        variant: MACRO_TEMPLATE('macroWorkbook', macroParts),
      },
    },
    ...life('files.save-source', SAVE_SCENARIO, S.SAVE_SOURCE, {
      active: { live: 1, arms: 1, autosave: 'on' },
      inactive: { ran: true, live: 1, arms: 0, autosave: 'paused', writes: 0 },
      // `resumeAutosave` arms once, and the change arms once more.
      reopened: { live: 1, arms: 2, autosave: 'on' },
      disposed: { live: 0, arms: 0, cancels: 1, closed: true },
    }),
    {
      check: 'files.save-close.active',
      scenario: SAVE_SCENARIO,
      subjects: [[S.SAVE_CLOSE, 'active']],
      // Before the close, the session holds the running save's staged bytes, the copy that the
      // running write gave the destination (a session with recovery copies gives it its own
      // copy), and the waiting request's bytes; the close drops the waiting one; after the
      // write, none.
      expected: {
        first: 'saved',
        waiting: 'session-closed',
        handles: [3, 2, 0],
        retained: 0,
        exact: true,
        live: 0,
        cancels: 1,
        closed: true,
        autosave: 'paused',
        writes: 1,
      },
    },
    {
      check: 'files.save-close.disposed',
      scenario: SAVE_SCENARIO,
      subjects: [[S.SAVE_CLOSE, 'disposed']],
      expected: { notes: 0, cancels: 0, code: 'session-closed', writes: 1, live: 0 },
    },
  ];
}

/** The fixture bytes of each scenario, for the input digests. */
export function scenarioInputs(scenario: string): Uint8Array[] {
  switch (scenario) {
    case EVENT_SCENARIO:
      return eventInputs();
    case SESSION_SCENARIO:
      return [plainBook(1), plainBook(2), plainBook(3), plainBook(4), plainBook(6)];
    case LOAD_SCENARIO:
      return [plainBook(1), plainBook(2)];
    case INDEX_SCENARIO:
      return [customXmlBook(), template({ macro: true })];
    case INVENTORY_SCENARIO:
      return [customXmlBook(), template({ macro: true }), plainBook(1), hiddenBook()];
    case TEMPLATE_SCENARIO:
      return [template(), template({ formula: true }), plainBook(1), template({ macro: true })];
    case SAVE_SCENARIO:
      return [plainBook(1), plainBook(2)];
    default:
      return [];
  }
}

/** Run one scenario with `faults`. A throw gives no observations: every check of it fails. */
export async function runScenario(scenario: string, faults: Faults = {}): Promise<Observed> {
  try {
    switch (scenario) {
      case EVENT_SCENARIO:
        return await withEditor((editor) => eventScenario(editor, substituteFonts(), faults));
      case SESSION_SCENARIO:
        return await sessionScenario(faults);
      case LOAD_SCENARIO:
        return await loadScenario(faults);
      case INDEX_SCENARIO:
        return await indexScenario();
      case INVENTORY_SCENARIO:
        return inventoryScenario();
      case TEMPLATE_SCENARIO:
        return templateScenario();
      case SAVE_SCENARIO:
        return await saveScenario(faults);
      default:
        return {};
    }
  } catch {
    return {};
  }
}

/** The scenarios, in run order. */
export const CORE_SCENARIOS = [
  EVENT_SCENARIO,
  INVENTORY_SCENARIO,
  TEMPLATE_SCENARIO,
  SAVE_SCENARIO,
  LOAD_SCENARIO,
  INDEX_SCENARIO,
  SESSION_SCENARIO,
] as const;

/**
 * The harness faults, each with the scenario it runs in and the checks whose outcome it must
 * change. A control that leaves any of them at the expected outcome is undetected.
 */
export const CORE_CONTROLS: readonly {
  readonly id: string;
  readonly scenario: string;
  readonly faults: Faults;
  readonly detects: readonly string[];
}[] = [
  {
    id: 'files.control.event-unsubscribe',
    scenario: EVENT_SCENARIO,
    faults: { leakEditorListener: true },
    detects: ['files.event.inactive', 'files.event.reopened'],
  },
  {
    id: 'files.control.event-no-commit',
    scenario: EVENT_SCENARIO,
    faults: { skipListenerCommit: true },
    detects: ['files.event.active', 'files.event.reopened'],
  },
  {
    id: 'files.control.event-no-destroy',
    scenario: EVENT_SCENARIO,
    faults: { skipListenerDestroy: true },
    detects: ['files.event.disposed'],
  },
  {
    id: 'files.control.session-editor-listener-leak',
    scenario: SESSION_SCENARIO,
    faults: { leakEditorListener: true },
    detects: ['files.session.on-load.disposed', 'files.session.on-open.active'],
  },
  {
    id: 'files.control.session-store-listener-leak',
    scenario: SESSION_SCENARIO,
    faults: { leakStoreListener: true },
    detects: ['files.session.store.inactive', 'files.session.store.disposed'],
  },
  {
    id: 'files.control.session-listener-duplicate',
    scenario: SESSION_SCENARIO,
    faults: { duplicateSessionListener: true },
    detects: ['files.session.saves.reopened', 'files.session.on-load.active'],
  },
  {
    id: 'files.control.load-store-listener-leak',
    scenario: LOAD_SCENARIO,
    faults: { leakStoreListener: true },
    detects: ['files.load.store.inactive', 'files.load.store.disposed'],
  },
  {
    id: 'files.control.save-source-deaf',
    scenario: SAVE_SCENARIO,
    faults: { deafSource: true },
    detects: ['files.save-source.active', 'files.save-source.reopened'],
  },
  {
    id: 'files.control.save-source-leak',
    scenario: SAVE_SCENARIO,
    faults: { leakSourceListener: true },
    detects: ['files.save-source.disposed', 'files.save-close.active'],
  },
  {
    id: 'files.control.save-source-deferred-bytes',
    scenario: SAVE_SCENARIO,
    faults: { deferredBytes: true },
    detects: ['files.save-close.active'],
  },
];
