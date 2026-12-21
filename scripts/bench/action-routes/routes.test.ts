// Unit checks of the route suite's pure parts: the independent byte reader, the outcome rules,
// the expectation table and the argument parser. The browser run itself is `run.ts`.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { buildXlsx, c, row } from '../../fixtures/builder.ts';
import {
  CONTROL_CASES,
  ROUTE_CASES,
  ROUTE_STATES,
  detectedOutcome,
  expectedOutcome,
  pressOf,
  setupOf,
} from './cases.ts';
import { readCaller, readWork, rowFaults } from './consistency.ts';
import { ROUTE_CELLS, SETUP_EDITS, SETUP_VALUE, setupToken } from './inputs.ts';
import { readAllCells, readCells, type CellFacts } from './inspect.ts';
import { parseOptions } from './run.ts';
import type { CallerState, ListenerWork } from './types.ts';
import {
  outcomeOf,
  restoreFault,
  setupFault,
  type Observation,
  type SheetCells,
} from './verdict.ts';
import { inputDigest, routeInput, routeInputDigest, routeWorkbook } from './workbooks.ts';

const plain: CellFacts = { value: '41', xf: 0, bold: false, italic: false };
const bold: CellFacts = { ...plain, xf: 2, bold: true };
const italic: CellFacts = { ...plain, xf: 2, italic: true };

const base: Observation = {
  intent: 'toggle-bold',
  slot: null,
  revisionBefore: 0,
  revisionAfter: 1,
  refusal: null,
  editing: false,
  requests: 0,
  offline: false,
  before: plain,
  after: bold,
  afterRevision: 1,
  untouched: true,
  reference: null,
  delivered: null,
};

describe('readCells', () => {
  test('reads the generated workbook', () => {
    const facts = readCells(routeWorkbook('plain'), ['A1', 'B1', 'C9']);
    expect(facts.ok).toBe(true);
    if (!facts.ok) return;
    expect(facts.cells.get('A1')).toEqual({ value: '41', xf: 0, bold: false, italic: false });
    expect(facts.cells.get('B1')).toEqual({ value: '7', xf: 1, bold: false, italic: false });
    expect(facts.cells.get('C9')).toEqual({ value: null, xf: 0, bold: false, italic: false });
  });

  test('a self-closing format item never runs into the next item', () => {
    // xf 0 closes itself, xf 1 has a child, xf 2 names the bold font. A greedy attribute match
    // made xf 0 swallow xf 1, so xf 2 read the wrong font.
    const bytes = buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1, { s: 2 }), c('B1', 2, { s: 3 })]) }],
      styles: {
        fonts: [
          '<font><b/><sz val="11"/><name val="Carlito"/></font>',
          '<font><i val="1"/></font>',
        ],
        cellXfs: [
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
          '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>',
          '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>',
        ],
      },
    });
    const facts = readCells(bytes, ['A1', 'B1']);
    expect(facts.ok).toBe(true);
    if (!facts.ok) return;
    expect(facts.cells.get('A1')).toMatchObject({ xf: 2, bold: true, italic: false });
    expect(facts.cells.get('B1')).toMatchObject({ xf: 3, bold: false, italic: true });
  });

  test('a false boolean property is not set', () => {
    const bytes = buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1, { s: 1 })]) }],
      styles: {
        fonts: ['<font><b val="0"/><i val="false"/></font>'],
        cellXfs: ['<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>'],
      },
    });
    const facts = readCells(bytes, ['A1']);
    expect(facts.ok && facts.cells.get('A1')).toMatchObject({ bold: false, italic: false });
  });

  test('refuses bytes that are not a package', () => {
    expect(readCells(new Uint8Array([1, 2, 3]), ['A1'])).toEqual({ ok: false, reason: 'not-zip' });
  });
});

describe('outcomeOf', () => {
  test('a toggled weight with one revision step is applied', () => {
    expect(outcomeOf(base)).toBe('applied');
  });
  test('another property is a wrong change', () => {
    expect(outcomeOf({ ...base, after: italic })).toBe('wrong-change');
  });
  test('two revision steps for one input are a duplicate', () => {
    expect(outcomeOf({ ...base, revisionAfter: 2, afterRevision: 2, after: plain })).toBe(
      'duplicate'
    );
  });
  test('evidence of an older revision is stale', () => {
    expect(outcomeOf({ ...base, after: plain, afterRevision: 0 })).toBe('stale');
  });
  test('an open cell editor comes before the revision', () => {
    expect(outcomeOf({ ...base, editing: true })).toBe('edit-opened');
  });
  test('the slot evidence comes first', () => {
    const slot = { count: 1, visible: true, enabled: true };
    expect(outcomeOf({ ...base, slot: { ...slot, count: 0 } })).toBe('absent');
    expect(outcomeOf({ ...base, slot: { ...slot, count: 2 } })).toBe('slot-count:2');
    expect(outcomeOf({ ...base, slot: { ...slot, visible: false } })).toBe('hidden');
    expect(outcomeOf({ ...base, slot })).toBe('applied');
  });
  test('no revision step: disabled, refused or no effect', () => {
    const still = { ...base, revisionAfter: 0, afterRevision: 0, after: plain };
    const slot = { count: 1, visible: true, enabled: false };
    expect(outcomeOf({ ...still, slot })).toBe('disabled');
    expect(outcomeOf({ ...still, refusal: 'view-mode' })).toBe('refused:view-mode');
    expect(outcomeOf(still)).toBe('no-effect');
    expect(outcomeOf({ ...still, after: bold })).toBe('wrong-change');
  });
  test('a request while offline fails the dispatch', () => {
    expect(outcomeOf({ ...base, offline: true, requests: 1 })).toBe('unexpected-requests');
    expect(outcomeOf({ ...base, offline: false, requests: 1 })).toBe('applied');
  });
  test('another cell that changed is a wrong change', () => {
    expect(outcomeOf({ ...base, untouched: false })).toBe('wrong-change');
  });
  test('a history step that leaves the target as it was is a wrong change', () => {
    // An unrelated revision step, with the target and the reference all equal.
    for (const intent of ['undo', 'redo'] as const)
      expect(outcomeOf({ ...base, intent, before: plain, after: plain, reference: plain })).toBe(
        'wrong-change'
      );
  });
  test('undo and redo compare with the reference', () => {
    const undo = { ...base, intent: 'undo' as const, before: bold, after: plain };
    expect(outcomeOf({ ...undo, reference: plain })).toBe('reverted');
    expect(outcomeOf({ ...undo, reference: bold })).toBe('wrong-change');
    expect(outcomeOf({ ...undo, reference: null })).toBe('wrong-change');
    const redo = { ...base, intent: 'redo' as const, reference: bold };
    expect(outcomeOf(redo)).toBe('reapplied');
  });
  test('a save delivers bytes at the current revision', () => {
    const save = {
      ...base,
      intent: 'save' as const,
      revisionBefore: 1,
      revisionAfter: 1,
      afterRevision: 1,
      before: bold,
      after: bold,
    };
    expect(outcomeOf({ ...save, delivered: { cell: bold, revision: 1 } })).toBe('saved');
    expect(outcomeOf({ ...save, delivered: { cell: bold, revision: 0 } })).toBe('stale');
    expect(outcomeOf({ ...save, delivered: { cell: plain, revision: 1 } })).toBe('wrong-change');
    expect(outcomeOf(save)).toBe('no-effect');
    expect(outcomeOf({ ...save, refusal: 'save-failed' })).toBe('refused:save-failed');
  });
});

describe('the expectation table', () => {
  test('every state and case has an expectation', () => {
    for (const state of ROUTE_STATES)
      for (const c of ROUTE_CASES) expect(expectedOutcome(state, c)).toMatch(/^[a-z:-]+$/);
  });
  test('read-only disables slots and refuses keys of edits, and keeps save', () => {
    const byCheck = new Map(ROUTE_CASES.map((c) => [c.check, expectedOutcome('read-only', c)]));
    expect(byCheck.get('route.bold.toolbar')).toBe('disabled');
    expect(byCheck.get('route.undo.key')).toBe('refused:view-mode');
    expect(byCheck.get('route.save.key')).toBe('saved');
  });
  test('protection refuses bold and keeps history on the unlocked cell', () => {
    const byCheck = new Map(ROUTE_CASES.map((c) => [c.check, expectedOutcome('protected', c)]));
    expect(byCheck.get('route.bold.key')).toBe('refused:locked');
    expect(byCheck.get('route.undo.toolbar')).toBe('reverted');
    const undo = ROUTE_CASES.find((c) => c.check === 'route.undo.toolbar')!;
    expect(setupOf('protected', undo)).toEqual({ setup: SETUP_EDITS['value-b1'], target: 'B1' });
    expect(setupOf('editable', undo)).toEqual({ setup: SETUP_EDITS['bold-a1'], target: 'A1' });
  });
  test('each control states the correct outcome, names its fault and its exact code', () => {
    expect(new Set(CONTROL_CASES.map((c) => c.control)).size).toBe(CONTROL_CASES.length);
    for (const c of CONTROL_CASES) {
      expect(expectedOutcome('editable', c)).toBe('applied');
      const code = detectedOutcome(c);
      expect(code).toMatch(/^[a-z-]+$/);
      expect(code).not.toBe('applied');
    }
    for (const c of ROUTE_CASES) expect(detectedOutcome(c)).toBeNull();
  });
  test('the bold toolbar route and key route are separate checks', () => {
    const bold = ROUTE_CASES.filter((c) => c.intent === 'toggle-bold');
    expect(bold.map((c) => c.source).sort()).toEqual(['key', 'toolbar']);
  });
});

describe('inputs and arguments', () => {
  test('a build gives the same bytes and digest', () => {
    const a = routeWorkbook('protected');
    expect(a).toEqual(routeWorkbook('protected'));
    expect(inputDigest(a, ['x'])).toBe(inputDigest(routeWorkbook('protected'), ['x']));
    expect(inputDigest(a, ['x'])).not.toBe(inputDigest(a, ['y']));
    expect(inputDigest(a, ['ab', 'c'])).not.toBe(inputDigest(a, ['a', 'bc']));
  });
  test('parseOptions takes the documented flags', () => {
    expect(parseOptions(['--json', '--adapter', 'vue', '--state', 'protected'])).toEqual({
      json: true,
      controls: true,
      adapters: ['vue'],
      states: ['protected'],
    });
  });
  test('parseOptions rejects unknown and repeated flags and values', () => {
    expect(() => parseOptions(['--all'])).toThrow('unknown argument');
    expect(() => parseOptions(['--json', '--json'])).toThrow('repeated flag');
    expect(() => parseOptions(['--adapter', 'angular'])).toThrow('--adapter');
    expect(() => parseOptions(['--state'])).toThrow('--state');
  });
});

describe('the pressed chord and the input digest', () => {
  test('pressOf maps Mod to the platform modifier and keeps the rest', () => {
    expect(pressOf('Mod+b')).toBe('Control+b');
    expect(pressOf('Mod+Shift+z')).toBe('Control+Shift+z');
    expect(pressOf('Mod+Alt+b')).toBe('Control+Alt+b');
    for (const bad of ['b', 'Mod+B', 'Shift+Mod+z', 'Mod+Mod+z', 'Mod+Meta+z', 'Mod+F2', 'Alt+b'])
      expect(() => pressOf(bad)).toThrow();
  });

  test('every key case presses the chord that its binding names', () => {
    for (const c of [...ROUTE_CASES, ...CONTROL_CASES]) {
      if (c.source === 'key') expect(c.press).toBe(pressOf(c.binding));
      else expect(c.press).toBeUndefined();
      for (const state of ROUTE_STATES) {
        const input = routeInput(state, c);
        expect(input.press).toBe(c.source === 'key' ? pressOf(c.binding) : null);
        expect(input.tokens).toContain(input.press ?? '-');
      }
    }
  });

  test('a case that presses another chord than its binding cannot run', () => {
    const alt = ROUTE_CASES.find((c) => c.check === 'route.redo.key-alt')!;
    expect(() => routeInput('editable', { ...alt, press: 'Control+y' })).toThrow('another chord');
    const bold = ROUTE_CASES.find((c) => c.check === 'route.bold.toolbar')!;
    expect(() => routeInput('editable', { ...bold, press: 'Control+b' })).toThrow('names a chord');
  });

  test('a changed binding, chord, state or fault changes the digest', () => {
    const redo = ROUTE_CASES.find((c) => c.check === 'route.redo.key')!;
    const alt = ROUTE_CASES.find((c) => c.check === 'route.redo.key-alt')!;
    const base = routeInputDigest('editable', alt);
    expect(routeInputDigest('editable', alt)).toBe(base);
    // The same check with the other redo binding, and its chord, is another input.
    expect(
      routeInputDigest('editable', { ...alt, binding: redo.binding, press: redo.press })
    ).not.toBe(base);
    expect(routeInputDigest('protected', alt)).not.toBe(base);
    expect(routeInputDigest('editable', { ...alt, fault: 'wrong-outcome' })).not.toBe(base);
    const all = new Set<string>();
    for (const state of ROUTE_STATES)
      for (const c of [...ROUTE_CASES, ...CONTROL_CASES]) all.add(routeInputDigest(state, c));
    expect(all.size).toBe(ROUTE_STATES.length * (ROUTE_CASES.length + CONTROL_CASES.length));
  });
});

describe('rowFaults', () => {
  // Rows in the shape of a real run of both adapters.
  const caller = (more: Partial<CallerState> = {}): CallerState => ({
    mode: 'edit',
    protectedSheet: false,
    slotEnabled: null,
    slotPressedBefore: null,
    slotPressedAfter: null,
    revisionBefore: 0,
    revisionAfter: 1,
    canUndoBefore: false,
    canRedoBefore: false,
    canUndoAfter: true,
    canRedoAfter: false,
    refusal: null,
    gridFocused: true,
    ...more,
  });
  const work = (more: Partial<ListenerWork> = {}): ListenerWork => ({
    subscribeCalls: 1,
    changeEvents: 1,
    selectionEvents: 0,
    rejectionEvents: 0,
    saveCallbacks: 0,
    requests: 0,
    settleMs: 330,
    ...more,
  });
  const byCheck = (check: string) =>
    [...ROUTE_CASES, ...CONTROL_CASES].find((c) => c.check === check)!;

  test('the Bold control starts unpressed even when a refusal leaves its state unchanged', () => {
    const bold = byCheck('route.bold.toolbar');
    for (const state of ROUTE_STATES) {
      const enabled = state !== 'read-only' && state !== 'protected';
      const before = caller({
        mode: state === 'read-only' ? 'view' : 'edit',
        protectedSheet: state === 'protected',
        gridFocused: null,
        slotEnabled: enabled,
        slotPressedBefore: false,
        slotPressedAfter: enabled,
        revisionAfter: enabled ? 1 : 0,
        canUndoAfter: enabled,
      });
      const outcome = enabled ? 'applied' : 'disabled';
      const counts = work({ changeEvents: enabled ? 1 : 0 });
      expect(rowFaults(state, bold, outcome, before, counts)).toEqual([]);
      const reversed = { ...before, slotPressedBefore: true, slotPressedAfter: !enabled };
      expect(rowFaults(state, bold, outcome, reversed, counts)).toEqual(['slot-pressed']);
    }
  });

  test('accepts the rows of a real run', () => {
    expect(rowFaults('editable', byCheck('route.bold.key'), 'applied', caller(), work())).toEqual(
      []
    );
    expect(
      rowFaults(
        'editable',
        byCheck('route.bold.toolbar'),
        'applied',
        caller({
          slotEnabled: true,
          slotPressedBefore: false,
          slotPressedAfter: true,
          gridFocused: null,
        }),
        work()
      )
    ).toEqual([]);
    const refused = caller({
      mode: 'view',
      revisionBefore: 1,
      revisionAfter: 1,
      canUndoBefore: true,
      canUndoAfter: true,
      refusal: 'view-mode',
    });
    expect(
      rowFaults(
        'read-only',
        byCheck('route.undo.key'),
        'refused:view-mode',
        refused,
        work({ changeEvents: 0, rejectionEvents: 1 })
      )
    ).toEqual([]);
    const saved = caller({
      revisionAfter: 0,
      canUndoAfter: false,
      slotEnabled: true,
      gridFocused: null,
    });
    expect(
      rowFaults(
        'protected',
        byCheck('route.save.toolbar'),
        'saved',
        { ...saved, protectedSheet: true },
        work({ subscribeCalls: 0, changeEvents: 0, saveCallbacks: 1 })
      )
    ).toEqual([]);
    expect(
      rowFaults(
        'editable',
        byCheck('control.duplicate-consumer'),
        'duplicate',
        caller({ revisionAfter: 2 }),
        work({ subscribeCalls: 2, changeEvents: 2 })
      )
    ).toEqual([]);
    expect(
      rowFaults(
        'editable',
        byCheck('control.missing-shortcut'),
        'edit-opened',
        caller({ revisionAfter: 0, canUndoAfter: false }),
        work({ changeEvents: 0 })
      )
    ).toEqual([]);
  });

  test('pins the single-step history that the setup leaves', () => {
    const undo = byCheck('route.undo.key');
    const redo = byCheck('route.redo.key');
    const reverted = caller({
      revisionBefore: 1,
      revisionAfter: 2,
      canUndoBefore: true,
      canUndoAfter: false,
      canRedoAfter: true,
    });
    const reapplied = caller({ revisionBefore: 2, revisionAfter: 3, canRedoBefore: true });
    const history = work({ subscribeCalls: 2 });
    expect(rowFaults('editable', undo, 'reverted', reverted, history)).toEqual([]);
    expect(rowFaults('editable', redo, 'reapplied', reapplied, history)).toEqual([]);
    // Undo keeps an earlier step; redo keeps a step to redo.
    expect(
      rowFaults('editable', undo, 'reverted', { ...reverted, canUndoAfter: true }, history)
    ).toContain('history');
    expect(
      rowFaults('editable', redo, 'reapplied', { ...reapplied, canRedoAfter: true }, history)
    ).toContain('history');
    // A history that the setup cannot have left.
    expect(
      rowFaults('editable', undo, 'reverted', { ...reverted, canRedoBefore: true }, history)
    ).toContain('history-before');
    expect(
      rowFaults('editable', redo, 'reapplied', { ...reapplied, canUndoBefore: true }, history)
    ).toContain('history-before');
    expect(
      rowFaults(
        'editable',
        byCheck('route.bold.key'),
        'applied',
        caller({ canUndoBefore: true }),
        work()
      )
    ).toContain('history-before');
    // A redo setup that starts at revision 0, and an undo setup at revision 0.
    expect(
      rowFaults(
        'editable',
        redo,
        'reapplied',
        { ...reapplied, revisionBefore: 0, revisionAfter: 1 },
        history
      )
    ).toContain('revision-before');
    expect(
      rowFaults(
        'editable',
        undo,
        'reverted',
        { ...reverted, revisionBefore: 0, revisionAfter: 1 },
        history
      )
    ).toContain('revision-before');
    expect(
      rowFaults(
        'editable',
        byCheck('route.bold.key'),
        'applied',
        caller({ revisionBefore: 3, revisionAfter: 4 }),
        work()
      )
    ).toContain('revision-before');
  });

  test('caps the notifications of one dispatch', () => {
    const bold = byCheck('route.bold.key');
    expect(rowFaults('editable', bold, 'applied', caller(), work({ subscribeCalls: 2 }))).toEqual(
      []
    );
    expect(rowFaults('editable', bold, 'applied', caller(), work({ subscribeCalls: 3 }))).toContain(
      'notifications'
    );
    expect(
      rowFaults('editable', bold, 'applied', caller(), work({ subscribeCalls: 999 }))
    ).toContain('notifications');
    expect(rowFaults('editable', bold, 'applied', caller(), work({ selectionEvents: 1 }))).toEqual(
      []
    );
    expect(
      rowFaults('editable', bold, 'applied', caller(), work({ selectionEvents: 2 }))
    ).toContain('selection-events');
  });

  test('names each disagreement with a fixed reason', () => {
    const bold = byCheck('route.bold.key');
    expect(rowFaults('read-only', bold, 'applied', caller(), work())).toContain('mode');
    expect(rowFaults('protected', bold, 'applied', caller(), work())).toContain('protection');
    expect(
      rowFaults('editable', bold, 'applied', caller({ gridFocused: false }), work())
    ).toContain('grid-unfocused');
    expect(
      rowFaults(
        'editable',
        bold,
        'applied',
        caller({ revisionAfter: 0 }),
        work({ changeEvents: 0 })
      )
    ).toContain('revision');
    expect(rowFaults('editable', bold, 'applied', caller(), work({ changeEvents: 2 }))).toContain(
      'change-events'
    );
    expect(rowFaults('editable', bold, 'applied', caller(), work({ subscribeCalls: 0 }))).toContain(
      'no-notification'
    );
    expect(rowFaults('editable', bold, 'applied', caller(), work({ requests: 1 }))).toContain(
      'requests'
    );
    expect(rowFaults('editable', bold, 'applied', caller(), work({ saveCallbacks: 1 }))).toContain(
      'save-callbacks'
    );
    expect(rowFaults('editable', bold, 'applied', caller({ refusal: 'locked' }), work())).toContain(
      'refusal'
    );
    expect(
      rowFaults('editable', bold, 'applied', caller({ canUndoAfter: false }), work())
    ).toContain('history');
    expect(rowFaults('editable', bold, 'applied', caller({ revisionBefore: 2 }), work())).toContain(
      'revision-back'
    );
    expect(rowFaults('editable', bold, 'applied', caller({ slotEnabled: true }), work())).toContain(
      'slot-on-key'
    );
  });

  test('reads only the exact caller and work shapes', () => {
    expect(readCaller(caller())).not.toBeNull();
    expect(readCaller({})).toBeNull();
    expect(readCaller({ ...caller(), extra: 1 })).toBeNull();
    expect(readCaller({ ...caller(), revisionBefore: 0.5 })).toBeNull();
    expect(readCaller({ ...caller(), refusal: 'Not A Code' })).toBeNull();
    expect(readWork(work())).not.toBeNull();
    expect(readWork({ ...work(), saveCallbacks: -1 })).toBeNull();
    expect(readWork({ ...work(), settleMs: Number.NaN })).toBeNull();
    expect(readWork({ ...work(), requests: 1_001 })).toBeNull();
  });
});

describe('the setup edit', () => {
  const cells = (entries: Record<string, CellFacts>): SheetCells =>
    new Map(Object.entries(entries));
  const b1 = (value: string): CellFacts => ({ value, xf: 1, bold: false, italic: false });
  const a2: CellFacts = { value: '2', xf: 0, bold: false, italic: false };
  const value = SETUP_EDITS['value-b1'];
  const pre = { cells: cells({ A1: plain, B1: b1('7'), A2: a2 }), revision: 0 };
  const post = { cells: cells({ A1: plain, B1: b1(String(SETUP_VALUE)), A2: a2 }), revision: 1 };

  test('accepts an edit that changes exactly its target, as its object says', () => {
    expect(setupFault(value, pre, post)).toBeNull();
    const bold = SETUP_EDITS['bold-a1'];
    const boldPost = {
      cells: cells({ A1: { ...plain, xf: 2, bold: true }, B1: b1('7'), A2: a2 }),
      revision: 1,
    };
    expect(setupFault(bold, pre, boldPost)).toBeNull();
  });

  test('refuses another value, another cell, a lost cell or another revision step', () => {
    // The page wrote 7200 while the object says 7123.
    const other = { ...post, cells: cells({ A1: plain, B1: b1('7200'), A2: a2 }) };
    expect(setupFault(value, pre, other)).toBe('setup-wrong-edit');
    expect(setupFault({ ...value, value: '7200' }, pre, post)).toBe('setup-wrong-edit');
    const extra = { ...post, cells: new Map([...post.cells, ['C5', b1('1')]]) };
    expect(setupFault(value, pre, extra)).toBe('setup-changed-other-cells');
    const lost = { ...post, cells: cells({ A1: plain, B1: b1(String(SETUP_VALUE)) }) };
    expect(setupFault(value, pre, lost)).toBe('setup-changed-other-cells');
    expect(setupFault(value, pre, pre)).toBe('setup-revision');
    expect(setupFault(value, pre, { ...pre, revision: 1 })).toBe('setup-changed-other-cells');
    expect(setupFault(value, pre, { ...post, revision: 2 })).toBe('setup-revision');
    expect(setupFault(SETUP_EDITS['bold-a1'], pre, post)).toBe('setup-changed-other-cells');
  });

  test('requires the setup undo to bring back every cell', () => {
    expect(restoreFault(pre.cells, pre.cells)).toBeNull();
    expect(restoreFault(pre.cells, post.cells)).toBe('setup-not-restored');
  });

  test('the digest holds every field of the setup object and its target', () => {
    const undo = ROUTE_CASES.find((c) => c.check === 'route.undo.key')!;
    const input = routeInput('protected', undo);
    expect(input.setup).toBe(value);
    expect(input.tokens).toContain(setupToken(value));
    expect(input.tokens).toContain('B1');
    const token = setupToken(value);
    for (const changed of [
      { ...value, value: '7200' },
      { ...value, target: { ...value.target, ref: 'A1' as const } },
      { ...value, returnTo: value.target },
      { ...value, kind: 'toggle-bold' as const },
    ])
      expect(setupToken(changed)).not.toBe(token);
    expect(setupToken(null)).toBe('-');
  });

  test('the page holds no setup value of its own', () => {
    const probe = readFileSync(join(import.meta.dir, 'page/probe.ts'), 'utf8');
    expect(probe).not.toContain(String(SETUP_VALUE));
    expect(probe).toContain('edit.value');
  });

  test('readAllCells sees a cell that a save adds', () => {
    const bytes = buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) + row(5, [c('C5', 9)]) }],
    });
    const facts = readAllCells(bytes, ROUTE_CELLS);
    expect(facts.ok && [...facts.cells.keys()].sort()).toEqual(['A1', 'A2', 'B1', 'C5']);
  });
});
