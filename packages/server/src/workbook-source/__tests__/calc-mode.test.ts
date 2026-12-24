/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The stated calculation mode of a snapshot (`x:calcPr/@calcMode`, `CT_CalcPr`, ECMA-376 Part 1,
// 18.2.2; `ST_CalcMode`, 18.18.4) and the work to resolve it. A search for `x:calcPr` enters each
// element of another namespace in the workbook part, because a reader can unwrap it (Part 3, 7.5
// and 9.3). Each test counts these entries on one such element, `q:probe`: one for each search.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { xmlPartOf, type Element, type WorkbookDocumentStore } from '@xlsx-editor.dev/core/store';
import type { SessionGeneration } from '../../workbook-command/types';
import { calcSettings } from '../../workbook-results/calc-settings';
import { createResultLedger } from '../../workbook-results/ledger';
import type { ResultGeneration } from '../../workbook-results/types';
import { readableRevision } from '../../workbook-writer/reader';
import { openWriter, type WriterView } from '../../workbook-writer/writer';
import { statedCalcMode, type CalcMode } from '../calc-mode';
import { snapshotState, type WorkbookSnapshot } from '../snapshot';
import { capture, open, quantityBook } from './fixtures';

const MAIN = 'xl/workbook.xml';
const PROBE = '<q:probe xmlns:q="urn:example:q"><q:item/></q:probe>';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const branch = (inner: string) =>
  `<mc:AlternateContent ${MC}><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

/** The quantity workbook with `calc` in the place of its `x:calcPr`, and the probe. */
function book(calc: string): Uint8Array {
  const zip = readZip(quantityBook());
  if (!zip.ok) throw new Error('zip');
  const files = new Map(zip.entries);
  const key = [...files.keys()].find((k) => k.endsWith(MAIN))!;
  const xml = new TextDecoder().decode(files.get(key));
  const changed = xml.replace(/<calcPr[^>]*\/>/, calc + PROBE);
  expect(changed).not.toBe(xml);
  files.set(key, new TextEncoder().encode(changed));
  return writeZip(files);
}

function rootOf(snapshot: WorkbookSnapshot): Element {
  const state = snapshotState(snapshot)!;
  return xmlPartOf(state.pkg, state.book.mainPart)!.root;
}

/** Counts the searches that enter the probe of the workbook part of `snapshot`, from now on. */
function searches(snapshot: WorkbookSnapshot): { count: number } {
  const probe = rootOf(snapshot).children.find(
    (n): n is Element => n.type === 'element' && n.local === 'probe'
  )!;
  const { children } = probe;
  const seen = { count: 0 };
  let reading = false;
  Object.defineProperty(probe, 'children', {
    configurable: true,
    get() {
      // One search reads the list twice, its length and then its items, with no other read between.
      reading = !reading;
      if (reading) seen.count += 1;
      return children;
    },
  });
  return seen;
}

const CASES: readonly (readonly [string, string, CalcMode | null])[] = [
  ['manual', '<calcPr calcMode="manual"/>', 'manual'],
  ['automatic', '<calcPr calcMode="auto"/>', 'auto'],
  ['automatic with no tables', '<calcPr calcMode="autoNoTable"/>', 'autoNoTable'],
  ['no attribute', '<calcPr calcId="191029"/>', 'auto'],
  ['no element', '', 'auto'],
  ['another case', '<calcPr calcMode="Manual"/>', null],
  ['whitespace', '<calcPr calcMode=" manual"/>', null],
  ['an empty value', '<calcPr calcMode=""/>', null],
  ['two equal elements', '<calcPr calcMode="auto"/><calcPr/>', 'auto'],
  ['two that disagree', '<calcPr calcMode="auto"/><calcPr calcMode="manual"/>', null],
  ['only in a branch', branch('<calcPr calcMode="manual"/>'), null],
  ['direct and an equal branch', `<calcPr/>${branch('<calcPr calcMode="auto"/>')}`, null],
];

describe('the stated calculation mode', () => {
  test.each(CASES)('%s: one search for a snapshot, with the same answer', (_name, calc, mode) => {
    const { snapshot } = open(book(calc));
    const seen = searches(snapshot);
    expect(statedCalcMode(snapshot)).toBe(mode);
    expect(seen.count).toBe(1);
    for (let i = 0; i < 3; i += 1) expect(statedCalcMode(snapshot)).toBe(mode);
    expect(seen.count).toBe(1);
  });

  test('the control: a reader with no kept answer searches each time', () => {
    const { snapshot } = open(book('<calcPr calcMode="manual"/>'));
    const seen = searches(snapshot);
    for (let i = 0; i < 3; i += 1) calcSettings(snapshot);
    expect(seen.count).toBe(3);
  });

  test('an equal copy of a snapshot has no mode, before and after the snapshot has one', () => {
    const { snapshot } = open(book('<calcPr calcMode="manual"/>'));
    expect(statedCalcMode({ ...snapshot })).toBeNull();
    expect(statedCalcMode(snapshot)).toBe('manual');
    expect(statedCalcMode({ ...snapshot })).toBeNull();
  });

  test('two snapshots of one revision and two files of one shape keep their own answers', () => {
    const manual = open(book('<calcPr calcMode="manual"/>'));
    const auto = open(book('<calcPr calcMode="auto"/>'));
    expect(statedCalcMode(manual.snapshot)).toBe('manual');
    expect(statedCalcMode(auto.snapshot)).toBe('auto');
    const again = capture(manual.store);
    expect(again.revision).toBe(manual.snapshot.revision);
    const seen = searches(again);
    expect(statedCalcMode(again)).toBe('manual');
    expect(seen.count).toBe(1);
  });
});

/** The store at its next revision, whose workbook part has `mode` in each `x:calcPr`. */
function withMode(store: WorkbookDocumentStore, mainPart: string, mode: string) {
  const pkg = store.package;
  const part = pkg.parts.get(mainPart)!;
  if (part.kind !== 'xml') throw new Error('part');
  const children = part.xml.root.children.map((n) =>
    n.type === 'element' && n.local === 'calcPr'
      ? { ...n, attrs: n.attrs.map((a) => (a.local === 'calcMode' ? { ...a, value: mode } : a)) }
      : n
  );
  const root = { ...part.xml.root, children } as Element;
  const parts = new Map(pkg.parts).set(mainPart, { ...part, xml: { ...part.xml, root } });
  Object.defineProperty(store, 'package', { value: { ...pkg, parts } });
  Object.defineProperty(store, 'revision', { value: store.revision + 1 });
}

describe('a new revision', () => {
  // No typed op writes `@calcMode`, so the test gives the store a revision with another mode.
  test.each([
    ['auto', 'auto'],
    ['Manual', null],
  ] as const)('has its own mode: manual, then %s', (value, mode) => {
    const { store, snapshot } = open(book('<calcPr calcMode="manual"/>'));
    expect(statedCalcMode(snapshot)).toBe('manual');
    withMode(store, snapshotState(snapshot)!.book.mainPart, value);
    const next = capture(store);
    expect(next.revision).toBe(snapshot.revision + 1);
    expect(statedCalcMode(next)).toBe(mode);
    expect(statedCalcMode(snapshot)).toBe('manual');
    expect(statedCalcMode(next)).toBe(mode);
  });
});

describe('the pages of a committed revision', () => {
  const area = { r0: 0, c0: 0, r1: 0, c1: 3 };
  /** One page as a view request reads it: a new readable workbook, its facts and two cells. */
  function page(view: WriterView, col: number, generation?: ResultGeneration | null) {
    const readable = readableRevision(view, generation);
    const read = readable.cells(0, area, { row: 0, col }, 2, 64 * 1024);
    if (typeof read === 'string') throw new Error(read);
    return { calcMode: readable.facts().calcMode, cols: read.cells.map((cell) => cell.col) };
  }

  test.each([
    ['one mode', '<calcPr calcMode="manual"/>', 'manual'],
    ['no single mode', '<calcPr calcMode="auto"/><calcPr calcMode="manual"/>', null],
  ] as const)('%s: a second page searches nothing, and an edit resolves once', (_n, calc, mode) => {
    const opened = openWriter(book(calc), 1);
    if (!opened.ok) throw new Error(opened.refusal);
    const { writer } = opened;
    const first = writer.view()!;
    const seen = searches(first.snapshot!);
    expect(page(first, 0)).toEqual({ calcMode: mode, cols: [0, 1] });
    expect(seen.count).toBe(1);
    expect(page(first, 2)).toEqual({ calcMode: mode, cols: [2, 3] });
    expect(seen.count).toBe(1);

    const prepared = writer.prepare({
      kind: 'edit',
      baseRevision: writer.revision,
      ops: [{ op: 'setCellValue', sheet: 'Calc', ref: 'A1', value: { type: 'number', value: 4 } }],
      selectionBefore: null,
      selectionAfter: null,
    });
    if (!prepared.ok) throw new Error(prepared.code);
    expect(writer.commit(prepared.ticket, { sequence: 1 }).ok).toBe(true);
    const second = writer.view()!;
    expect(second.snapshot).not.toBe(first.snapshot);
    const later = searches(second.snapshot!);
    expect(page(second, 0)).toEqual({ calcMode: mode, cols: [0, 1] });
    expect(page(second, 2)).toEqual({ calcMode: mode, cols: [2, 3] });
    expect(later.count).toBe(1);
  });

  test('a published generation: each page makes its workbook again, and no page searches', () => {
    const opened = openWriter(book('<calcPr calcMode="manual"/>'), 1);
    if (!opened.ok) throw new Error(opened.refusal);
    const view = opened.writer.view()!;
    const session = 'mode-session' as SessionGeneration;
    const made = createResultLedger({ generation: session, writerToken: 1, view });
    if (!made.ok) throw new Error(made.code);
    const { ledger } = made;
    if (!ledger.request().ok) throw new Error('request');
    const begun = ledger.begin();
    if (!begun.ok) throw new Error(begun.code);
    const result = { kind: 'number', value: 4 } as const;
    const staged = ledger.stage(begun.ticket, [
      { sheet: 'Calc', row: 0, col: 1, formula: 'A1*2', result },
    ]);
    if (!staged.ok) throw new Error(staged.code);
    if (!ledger.publish(begun.ticket).ok) throw new Error('publish');
    // The commit read the mode for the open summary: the pages of the generation use that answer.
    const seen = searches(view.snapshot!);
    expect(readableRevision(view).facts().calcMode).toBe('manual');
    expect(seen.count).toBe(1);
    const published = ledger.published();
    expect(readableRevision(view, published).generation).toBe(published!.sequence);
    expect(page(view, 0, published)).toEqual({ calcMode: 'manual', cols: [0, 1] });
    expect(page(view, 2, published)).toEqual({ calcMode: 'manual', cols: [2, 3] });
    expect(seen.count).toBe(1);
  });
});
