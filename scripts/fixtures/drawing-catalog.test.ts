// The drawing save fixtures (`drawing-catalog.ts`): current and deterministic, stored-only, with
// chart caches that an independent reading of the source cells gives, a diagram whose frame and
// model the standard allows, stored previews that read every frame with no refusal, and save
// copies that keep every drawing, chart, diagram, and unknown part byte for byte. Each part that a
// schema of ECMA-376 Part 4 covers validates, as built, saved, and edited. xmllint must be
// installed, as for `scripts/validate-xsd.test.ts`: a missing xmllint fails the test.

import { afterAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import {
  attr,
  child,
  children,
  inspectWorkbookFile,
  parseXmlPart,
  readXlsx,
  relationshipsOf,
  sheetByName,
  sheetIndex,
  textOf,
  workbookIndex,
  WorkbookDocumentStore,
  xmlPartOf,
  type Element,
  type XlsxPackage,
} from '../../packages/core/src/store/index.ts';
import {
  chartPreview,
  chartSheetFrames,
  diagramPreview,
  DrawingPreviewCache,
  graphicFrameTarget,
  isRefusal,
} from '../../packages/core/src/store/drawing-preview/index.ts';
import { fixtureCopies } from '../save-check/records.ts';
import { runXmllint, structuralOps } from '../validate-xsd.ts';
import { buildXlsx } from './builder.ts';
import type { Fixture } from './catalog.ts';
import { DRAWING_EDIT, DRAWING_FIXTURES } from './drawing-catalog.ts';
import { drawingPreviewCase, PREVIEW_RELS, PREVIEW_TYPES } from './drawing-preview-cases.ts';
import { fixtureSource, SAVE_FIXTURES } from './save-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
const SCHEMAS = join(ROOT, 'reference/ecma-376/part4/transitional-schemas');
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const dir = mkdtempSync(join(tmpdir(), 'xlsx-drawing-fixtures-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

const fixture = (name: string) => DRAWING_FIXTURES.find((f) => f.name === name)!;
const committed = (f: Fixture) => new Uint8Array(readFileSync(join(ROOT, fixtureSource(f.name))));

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function entries(bytes: Uint8Array): ReadonlyMap<string, Uint8Array> {
  const read = readZip(bytes);
  if (!read.ok) throw new Error('not a zip archive');
  return read.entries;
}

const text = (bytes: Uint8Array, name: string) =>
  new TextDecoder().decode(entries(bytes).get(name)!);

function tree(bytes: Uint8Array, name: string): Element {
  const r = parseXmlPart(name, text(bytes, name));
  if (!r.ok) throw new Error(`${name}: ${r.reason}`);
  return r.part.root;
}

/** Each element of a tree, depth first. The parts are a few kilobytes. */
function* walk(el: Element): Generator<Element> {
  yield el;
  for (const c of el.children) if (c.type === 'element') yield* walk(c);
}

/** The content type of each part, by `[Content_Types].xml`: overrides, then defaults. */
function contentTypes(bytes: Uint8Array): Map<string, string> {
  const types = text(bytes, '/[Content_Types].xml');
  const defaults = new Map(
    [...types.matchAll(/<Default Extension="([^"]+)" ContentType="([^"]+)"\/>/g)].map((m) => [
      m[1]!.toLowerCase(),
      m[2]!,
    ])
  );
  const overrides = new Map(
    [...types.matchAll(/<Override PartName="([^"]+)" ContentType="([^"]+)"\/>/g)].map((m) => [
      m[1]!,
      m[2]!,
    ])
  );
  return new Map(
    [...entries(bytes).keys()].map((name) => [
      name,
      overrides.get(name) ??
        defaults.get(name.slice(name.lastIndexOf('.') + 1).toLowerCase()) ??
        '',
    ])
  );
}

/** The stored value of each cell of a sheet, by reference. The fixtures store no shared string. */
function cellsOf(pkg: XlsxPackage, sheet: string): Map<string, string> {
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, sheet)!.partName!)!;
  const out = new Map<string, string>();
  for (const cell of sheetIndex(part).cells.values()) {
    const t = attr(cell.el, 't');
    expect(t).not.toBe('s');
    out.set(
      attr(cell.el, 'r')!,
      t === 'inlineStr' ? textOf(child(cell.el, 'x:is')) : textOf(child(cell.el, 'x:v'))
    );
  }
  return out;
}

/** The cell references of a range `$A$2:$A$5` (or `A1`), row by row, in columns A to Z. */
function refsOf(range: string): string[] {
  const m = /^\$?([A-Z])\$?(\d+)(?::\$?([A-Z])\$?(\d+))?$/.exec(range)!;
  const [c1, r1, c2 = c1, r2 = r1] = [m[1]!, Number(m[2]), m[3], m[4] && Number(m[4])];
  const out: string[] = [];
  for (let r = r1; r <= Number(r2); r += 1)
    for (let c = c1.charCodeAt(0); c <= c2!.charCodeAt(0); c += 1)
      out.push(`${String.fromCharCode(c)}${r}`);
  return out;
}

/** Relationship types of content that a reader can fetch, run, or refresh. */
const CONNECTED =
  /\/(package|oleObject|control|activeXControlBinary|vbaProject|connections|externalLink|queryTable)$/;

/** Why a workbook is not stored-only, or an empty list. */
function storedOnlyProblems(bytes: Uint8Array): string[] {
  const out: string[] = [];
  const pkg = open(bytes);
  for (const [name, data] of entries(bytes)) {
    const body = new TextDecoder().decode(data);
    if (
      /TargetMode="External"|example\.invalid|<c:externalData|autoUpdate|refreshOnLoad/.test(body)
    )
      out.push(`${name}: external or refreshed content`);
    if (!name.endsWith('.rels')) continue;
    const m = /^(.*)\/_rels\/([^/]*)\.rels$/.exec(name)!;
    const source = m[1] === '' && m[2] === '' ? '/' : `${m[1]}/${m[2]}`;
    for (const rel of relationshipsOf(pkg, source)) {
      if (CONNECTED.test(rel.type)) out.push(`${name}: ${rel.type}`);
      if (!rel.external && !entries(bytes).has(rel.target!))
        out.push(`${name}: ${rel.id} names no part`);
    }
  }
  return out;
}

/** Why the diagrams of a workbook break 21.4.2.22 or hold no tree, or an empty list. */
function diagramProblems(bytes: Uint8Array): string[] {
  const out: string[] = [];
  const pkg = open(bytes);
  const required: Record<string, string> = {
    dm: PREVIEW_RELS.diagramData,
    lo: PREVIEW_RELS.diagramLayout,
    qs: PREVIEW_RELS.diagramStyle,
    cs: PREVIEW_RELS.diagramColors,
  };
  for (const [name, type] of contentTypes(bytes)) {
    if (type === 'application/vnd.openxmlformats-officedocument.drawing+xml')
      for (const ids of [...walk(tree(bytes, name))].filter(
        (e) => e.ns === DGM && e.local === 'relIds'
      ))
        for (const [key, want] of Object.entries(required)) {
          const id = ids.attrs.find((a) => a.local === key)?.value;
          const rel = relationshipsOf(pkg, name).find((r) => r.id === id);
          if (rel?.type !== want) out.push(`${name}: r:${key}`);
        }
    if (type !== PREVIEW_TYPES.diagramData) continue;
    const model = tree(bytes, name);
    const parent = new Map<string, string[]>();
    for (const cxn of children(child(model, { ns: DGM, local: 'cxnLst' }), {
      ns: DGM,
      local: 'cxn',
    }))
      if ((attr(cxn, 'type') ?? 'parOf') === 'parOf')
        parent.set(attr(cxn, 'destId')!, [
          ...(parent.get(attr(cxn, 'destId')!) ?? []),
          attr(cxn, 'srcId')!,
        ]);
    for (const pt of children(child(model, { ns: DGM, local: 'ptLst' }), {
      ns: DGM,
      local: 'pt',
    })) {
      const id = attr(pt, 'modelId')!;
      if (!['node', 'asst'].includes(attr(pt, 'type') ?? 'node')) continue;
      if (parent.get(id)?.length !== 1) out.push(`${name}: point ${id} has no single parent`);
      // A point that reaches itself through any chain of parents is in a cycle.
      const seen = new Set<string>();
      const stack = [...(parent.get(id) ?? [])];
      while (stack.length > 0 && seen.size <= parent.size) {
        const at = stack.pop()!;
        if (at === id) {
          out.push(`${name}: point ${id} is in a cycle`);
          break;
        }
        if (seen.has(at)) continue;
        seen.add(at);
        stack.push(...(parent.get(at) ?? []));
      }
    }
  }
  return out;
}

describe('the drawing fixtures', () => {
  test('are in the save catalog, current, and the same on each build', () => {
    for (const f of DRAWING_FIXTURES) {
      expect(SAVE_FIXTURES).toContain(f);
      expect(fixtureSource(f.name)).toBe(`fixtures/drawing/${f.name}.xlsx`);
      expect(Buffer.from(buildXlsx(f.workbook())).equals(Buffer.from(committed(f)))).toBe(true);
    }
  });

  test('are stored-only, and the frame and model of the diagram follow the standard', () => {
    for (const f of DRAWING_FIXTURES) {
      expect([f.name, storedOnlyProblems(committed(f))]).toEqual([f.name, []]);
      expect([f.name, diagramProblems(committed(f))]).toEqual([f.name, []]);
    }
  });

  test('negative control: the builder cases with external data or a broken diagram fail', () => {
    const external = buildXlsx(drawingPreviewCase('chart-frame').workbook());
    expect(storedOnlyProblems(external).length).toBeGreaterThan(0);
    const broken = diagramProblems(buildXlsx(drawingPreviewCase('diagram').workbook()));
    expect(broken.some((p) => p.endsWith('r:lo'))).toBe(true);
    expect(broken.some((p) => p.includes('cycle'))).toBe(true);
  });
});

describe('the stored values', () => {
  test('each cached chart point is the value of its source cell, and a blank cell is a gap', () => {
    for (const name of ['drawing-chart-shared', 'drawing-unknown-extension']) {
      const bytes = committed(fixture(name));
      const data = cellsOf(open(bytes), 'Data');
      let checked = 0;
      for (const ref of [...walk(tree(bytes, '/xl/charts/chart1.xml'))].filter(
        (e) => e.local === 'numRef' || e.local === 'strRef'
      )) {
        const range = textOf(children(ref, { ns: ref.ns, local: 'f' })[0]).replace(/^Data!/, '');
        const cache = [...walk(ref)].find((e) => e.local === 'numCache' || e.local === 'strCache')!;
        const points = new Map(
          children(cache, { ns: ref.ns, local: 'pt' }).map((p) => [
            Number(attr(p, 'idx')),
            textOf(children(p, { ns: ref.ns, local: 'v' })[0]),
          ])
        );
        refsOf(range).forEach((cell, i) => {
          // A text cache can also hold a blank cell as an empty text point.
          const stored = ref.local === 'strRef' && points.get(i) === '' ? undefined : points.get(i);
          expect([name, cell, stored]).toEqual([name, cell, data.get(cell)]);
          checked += 1;
        });
      }
      // The series name, four categories, and four values.
      expect([name, checked]).toEqual([name, 9]);
    }
  });

  test('the chart sheet holds the pie of literal data, and the diagram its four nodes', () => {
    const pie = tree(committed(fixture('drawing-chart-sheet')), '/xl/charts/chart1.xml');
    expect([...walk(pie)].filter((e) => e.local === 'v').map((e) => textOf(e))).toEqual([
      'Share',
      'A',
      'B',
      'C',
      '5',
      '3',
      '2',
    ]);
    const model = tree(committed(fixture('drawing-diagram')), '/xl/diagrams/data1.xml');
    const texts = [...walk(model)]
      .filter((e) => e.local === 'pt' && ['node', 'asst', undefined].includes(attr(e, 'type')))
      .map((e) => textOf(child(e, { ns: DGM, local: 't' })));
    expect(texts).toEqual(['Plan', 'Build', 'Check', 'Help']);
  });
});

describe('the stored previews', () => {
  /** Every `xdr:graphicFrame` of a drawing part, in document order, through wrappers. */
  const frames = (pkg: XlsxPackage, part: string) =>
    [...walk(xmlPartOf(pkg, part)!.root)].filter((e) => e.local === 'graphicFrame');

  test('read each frame of each fixture, with no refusal and no external data', () => {
    const kinds: Record<string, string[]> = {};
    for (const f of DRAWING_FIXTURES) {
      const pkg = open(committed(f));
      const cache = new DrawingPreviewCache();
      for (const part of [...pkg.parts.keys()]
        .filter((n) => /^\/xl\/drawings\/drawing\d+\.xml$/.test(n))
        .sort())
        for (const frame of frames(pkg, part)) {
          const target = graphicFrameTarget(pkg, part, frame);
          if (isRefusal(target)) throw new Error(`${f.name}: ${target.reason}`);
          (kinds[f.name] ??= []).push(
            target.kind === 'other'
              ? `other ${target.uri.startsWith('urn:') ? target.uri : 'extension'}`
              : target.kind
          );
          if (target.kind === 'chart') {
            const chart = chartPreview(cache, target.chart);
            if (isRefusal(chart)) throw new Error(`${f.name}: ${chart.reason}`);
            expect([f.name, chart.freshness, chart.externalData, chart.unresolved]).toEqual([
              f.name,
              'stored',
              false,
              0,
            ]);
          }
          if (target.kind === 'diagram') {
            const diagram = diagramPreview(cache, target);
            if (isRefusal(diagram)) throw new Error(`${f.name}: ${diagram.reason}`);
            expect(diagram).toMatchObject({
              freshness: 'stored',
              fallback: { partName: '/xl/diagrams/drawing1.xml' },
              texts: ['Plan', 'Build', 'Check', 'Help'],
              missing: [],
              unreadable: [],
              truncated: false,
            });
          }
        }
    }
    expect(kinds).toEqual({
      'drawing-chart-shared': ['chart', 'chart'],
      'drawing-chart-sheet': ['chart'],
      'drawing-chart-fallback': ['other extension', 'other urn:example:object'],
      'drawing-unknown-extension': ['chart'],
      'drawing-diagram': ['diagram'],
    });
    const sheet = open(committed(fixture('drawing-chart-sheet')));
    const frames9 = chartSheetFrames(
      sheet,
      new DrawingPreviewCache(),
      '/xl/chartsheets/sheet1.xml'
    );
    if (isRefusal(frames9)) throw new Error(frames9.reason);
    expect(frames9.drawingPart).toBe('/xl/drawings/drawing9.xml');
    expect(frames9.frames).toHaveLength(1);
  });
});

describe('the save copies', () => {
  test('the inventory lists the extension chart with its fallback drawing', () => {
    const f = fixture('drawing-chart-fallback');
    const { saved, edited } = fixtureCopies(f);
    for (const bytes of [committed(f), saved, edited]) {
      const inventory = inspectWorkbookFile(bytes);
      if (!inventory.ok) throw new Error(inventory.code);
      expect(inventory.features).toContainEqual({ feature: 'charts', handling: 'kept', count: 1 });
      expect(inventory.features).toContainEqual({
        feature: 'drawings',
        handling: 'kept',
        count: 1,
      });
    }
  });

  test('the edit is allowed, a structural edit stays refused, and a save of the editor adds nothing', () => {
    for (const f of DRAWING_FIXTURES) {
      const pkg = open(committed(f));
      const store = new WorkbookDocumentStore(pkg);
      const r = store.transact([
        {
          op: 'setCellValue',
          sheet: DRAWING_EDIT.sheet,
          ref: DRAWING_EDIT.ref,
          value: { type: 'number', value: DRAWING_EDIT.value },
        },
      ]);
      expect(r.ok).toBe(true);
      expect(store.saveCopy()).toBe(store.package);
      const structural = new WorkbookDocumentStore(pkg).transact(structuralOps('Data'));
      expect([f.name, structural.ok || structural.rejection.code]).toEqual([
        f.name,
        'structure-blocked',
      ]);
    }
  });

  test('keep every part that the engine keeps as bytes, and the edit changes its sheet only', () => {
    for (const f of DRAWING_FIXTURES) {
      const source = committed(f);
      const { saved, edited } = fixtureCopies(f);
      const opaque = [...open(source).parts.values()].filter((p) => p.kind === 'binary');
      expect(opaque.length).toBeGreaterThanOrEqual(1);
      for (const copy of [saved, edited])
        for (const part of opaque)
          expect([
            f.name,
            part.partName,
            Buffer.from(entries(copy).get(part.partName)!).equals(
              Buffer.from(entries(source).get(part.partName)!)
            ),
          ]).toEqual([f.name, part.partName, true]);
      // Every drawing part keeps its bytes too.
      for (const name of [...entries(source).keys()].filter((n) => n.startsWith('/xl/drawings/')))
        expect(text(edited, name)).toBe(text(source, name));
      const before = entries(saved);
      const changed = [...entries(edited)]
        .filter(([name, data]) => !Buffer.from(data).equals(Buffer.from(before.get(name) ?? [])))
        .map(([name]) => name);
      expect([f.name, changed]).toEqual([f.name, ['/xl/worksheets/sheet1.xml']]);
      expect(cellsOf(open(edited), 'Data').get(DRAWING_EDIT.ref)).toBe(String(DRAWING_EDIT.value));
    }
  });
});

describe('the schemas', () => {
  const SCHEMA_OF: Record<string, string> = {
    'application/vnd.openxmlformats-officedocument.drawing+xml': 'dml-spreadsheetDrawing.xsd',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml': 'sml.xsd',
    [PREVIEW_TYPES.chart]: 'dml-chart.xsd',
    [PREVIEW_TYPES.diagramData]: 'dml-diagram.xsd',
    [PREVIEW_TYPES.diagramLayout]: 'dml-diagram.xsd',
    [PREVIEW_TYPES.diagramStyle]: 'dml-diagram.xsd',
    [PREVIEW_TYPES.diagramColors]: 'dml-diagram.xsd',
  };

  /** Markup Compatibility preprocessing (ECMA-376 Part 3): each wrapper keeps its fallback. */
  const fallbackOnly = (body: string) =>
    /\sxmlns:mc="([^"]*)"/.exec(body)?.[1] === MC
      ? body.replace(
          /<mc:AlternateContent\b[^>]*>.*?<mc:Fallback>(.*?)<\/mc:Fallback><\/mc:AlternateContent>/gs,
          '$1'
        )
      : body;

  let serial = 0;
  function verdicts(inputs: readonly (readonly [string, string, string])[]): Map<string, string> {
    const out = new Map<string, string>();
    const bySchema = new Map<string, [string, string][]>();
    for (const [label, schema, body] of inputs) {
      serial += 1;
      const path = join(dir, `part${serial}.xml`);
      writeFileSync(path, fallbackOnly(body));
      bySchema.set(schema, [...(bySchema.get(schema) ?? []), [label, path]]);
    }
    for (const [schema, files] of bySchema) {
      const log = runXmllint([
        '--noout',
        '--schema',
        join(SCHEMAS, schema),
        ...files.map(([, p]) => p),
      ]);
      for (const [label, path] of files)
        out.set(
          label,
          log.includes(`${path} validates`)
            ? 'validates'
            : log
                .split('\n')
                .filter((l) => l.includes(path))
                .join('\n') || 'no verdict'
        );
    }
    return out;
  }

  test('every drawing, chart sheet, chart, and diagram part validates, as built, saved, and edited', () => {
    const inputs: [string, string, string][] = [];
    for (const f of DRAWING_FIXTURES) {
      const source = committed(f);
      const { saved, edited } = fixtureCopies(f);
      for (const [kind, copy] of [
        ['source', source],
        ['saved', saved],
        ['edited', edited],
      ] as const)
        for (const [name, type] of contentTypes(copy))
          if (SCHEMA_OF[type])
            inputs.push([`${f.name} ${kind} ${name}`, SCHEMA_OF[type]!, text(copy, name)]);
    }
    // Shared 3 parts, chart sheet 3, fallback 1, unknown extension 2, diagram 5: 14, three times.
    expect(inputs.length).toBe(42);
    for (const [label, verdict] of verdicts(inputs))
      expect(`${label}: ${verdict}`).toBe(`${label}: validates`);
  });

  test('negative control: a chart part with no plot area fails', () => {
    const good = text(committed(fixture('drawing-chart-shared')), '/xl/charts/chart1.xml');
    const bad = good.replace(/<c:plotArea>.*<\/c:plotArea>/s, '');
    expect(verdicts([['bad', 'dml-chart.xsd', bad]]).get('bad')).toContain('fails to validate');
  });
});
