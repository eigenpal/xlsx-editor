// Schema checks of the synthetic drawing preview parts (change `workbook-diagrams`, task 1.2):
// the chart, chart sheet, diagram, and drawing parts of each case validate against the ECMA-376
// Transitional schemas, as built and after a save. `bun run validate:xsd` reads the parts that
// the engine models only, and the reader keeps these parts as bytes, so this test checks them.
//
// Before validation, `mc:AlternateContent` keeps its `mc:Fallback`, as Markup Compatibility
// preprocessing does (ECMA-376 Part 3). The extension chart, the fallback drawing of a diagram,
// and the unknown parts have no schema in ECMA-376, so they are not checked. xmllint must be
// installed, as for `scripts/validate-xsd.test.ts`: a missing xmllint fails the test.

import { afterAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import {
  readXlsx,
  saveXlsx,
  serializeXmlPart,
  type XlsxPackage,
} from '../../packages/core/src/store/index.ts';
import { runXmllint } from '../validate-xsd.ts';
import { buildXlsx } from './builder.ts';
import { chartSpace, DRAWING_PREVIEW_CASES } from './drawing-preview-cases.ts';

const ROOT = join(dirname(new URL(import.meta.url).pathname), '../..');
const SCHEMAS = join(ROOT, 'reference/ecma-376/part4/transitional-schemas');
const dir = mkdtempSync(join(tmpdir(), 'xlsx-drawing-xsd-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

/** The schema of a part, by its name in the cases, or undefined. */
function schemaOf(name: string): string | undefined {
  if (/^\/xl\/charts\/chart\d+\.xml$/.test(name)) return 'dml-chart.xsd';
  if (/^\/xl\/chartsheets\/sheet\d+\.xml$/.test(name)) return 'sml.xsd';
  if (/^\/xl\/diagrams\/(data|layout|quickStyle|colors)\d+\.xml$/.test(name))
    return 'dml-diagram.xsd';
  if (/^\/xl\/drawings\/drawing\d+\.xml$/.test(name)) return 'dml-spreadsheetDrawing.xsd';
  return undefined;
}

/** Markup Compatibility preprocessing for the cases: each wrapper keeps its fallback. */
const fallbackOnly = (text: string) =>
  text.replace(
    /<mc:AlternateContent\b[^>]*>.*?<mc:Fallback>(.*?)<\/mc:Fallback><\/mc:AlternateContent>/gs,
    '$1'
  );

let serial = 0;
/** Write `text` for `schema` and give the file. */
function file(text: string): string {
  serial += 1;
  const path = join(dir, `part${serial}.xml`);
  writeFileSync(path, fallbackOnly(text));
  return path;
}

/** xmllint's verdict for each file: `validates` or `fails to validate`, by schema. */
function verdicts(files: readonly (readonly [string, string])[]): Map<string, string> {
  const out = new Map<string, string>();
  const bySchema = new Map<string, string[]>();
  for (const [path, schema] of files) bySchema.set(schema, [...(bySchema.get(schema) ?? []), path]);
  for (const [schema, paths] of bySchema) {
    const text = runXmllint(['--noout', '--schema', join(SCHEMAS, schema), ...paths]);
    for (const path of paths)
      out.set(
        path,
        text.includes(`${path} validates`) ? 'validates' : text.includes(path) ? text : 'no verdict'
      );
  }
  return out;
}

function partFiles(pkg: XlsxPackage): (readonly [string, string])[] {
  const out: (readonly [string, string])[] = [];
  for (const [name, part] of pkg.parts) {
    const schema = schemaOf(name);
    if (!schema) continue;
    const text =
      part.kind === 'xml' ? serializeXmlPart(part.xml) : new TextDecoder().decode(part.bytes);
    out.push([file(text), schema]);
  }
  return out;
}

const open = (bytes: Uint8Array): XlsxPackage => {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.error));
  return r.pkg;
};

describe('the drawing preview parts', () => {
  test('validate against the schemas, as built and after a save', () => {
    const files: (readonly [string, string])[] = [];
    for (const drawingCase of DRAWING_PREVIEW_CASES) {
      const built = open(buildXlsx(drawingCase.workbook()));
      const own = [...partFiles(built), ...partFiles(open(saveXlsx(built)))];
      // Every case holds at least its drawing part, before and after the save.
      expect(own.length).toBeGreaterThanOrEqual(2);
      files.push(...own);
    }
    const results = verdicts(files);
    expect(results.size).toBe(files.length);
    for (const [path, verdict] of results) expect(`${path}: ${verdict}`).toBe(`${path}: validates`);
  });

  test('negative control: a chart part with no plot area fails', () => {
    const bad = new TextDecoder()
      .decode(chartSpace(''))
      .replace(/<c:plotArea>.*<\/c:plotArea>/, '');
    const path = file(bad);
    const verdict = verdicts([[path, 'dml-chart.xsd']]).get(path)!;
    expect(verdict).toContain('fails to validate');
  });
});
