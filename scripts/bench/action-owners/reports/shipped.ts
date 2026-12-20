// The shipped run of the report checks. The package build defines `__XLSX_SHIPPING__` as `true`
// (`packages/core/tsup.config.ts`), so the shipped branch of `indexOf` in `pivot-cells.ts` runs
// only in a build. This module bundles `shipped-entry.ts` in this process with the same define
// and syntax minification, as `scripts/bench/action/bundle-exclusion.test.ts` does, writes the
// bundle to a new temporary folder, imports it, and removes the folder. The bundle has its own
// copy of every module, so its caches and counters are apart from the sources of this process.
//
// Before any case runs, the bundle text must hold no work probe call (`countPivotWork`) and no
// guard: the guarded branches are gone, as in a shipped build. The bundle text is not in the
// input digest: it changes with the bundler, not with the check.

import { createHash } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { xmlPartOf } from '../../../../packages/core/src/store/package/package.ts';
import type { storedCellsIn } from '../../../../packages/core/src/store/pivot/pivot-cells.ts';
import type { pivotWorkTestRecorder } from '../../../../packages/core/src/store/pivot/pivot-work.ts';
import { readFileSync } from 'node:fs';
import { BASE_ROWS, CELLS_PART, cellsBook } from './books.ts';
import type { CellsRuntime } from './cases.ts';
import { runCases, type CheckRecord, type OwnerCase, type Runtime } from './engine.ts';
import { INDEX_SHIPPED } from './sites.ts';

const ENTRY = join(import.meta.dir, 'shipped-entry.ts');
/** The most bytes of a bundle. The entry reaches the store lane only. */
const MAX_BUNDLE_BYTES = 8 * 1024 * 1024;

/** What the bundle exports (`shipped-entry.ts`). */
export interface ShippedModule {
  readonly readXlsx: Runtime['readXlsx'];
  readonly storedCellsIn: typeof storedCellsIn;
  readonly pivotWorkTestRecorder: typeof pivotWorkTestRecorder;
  /** The sheet index module of the bundle, with the probe that `indexProbe` adds. */
  readonly sheetIndexModule: { readonly [SHIPPED_PROBE]?: { calls: number; cells: number } };
}

/** The name of the call counter that the bundle adds to the sheet index module. */
export const SHIPPED_PROBE = '__reportsShippedProbe';

/**
 * A bundler plugin that counts the calls of `sheetIndex` in the bundled copy of its module, and
 * the cells of each index that it gives. The sheet index counters of the sources are guarded
 * like the work probes (`sheet-index.ts`), so a shipped build has none; this counter is the only
 * observation of the index that the shipped branch of `indexOf` builds. The plugin changes the
 * text that the bundler reads, never a file. A source with no `sheetIndex` function fails the
 * bundle, so a renamed reader cannot pass unseen.
 */
const indexProbe: import('bun').BunPlugin = {
  name: 'reports-index-probe',
  setup(build) {
    build.onLoad({ filter: /[\\/]store[\\/]workbook[\\/]sheet-index\.ts$/ }, ({ path }) => {
      const text = readFileSync(path, 'utf8');
      if (!/\nexport function sheetIndex\(/.test(text)) throw new Error('no sheetIndex');
      return {
        loader: 'ts',
        contents:
          text +
          `\nexport const ${SHIPPED_PROBE} = { calls: 0, cells: 0 };\n` +
          '{\n  const original = sheetIndex;\n' +
          '  sheetIndex = function (part) {\n    const index = original(part);\n' +
          `    ${SHIPPED_PROBE}.calls += 1;\n    ${SHIPPED_PROBE}.cells += index.order.length;\n` +
          '    return index;\n  };\n}\n',
      };
    });
  },
};

/** The bundle text of the entry, with the shipping define or, for a control, without it. */
export async function bundleText(shipping = true): Promise<string> {
  const result = await Bun.build({
    entrypoints: [ENTRY],
    target: 'bun',
    format: 'esm',
    define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
    minify: { syntax: true, whitespace: false, identifiers: false },
    plugins: [indexProbe],
  });
  if (!result.success || result.outputs.length !== 1) throw new Error('bundle');
  const text = await result.outputs[0]!.text();
  if (text.length > MAX_BUNDLE_BYTES) throw new Error('bundle');
  return text;
}

/** Whether the bundle text still holds a work probe call or the guard itself. */
export const keepsProbes = (text: string) =>
  /\bcountPivotWork\b/.test(text) || text.includes('__XLSX_SHIPPING__');

/** The modules that this process imported, by the digest of their text: each is imported once. */
const loaded = new Map<string, Promise<ShippedModule>>();

async function importText(text: string): Promise<ShippedModule> {
  const dir = mkdtempSync(join(tmpdir(), 'reports-shipped-'));
  try {
    const file = join(dir, 'entry.mjs');
    writeFileSync(file, text);
    return (await import(pathToFileURL(file).href)) as ShippedModule;
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

/** The shipped module of `text`. */
export function loadShipped(text: string): Promise<ShippedModule> {
  const key = createHash('sha256').update(text).digest('hex');
  let hit = loaded.get(key);
  if (!hit) loaded.set(key, (hit = importText(text)));
  return hit;
}

/** The runtime of a shipped module. */
export function shippedRuntime(m: ShippedModule): CellsRuntime {
  const work = m.pivotWorkTestRecorder();
  const probe = m.sheetIndexModule[SHIPPED_PROBE];
  if (!probe) throw new Error('the bundle has no index probe');
  return {
    mode: 'shipped',
    readXlsx: m.readXlsx,
    counters: () => ({
      ...work.snapshot(),
      shippedIndexCalls: probe.calls,
      shippedIndexCells: probe.cells,
    }),
    storedCellsIn: m.storedCellsIn,
  };
}

const BOX = [1, 3, 2, 4] as const;

function storedCase(
  pkg: XlsxPackage,
  left: number,
  rt: CellsRuntime,
  call: Parameters<OwnerCase['run']>[1]
) {
  const part = xmlPartOf(pkg, CELLS_PART);
  if (!part) throw new Error('a generated part is missing');
  const budget = { left };
  return { ...call('storedCellsIn', rt.storedCellsIn)(part, [...BOX], budget), left: budget.left };
}

/**
 * The shipped cases: the walks of `reports.cells.stored` and `reports.cells.stored-budget` in
 * the bundle. `sheetIndex` is called once and gives the six cells, and no guarded counter moves,
 * so the index came from the shipped branch: the bundle holds no other.
 */
export const SHIPPED_CASES: readonly OwnerCase<CellsRuntime>[] = [
  {
    check: 'reports.shipped.stored',
    ids: [INDEX_SHIPPED],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: { count: 4, wrapped: 0, complete: true, left: 95 },
      work: { shippedIndexCalls: 1, shippedIndexCells: 6, coldIndexCells: 0, outputCellsRead: 0 },
    },
    run: ([pkg], call, rt) => storedCase(pkg!, 100, rt, call),
  },
  {
    check: 'reports.shipped.stored-budget',
    ids: [INDEX_SHIPPED],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: { count: 2, wrapped: 0, complete: false, left: 0 },
      work: { shippedIndexCalls: 1, shippedIndexCells: 6, coldIndexCells: 0, outputCellsRead: 0 },
    },
    run: ([pkg], call, rt) => storedCase(pkg!, 3, rt, call),
  },
];

/** Builds and imports the shipped bundle, and runs the shipped cases in it. */
export async function shippedRecords(): Promise<{ records: CheckRecord[]; errors: string[] }> {
  let text: string;
  try {
    text = await bundleText(true);
  } catch {
    return { records: [], errors: ['reports.shipped: the bundle failed'] };
  }
  if (keepsProbes(text))
    return { records: [], errors: ['reports.shipped: the bundle keeps a work probe'] };
  let m: ShippedModule;
  try {
    m = await loadShipped(text);
  } catch {
    return { records: [], errors: ['reports.shipped: the bundle does not load'] };
  }
  let rt: CellsRuntime;
  try {
    rt = shippedRuntime(m);
  } catch {
    return { records: [], errors: ['reports.shipped: the bundle has no index probe'] };
  }
  return { records: await runCases(SHIPPED_CASES, rt), errors: [] };
}
