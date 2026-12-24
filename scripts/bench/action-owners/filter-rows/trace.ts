// Observes each call of `sheetIndex` and `workbookIndex` that the row notices make, the warm ones
// too, and names the source call that made it.
//
// Both readers look in a `WeakMap` cache first: `sheetIndex` by the part, `workbookIndex` by the
// package. A warm read touches nothing else, so a build counter does not see it. While a trace
// runs, `WeakMap.prototype.get` also reads the call stack for such a key, and keeps the call when
// the reader is the direct caller. The lookup and its answer do not change. The trace is
// synchronous, and it puts each method back before it returns.
//
// The stack gives the units of the source files between the reader and the exported function, with
// the place of each call. The position of that place among the calls of the unit gives the site, so
// no line number is stored here. A call that is not a known site is an error.
//
// A call that ends a function, `return helper(...)`, takes the frame of that function off the stack.
// The source then names the function: only one unit can end with that helper. A method of a class
// is the last unit of its chain, because the inventory follows no call through `this`.
//
// A read then uses its index. `cells.get` gives the cells that it looks up, `byCol` of a row record
// gives the rows that it visits, and `cells.values` gives the cells that it walks. The builds and
// the cells that they index come from the recorder of `sheetIndex`. A build belongs to the call that
// found no index.
//
// A helper can keep its answer for a sheet revision (`SiteGroup.keeps`). The trace also sees its
// lookup in that cache. A lookup with no reader call after it is a call that `kept` answered: its
// site ran, and it read no index.

import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import ts from 'typescript';
import { formatCellRef } from '../../../../packages/core/src/store/index.ts';
import {
  keyAddress,
  rowsBetween,
  sheetIndexTestRecorder,
  type RowRecord,
  type SheetIndex,
} from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { parse } from '../../action-inventory/syntax.ts';
import { NOTICE_SITES, type SiteGroup, type SiteSpec } from './sites.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
const STORE = 'packages/core/src/store/workbook';
const READERS = {
  sheetIndex: `${STORE}/sheet-index.ts`,
  workbookIndex: `${STORE}/workbook-index.ts`,
} as const;
type Reader = keyof typeof READERS;

/** One call of a reader. */
export interface Read {
  /** The sites of the call, from the call of the reader to the exported function. */
  readonly sites: readonly string[];
  /** The indexes that the call built, 0 or 1, and the cells that a sheet index read for it. */
  readonly builds: number;
  readonly cells: number;
  /** The cells that the caller looked up, such as `Report!B2`. */
  readonly at: string;
  /** The rows whose cells the caller visited, such as `2-5`. */
  readonly rows: string;
  /** The cells of a walk over the whole sheet, when the caller made one. */
  readonly walked?: number;
  /** A helper had the answer for this sheet revision, so the call read no index. */
  readonly kept?: true;
}

/** The place of a call: its line and its column, from 1. */
type Place = readonly [line: number, column: number];

/** A top-level declaration or a method of a source file, with the places of its calls by callee. */
interface Unit {
  readonly name: string;
  readonly first: number;
  readonly last: number;
  /** No unit of the file comes after this one: it is exported, or a method. */
  readonly ends: boolean;
  readonly calls: ReadonlyMap<string, readonly Place[]>;
  /** The callees of `return callee(...)`, by the position of the call in `calls`. */
  readonly tails: ReadonlyMap<string, readonly number[]>;
}

function unitsOf(file: string): Unit[] {
  const source = parse(file, readFileSync(resolve(ROOT, file), 'utf8'));
  const placeOf = (pos: number): Place => {
    const { line, character } = source.getLineAndCharacterOfPosition(pos);
    return [line + 1, character + 1];
  };
  const units: Unit[] = [];
  const add = (name: string, s: ts.Node, ends: boolean) => {
    const calls = new Map<string, Place[]>();
    const tails = new Map<string, number[]>();
    const visit = (n: ts.Node): void => {
      if (ts.isCallExpression(n) && ts.isIdentifier(n.expression)) {
        const callee = n.expression.text;
        const places = calls.get(callee) ?? [];
        if (ts.isReturnStatement(n.parent))
          tails.set(callee, [...(tails.get(callee) ?? []), places.length]);
        places.push(placeOf(n.expression.getStart(source)));
        calls.set(callee, places);
      }
      ts.forEachChild(n, visit);
    };
    visit(s);
    const [[first], [last]] = [placeOf(s.getStart(source)), placeOf(s.end)];
    units.push({ name, first, last, ends, calls, tails });
  };
  for (const s of source.statements) {
    if (ts.isClassDeclaration(s)) {
      for (const m of s.members)
        if (m.name) add(`${s.name!.text}.${m.name.getText(source)}`, m, true);
      continue;
    }
    const name = ts.isFunctionDeclaration(s)
      ? s.name?.text
      : ts.isVariableStatement(s)
        ? s.declarationList.declarations.map((d) => d.name.getText(source)).join()
        : undefined;
    if (!name) continue;
    const modifiers = ts.canHaveModifiers(s) ? ts.getModifiers(s) : undefined;
    add(name, s, !!modifiers?.some((m) => m.kind === ts.SyntaxKind.ExportKeyword));
  }
  return units;
}

const units = new Map<string, readonly Unit[]>();
/** The units of a source file, read once. */
function unitsIn(file: string): readonly Unit[] {
  let known = units.get(file);
  if (!known) units.set(file, (known = unitsOf(file)));
  return known;
}

interface Frame {
  readonly file: string;
  readonly name: string;
  readonly line: number;
  readonly column?: number;
}

/** The frames of the source tree on the stack of the caller, nearest first. */
function framesHere(): Frame[] {
  const limit = Error.stackTraceLimit;
  Error.stackTraceLimit = 64;
  const text = new Error('trace').stack ?? '';
  Error.stackTraceLimit = limit;
  const out: Frame[] = [];
  for (const line of text.split('\n')) {
    const at = /^\s*at (?:(.*?) \()?(\/[^()]*?):(\d+):(\d+)\)?$/.exec(line);
    if (!at || !at[2]!.startsWith(`${ROOT}/`)) continue;
    const name = (at[1] ?? '').replace(/^async /, '');
    out.push({
      file: at[2]!.slice(ROOT.length + 1),
      name,
      line: Number(at[3]),
      column: Number(at[4]),
    });
  }
  return out;
}

/**
 * The sites of `group` in a reader call with these frames, or none when another module made the
 * call.
 */
export function sitesOf(
  reader: Reader,
  frames: readonly Frame[],
  { files, sites: known }: SiteGroup = NOTICE_SITES
): string[] {
  const [first] = frames;
  if (!first || !files.includes(first.file)) return [];
  const own = unitsIn(first.file);
  const sites: string[] = [];
  /** The callee of the next frame: the reader, then the unit that called it. */
  let callee: string = reader;
  let inner: Unit | undefined;
  const callsOf = (unit: Unit): readonly SiteSpec[] => {
    const helper = callee === reader ? null : callee;
    return known.filter(
      (s) =>
        s.file === first.file && s.unit === unit.name && s.reader === reader && s.helper === helper
    );
  };
  const take = (unit: Unit, site: string) => {
    sites.push(site);
    inner = unit;
    callee = unit.name;
  };
  /** The unit that ended with a call of `callee`, whose frame is gone. */
  const takeEnded = (): boolean => {
    const ended = own.flatMap((unit) => {
      const sites = callsOf(unit);
      const at = unit.tails.get(callee) ?? [];
      return sites.length > 0 ? at.map((k) => ({ unit, site: sites[k] })) : [];
    });
    const [only] = ended;
    if (ended.length !== 1 || !only?.site) return false;
    take(only.unit, only.site.site);
    return true;
  };
  for (const { file, line, column } of frames) {
    // A callback can pass through a function of another module and back.
    if (file !== first.file) continue;
    const unit = own.find((u) => u.first <= line && line <= u.last);
    if (!unit) throw new Error('filter-rows.trace.unit');
    // The frame of a callback and the frame of its unit are one unit. The inner one has the call.
    if (unit === inner) continue;
    while (inner && !inner.ends && callsOf(unit).length === 0 && takeEnded());
    if (inner?.ends) break;
    const here = callsOf(unit);
    const places = unit.calls.get(callee) ?? [];
    const onLine = places.flatMap(([l], k) => (l === line ? [k] : []));
    const found = onLine.length > 1 ? onLine.filter((k) => places[k]![1] === column) : onLine;
    // A call can start above the line that the stack gives, so one call needs no line.
    const site = here.length === 1 && places.length === 1 ? here[0] : here[found[0] ?? -1];
    if (!site || places.length !== here.length || found.length > 1)
      throw new Error(`filter-rows.trace.${unit.name}.${callee}`);
    take(unit, site.site);
  }
  while (inner && !inner.ends && takeEnded());
  // A chain that stops before the end of the file would hide a caller.
  if (!inner?.ends) throw new Error('filter-rows.trace.open');
  return sites;
}

/** Row numbers as runs, such as `2-5 7`, in the order of the visits. */
function runs(rows: readonly number[]): string {
  const out: [number, number][] = [];
  for (const r of rows) {
    const last = out.at(-1);
    if (last && r === last[1] + 1) last[1] = r;
    else out.push([r, r]);
  }
  return out.map(([a, b]) => (a === b ? `${a}` : `${a}-${b}`)).join(' ');
}

/** Run `fn` and give its answer with each reader call of the files of `group`, in order. */
export function traced<T>(
  fn: () => T,
  sheetName: (partName: string) => string,
  group: SiteGroup = NOTICE_SITES
): { readonly answer: T; readonly reads: Read[] } {
  const proto = WeakMap.prototype;
  const { get, set } = proto;
  const work = sheetIndexTestRecorder();
  interface Call {
    readonly sites: readonly string[];
    readonly key: object;
    readonly sheet: string;
    readonly from: readonly [number, number];
    missed: boolean;
    readonly at: string[];
    readonly rows: number[];
    walked: number;
    readonly kept: boolean;
  }
  const calls: (Call & { to?: readonly [number, number] })[] = [];
  /** The newest read of a sheet. A walk of its rows can go on after a read of the workbook index. */
  let sheetCall: Call | undefined;
  const undo: (() => void)[] = [];
  const tapped = new WeakSet<object>();
  let paused = false;
  let looking = false;
  const now = () => [work.builds, work.cells] as const;
  /** The reads of an index belong to the newest call. */
  const watch = (index: SheetIndex) => {
    if (tapped.has(index)) return;
    tapped.add(index);
    const { cells } = index;
    if (!tapped.has(cells)) {
      tapped.add(cells);
      const lookup = cells.get.bind(cells);
      Object.defineProperty(cells, 'get', {
        configurable: true,
        value: (key: number) => {
          const call = calls.at(-1);
          call?.at.push(`${call.sheet}!${formatCellRef(keyAddress(key))}`);
          // A lookup reads one cell of its row. It is no visit of the row.
          looking = true;
          try {
            return lookup(key);
          } finally {
            looking = false;
          }
        },
      });
      undo.push(() => Reflect.deleteProperty(cells, 'get'));
      const walk = cells.values.bind(cells);
      Object.defineProperty(cells, 'values', {
        configurable: true,
        *value() {
          const call = calls.at(-1);
          for (const cell of walk()) {
            if (call) call.walked += 1;
            yield cell;
          }
        },
      });
      undo.push(() => Reflect.deleteProperty(cells, 'values'));
    }
    for (const record of rowsBetween(index, 0, 1_048_575) ?? []) {
      if (tapped.has(record)) continue;
      tapped.add(record);
      const { byCol } = record;
      const own = Object.getOwnPropertyDescriptor(record, 'byCol')!;
      Object.defineProperty(record, 'byCol', {
        configurable: true,
        enumerable: true,
        get(this: RowRecord) {
          if (!looking) sheetCall?.rows.push(this.row + 1);
          return byCol;
        },
      });
      undo.push(() => Object.defineProperty(record, 'byCol', own));
    }
  };
  const quiet = (run: () => void) => {
    paused = true;
    try {
      run();
    } finally {
      paused = false;
    }
  };
  proto.get = function (this: WeakMap<object, unknown>, key: object) {
    const hit = get.call(this, key);
    if (paused || typeof key !== 'object' || key === null) return hit;
    const reader = 'root' in key && 'partName' in key ? 'sheetIndex' : 'workbookIndex';
    if (reader === 'workbookIndex' && !('parts' in key)) return hit;
    // Another cache can have the same keys. Its answers are no index.
    const mark = reader === 'sheetIndex' ? 'sheetData' : 'sheets';
    const isIndex = hit === undefined || (typeof hit === 'object' && hit !== null && mark in hit);
    const canKeep = reader === 'sheetIndex' && group.keeps.length > 0;
    if (!isIndex && !canKeep) return hit;
    quiet(() => {
      const frames = framesHere();
      const at = frames.findIndex((f) => !f.file.endsWith('filter-rows/trace.ts'));
      const caller = frames[at];
      if (!caller) return;
      const kept =
        canKeep && group.files.includes(caller.file) && group.keeps.includes(caller.name);
      const reads = isIndex && caller.file === READERS[reader] && caller.name === reader;
      if (!kept && !reads) return;
      const sites = sitesOf(reader, frames.slice(kept ? at : at + 1), group);
      const lookup = calls.at(-1);
      // The helper had no answer, so its reader call takes the place of its lookup.
      if (lookup?.kept && !kept && lookup.key === key && lookup.sites.join() === sites.join())
        calls.pop();
      const count = now();
      const last = calls.at(-1);
      if (last) last.to ??= count;
      const sheet = 'partName' in key ? sheetName(String(key.partName)) : '';
      const missed = !kept && !hit;
      const call = { sites, key, sheet, from: count, missed, kept, at: [], rows: [], walked: 0 };
      calls.push(call);
      if (sheet && !kept) sheetCall = call;
      if (hit && !kept && reader === 'sheetIndex' && sites.length > 0) watch(hit as SheetIndex);
    });
    return hit;
  } as typeof get;
  proto.set = function (this: WeakMap<object, unknown>, key: object, value: unknown) {
    const out = set.call(this, key, value);
    const call = calls.at(-1);
    if (!paused && call?.missed && call.key === key && call.sites.length > 0)
      if (typeof value === 'object' && value !== null && 'sheetData' in value)
        quiet(() => watch(value as SheetIndex));
    return out;
  } as typeof set;
  let answer: T;
  try {
    answer = fn();
  } finally {
    proto.get = get;
    proto.set = set;
    for (const step of undo.reverse()) step();
  }
  const end = now();
  const reads = calls
    .filter((c) => c.sites.length > 0)
    .map((c): Read => {
      const [builds, cells] = c.to ?? end;
      return {
        sites: c.sites,
        builds: c.sheet ? builds - c.from[0] : Number(c.missed),
        cells: cells - c.from[1],
        at: c.at.join(' '),
        rows: runs(c.rows),
        ...(c.walked > 0 && { walked: c.walked }),
        ...(c.kept && { kept: true as const }),
      };
    });
  return { answer, reads };
}
