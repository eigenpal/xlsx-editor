// The diagnostics of the action work checks stay out of shipped code (design.md, "Initial
// measurements and missing counters": "Verify their absence in built packages"; diagnostics.md,
// "Evidence boundaries"). A fast check from the sources, with no package build:
// - no package source imports the test-side folders of `scripts/bench/`;
// - each core entry, bundled with the shipping define of `packages/core/tsup.config.ts`
//   (`__XLSX_SHIPPING__` as `true`, with syntax minification), holds no work probe call, no work
//   counter name and no test recorder;
// - each core entry, bundled for shipping, declares no top-level state that a test recorder reads
//   and holds no stack capture (`scripts/lib/shipped-diagnostics.mjs`, task 4.4);
// - positive controls: the same entry bundled without the define still holds the work probe; each
//   recorder module, bundled without the define, declares all of its state; the parse finds a
//   top-level name and a stack capture, never a local variable of the same name; a recorder is
//   found in each form, with the state that it reads through the helpers of its module; a
//   recorder in a form that cannot be followed is refused; and a stack capture stays found after
//   the shipping bundle rewrites it.
// `scripts/check-package-artifacts.mjs` checks the real built artifacts after `build:packages`.

import { describe, expect, test } from 'bun:test';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative } from 'node:path';
import {
  packageSources as sourcesBelow,
  recorderState,
  shippedDiagnostics,
  stackCaptures,
  topLevelNames,
} from '../../lib/shipped-diagnostics.mjs';

const ROOT = join(import.meta.dir, '../../..');

/** What a shipped bundle must not hold. */
const DIAGNOSTICS =
  /countWork|workProbeTestRecorder|blockedCellsVisits|TestRecorder\b|scripts\/bench/;

/** The core entries: one for each lane subpath, and the package root. */
const CORE_ENTRIES = [
  'index.ts',
  'store/index.ts',
  'cascade/index.ts',
  'layout/index.ts',
  'output/index.ts',
  'editor/index.ts',
  'contracts/index.ts',
  'automation/index.ts',
].map((p) => join(ROOT, 'packages/core/src', p));

async function bundle(entry: string, shipping: boolean): Promise<string> {
  const result = await Bun.build({
    entrypoints: [entry],
    target: 'browser',
    define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
    minify: { syntax: true, whitespace: false, identifiers: false },
    // Only the sources of this repository matter here; installed packages stay out.
    packages: 'external',
    external: ['module'],
  });
  if (!result.success) throw new Error(`the bundle of ${relative(ROOT, entry)} failed`);
  return (await Promise.all(result.outputs.map((o) => o.text()))).join('\n');
}

/** Every source file of the packages, without the tests. */
const packageSources = (): string[] => sourcesBelow(ROOT);

/** The test recorders of the packages and the state that each one reads. */
const RECORDERS = recorderState(ROOT);

describe('the action diagnostics stay out of shipped code', () => {
  test('no package source imports a test-side bench folder', () => {
    const offenders = packageSources().filter((f) =>
      /from\s+['"][^'"]*scripts\/bench|import\(\s*['"][^'"]*scripts\/bench/.test(
        readFileSync(f, 'utf8')
      )
    );
    expect(offenders.map((f) => relative(ROOT, f))).toEqual([]);
  });

  test('each core entry, bundled for shipping, holds no work probe or test recorder', async () => {
    for (const entry of CORE_ENTRIES) {
      const code = await bundle(entry, true);
      const found = DIAGNOSTICS.exec(code)?.[0];
      expect([relative(ROOT, entry), found]).toEqual([relative(ROOT, entry), undefined]);
      // No counter, registry or test limit of a recorder, and no stack capture.
      expect([relative(ROOT, entry), shippedDiagnostics(code, RECORDERS)]).toEqual([
        relative(ROOT, entry),
        [],
      ]);
    }
  });

  test('the recorders are found, each with the state that it reads', () => {
    expect(RECORDERS.length).toBeGreaterThanOrEqual(12);
    for (const r of RECORDERS) expect([r.recorder, r.state.length > 0]).toEqual([r.recorder, true]);
    expect(RECORDERS.find((r) => r.recorder === 'historyTestRecorder')?.state).toEqual([
      'histories',
      'testGrowth',
      'testLimit',
      'testReuse',
    ]);
  });

  test('positive control: each recorder module, bundled for development, declares its state', async () => {
    for (const r of RECORDERS) {
      const code = await bundle(join(ROOT, r.file), false);
      const names = shippedDiagnostics(code, [r]).map((f) => f.split(' ')[1]);
      expect([r.file, [...new Set(names)].sort()]).toEqual([r.file, [...r.state]]);
    }
  });

  test('positive control: the parse finds top-level state and stack captures only', () => {
    const recorder = { file: 'm.ts', recorder: 'mTestRecorder', state: ['hits'] };
    expect(shippedDiagnostics('var a = 1, hits2 = 0;', [recorder])).toEqual(['m.ts hits (hits2)']);
    expect(shippedDiagnostics('function f() { let hits = 0; return hits; }', [recorder])).toEqual(
      []
    );
    expect(shippedDiagnostics('var hitsTotal = "hits = 1";', [recorder])).toEqual([]);
    expect([...topLevelNames('var { a, b: [c] } = o; class K {} function g() {}')].sort()).toEqual([
      'K',
      'a',
      'c',
      'g',
    ]);
    for (const capture of [
      'Error.captureStackTrace(this)',
      'Error["prepareStackTrace"] = f;',
      'const s = new Error().stack;',
      'const s = Error(String(1)).stack;',
      'const s = (0, Error)(f(g(1))).stack;',
      'const s = new TypeError(`${a}`)?.stack;',
      'const e = new Error(); let s = e.stack;',
      'let e; e = Error("x"); f(e["stack"]);',
      'Error.stackTraceLimit = 50;',
      'e.stack.split("\\n")',
      'e.stack?.split("\\n")',
      'const { stack } = new Error();',
      'let { stack: text } = Error();',
      'const e = new Error(); const { "stack": text } = e;',
      'let s; ({ stack: s } = new Error());',
      'const e = Error(); const v = e; f(v.stack);',
      // A parameter default, a computed key, an array pattern, a catch clause and a helper.
      'function f(e = new Error()) { return e.stack; }',
      'function f({ stack } = new Error()) { return stack; }',
      'const { ["stack"]: s } = new Error();',
      'const [e] = [new Error()]; f(e.stack);',
      'let s; [{ stack: s }] = [new Error()];',
      'try { g(); } catch (e) { f(e.stack); }',
      'try { g(); } catch ({ stack }) { f(stack); }',
      'function fresh() { return new Error(); } f(fresh().stack);',
      'const fresh = () => Error("x"); const e = fresh(); f(e.stack);',
      'const make = () => fresh(); function fresh() { return new Error(); } f(make().stack);',
      // Data flow that the names do not follow: the check counts each `stack` read that is not
      // a parser stack.
      'function f(input) { const e = input ?? new Error(); return e.stack; }',
      'function f(d) { return (d ? new Error("d") : new Error()).stack; }',
      'function f() { const { error } = { error: new Error() }; return error.stack; }',
      'function f({ error = new Error() } = {}) { return error.stack; }',
      'function f() { return format(new Error()); } function format(err) { return err.stack; }',
      'function f() { const ctx = { error: new Error() }; return ctx.error.stack; }',
      'const e = make(); let s = e.stack;',
      'const { stack } = tokens;',
      // Without a declared parser stack, an array read counts too.
      'r.stack.push(c);',
      'const e = new Error(); function f(e) { return e.stack; }',
      // A parser stack in the file does not hide the stack of an error.
      'class R { stack = []; } const e = new Error(); f(e.stack.length);',
      'class R { stack = []; } const s = new Error().stack[0];',
      'class R { stack = []; } function f(i) { return (i ?? new Error()).stack.length; }',
      'class R { stack = []; } function f(d, e) { return (d ? new Error() : e).stack[0]; }',
      // Only a parser receiver is exempt: an unknown receiver, a property, a helper parameter
      // that a call gives an error, and a nested assignment pattern count.
      'class R { stack = []; } r.stack.push(c);',
      'class R { stack = []; } function f() { const ctx = { error: new Error() }; return ctx.error.stack?.length; }',
      'class R { stack = []; } function f() { return g(new Error()); } function g(err) { return err.stack?.length; }',
      'class R { stack = []; } function g(x) { return x.stack.length; } g(new R()); g(new Error());',
      'class R { stack = []; } function g(x) { return x.stack.length; } g(new R()); g(y ?? new Error());',
      'class R { stack = []; } function g(x) { return x.stack[0]; } g(new R()); g(c ? new Error() : y);',
      'function f() { let text; ({ error: { stack: text } } = { error: new Error() }); return text; }',
      'let s; [{ a: { stack: s } }] = [g()];',
    ])
      expect({ capture, found: stackCaptures(capture).length }).toEqual({ capture, found: 1 });
    // The formula tokenizer keeps a bracket stack: not a call stack. Text in strings and
    // comments is not code.
    for (const other of [
      // Parser stacks: a file that declares an array `stack` reads it as an array.
      'class R { stack: number[] = []; } const r = new R(); r.stack.push(c); r.stack.length > 1; r.stack.pop();',
      'class R { stack = []; } const r = new R(); f(r.stack[r.stack.length - 1]); r.stack.at(-1);',
      // A helper that its callers give a parser, as the formula tokenizer does.
      'class R { stack = []; } function step(r) { r.stack.push(1); return r.stack.length; } const r = new R(); step(r);',
      'class P { stack = []; read() { const { xml, stack } = this; stack.pop(); } }',
      'function R() { this.stack = []; } R.prototype.f = function () { return this.stack.length; };',
      'const state = { stack: [] }; state.stack.push(1);',
      'const t = "new Error().stack"; // Error.captureStackTrace(this)',
      'const { push } = new Error();',
    ])
      expect({ other, found: stackCaptures(other) }).toEqual({ other, found: [] });
  });

  test('positive control: a recorder is found in each form, with the state that it reads', () => {
    // A declared recorder, a recorder in a variable, one that reads its state through a helper
    // of the module, and one that returns a helper and a set: each state is found.
    const dir = mkdtempSync(join(tmpdir(), 'recorder-forms-'));
    try {
      const src = join(dir, 'packages', 'p', 'src');
      mkdirSync(src, { recursive: true });
      const head =
        'const counts = new Map<string, number>(); export const next = () => counts.size;';
      const forms: Record<string, string> = {
        declared: 'export function aTestRecorder() { return counts; }',
        arrow: 'export const bTestRecorder = () => counts;',
        indirect:
          'function get() { return counts; } export function cTestRecorder() { return { get }; }',
        partial:
          'const hits = new Set(); const get = () => counts; export const dTestRecorder = () => ({ get, hits });',
        members:
          'const summaries = new WeakMap(); export const eTestRecorder = () => ({ summaries: counts.summaries });',
        computed: 'const key = "a"; export const fTestRecorder = () => ({ [key]: counts[key] });',
        object: 'const { hits } = { hits: new Set() }; export const gTestRecorder = () => hits;',
        array: 'const [hits] = [new Set()]; export const hTestRecorder = () => hits;',
        parameter: 'export function iTestRecorder(c = counts) { return c; }',
        getter:
          'function get(c = counts) { return c.size; } export const jTestRecorder = () => ({ get });',
        typed: 'export const kTestRecorder = (() => counts) satisfies () => unknown;',
      };
      for (const [name, code] of Object.entries(forms))
        writeFileSync(join(src, `${name}.ts`), `${head} ${code}`);
      const found = recorderState(dir).map((r) => [r.recorder, r.state]);
      expect(found.sort()).toEqual([
        ['aTestRecorder', ['counts']],
        ['bTestRecorder', ['counts']],
        ['cTestRecorder', ['counts']],
        ['dTestRecorder', ['counts', 'hits']],
        ['eTestRecorder', ['counts']],
        ['fTestRecorder', ['counts', 'key']],
        ['gTestRecorder', ['hits']],
        ['hTestRecorder', ['hits']],
        ['iTestRecorder', ['counts']],
        ['jTestRecorder', ['counts']],
        ['kTestRecorder', ['counts']],
      ]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('positive control: state that other state holds, and recorders in each script kind, are found', () => {
    // State in an object, an array or a method of an object that a recorder returns is state
    // too, and a recorder in a .tsx, .mts or .js source is read like one in a .ts source, with
    // its markup.
    const dir = mkdtempSync(join(tmpdir(), 'recorder-held-'));
    try {
      const src = join(dir, 'packages', 'p', 'src');
      mkdirSync(src, { recursive: true });
      const head =
        'const counts = new Map(); const hits = new Set(); export const next = () => counts.size;';
      const forms: [string, string][] = [
        [
          'object.ts',
          'const held = { counts }; export function aTestRecorder() { return { held, hits }; }',
        ],
        [
          'array.ts',
          'const held = [counts]; export function bTestRecorder() { return { held, hits }; }',
        ],
        [
          // The name of a method is not the variable `read`.
          'method.ts',
          'const read = new Set(); const held = { read() { return counts; } }; export function cTestRecorder() { return { held, hits }; }',
        ],
        [
          // A class that the recorder reads is state, with what its members read; a type is not.
          'class.ts',
          'import { Counts } from "./types"; class Held { static read(): Counts { return counts; } } export function gTestRecorder() { return { read: Held.read, hits }; }',
        ],
        [
          // Markup that a parse without it misreads.
          'view.tsx',
          'export const View = () => <i title={String(counts.size)} />; export function dTestRecorder() { return { hits, view: <b>{counts.size}</b> }; }',
        ],
        ['module.mts', 'export function eTestRecorder() { return { counts, hits }; }'],
        ['plain.js', 'export function fTestRecorder() { return { counts, hits }; }'],
      ];
      for (const [file, code] of forms) writeFileSync(join(src, file), `${head} ${code}`);
      const found = recorderState(dir).map((r) => [r.recorder, r.state]);
      expect(found.sort()).toEqual([
        ['aTestRecorder', ['counts', 'held', 'hits']],
        ['bTestRecorder', ['counts', 'held', 'hits']],
        ['cTestRecorder', ['counts', 'held', 'hits']],
        ['dTestRecorder', ['counts', 'hits']],
        ['eTestRecorder', ['counts', 'hits']],
        ['fTestRecorder', ['counts', 'hits']],
        ['gTestRecorder', ['Held', 'counts', 'hits']],
      ]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('positive control: a recorder in a form whose state cannot be found is refused', () => {
    for (const [file, code] of [
      ['m.ts', 'export const aTestRecorder = make();'],
      ['m.ts', 'export const { bTestRecorder } = recorders;'],
      ['m.ts', 'export class cTestRecorder {}'],
      ['m.ts', 'const make = () => 1; export { make as dTestRecorder };'],
      // The registry can ship even if the build drops the member or the enclosing function.
      ['m.ts', 'export const probes = { visitTestRecorder() { return counts; } };'],
      ['m.ts', 'export const probes = { ["visitTestRecorder"]: () => counts };'],
      ['m.ts', 'export class Probes { static visitTestRecorder() { return counts; } }'],
      ['m.ts', 'export class Probes { static visitTestRecorder = () => counts; }'],
      ['m.ts', 'export class Probes { get visitTestRecorder() { return counts; } }'],
      ['m.ts', 'export class Probes { #visitTestRecorder() { return counts; } }'],
      ['m.ts', 'export namespace P { export function visitTestRecorder() { return counts; } }'],
      ['m.ts', 'export function setup() { const visitTestRecorder = () => counts; }'],
      ['m.ts', 'export function setup() { function visitTestRecorder() { return counts; } }'],
      ['m.ts', 'export const probe = function visitTestRecorder() { return counts; };'],
      ['m.ts', 'probes.visitTestRecorder = () => counts;'],
      ['m.ts', 'probes["visitTestRecorder"] = () => counts;'],
      // State that another module declares.
      [
        'm.ts',
        'import { counts } from "./data"; export function fTestRecorder() { return counts; }',
      ],
      ['m.ts', 'import * as data from "./data"; export const gTestRecorder = () => data.counts;'],
      // The parse does not read the script block of a component file.
      [
        'm.vue',
        '<script setup lang="ts">const counts = new Map(); function eTestRecorder() {}</script>',
      ],
    ]) {
      const dir = mkdtempSync(join(tmpdir(), 'recorder-refused-'));
      try {
        const src = join(dir, 'packages', 'p', 'src');
        mkdirSync(src, { recursive: true });
        writeFileSync(join(src, file!), code!);
        let refusal = '';
        try {
          recorderState(dir);
        } catch (error) {
          refusal = String(error);
        }
        expect({ code, refused: /state is unknown/.test(refusal) }).toEqual({
          code,
          refused: true,
        });
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    }
  });

  test('positive control: a stack capture stays found in a shipping bundle', async () => {
    // Each source, bundled as the core entries are: the minifier rewrites the code, and the
    // parse of the bundle still finds the capture.
    const dir = mkdtempSync(join(tmpdir(), 'stack-capture-'));
    try {
      for (const [i, code] of [
        'export const trace = () => new Error().stack;',
        'export const trace = () => { const e = new Error(); return e.stack; };',
        'export const trace = (n: number) => new Error(String(n)).stack;',
        'export const trace = () => new Error().stack?.split("\\n");',
        'export const limit = () => { Error.stackTraceLimit = 50; };',
        'export const trace = () => { const { stack } = new Error(); return stack; };',
        'export const trace = () => { const { stack: text } = new Error(); return text; };',
        'export function trace(error = new Error()) { return error.stack; }',
        'export function trace() { const { ["stack"]: frames } = new Error(); return frames; }',
        'export function trace() { const [error] = [new Error()]; return error.stack; }',
        'export function trace() { try { throw new Error(); } catch (error) { return error.stack; } }',
        'export function trace() { return fresh().stack; } function fresh() { return new Error(); }',
        // In a file with a parser stack too, and in a nested assignment pattern.
        'export function trace() { return format(new Error()); } function format(err: Error) { return err.stack?.length; } export class Parser { stack = []; }',
        'export function trace() { const ctx = { error: new Error() }; return ctx.error.stack?.length; } export class Parser { stack = []; }',
        'export function trace() { let text; ({ error: { stack: text } } = { error: new Error() }); return text; }',
      ].entries()) {
        const entry = join(dir, `trace-${i}.ts`);
        writeFileSync(entry, code);
        const found = shippedDiagnostics(await bundle(entry, true), []);
        expect({ code, found: found.length > 0 }).toEqual({ code, found: true });
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('positive control: without the shipping define, the store entry holds the work probe', async () => {
    const code = await bundle(join(ROOT, 'packages/core/src/store/index.ts'), false);
    expect(code).toMatch(/countWork/);
  });
});
