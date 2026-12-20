// The bounded summary of one engine result of the formula benchmark (workbook-formulas task 7.1,
// design D6). Development-only. A summary binds a timed result to the answer that the work check
// verified: the count of its results and a 53-bit digest of their identity and value. Two runs
// of one workload at one size give equal summaries; a skipped, moved or changed result changes
// the digest. The digest is a check value, not a security hash.
//
// - A run: each result in sheet order, then cell order (row, then column), as its sheet id, its
//   cell reference, its kind and its value (the IEEE 754 bits of a number).
// - A build: the formula count, the reference count; for each formula in index order, its cell,
//   availability, the nodes with their values, operators and text offsets, and each input area;
//   each formula position with its index; and the full-run rank of each formula. A formula
//   replaced by a literal of the same length changes its tree, so it changes the digest.
// The summary reads only the result. Its loops are bounded by the result size, which the engine
// caps (`engine-limits.ts`).
import type { FormulaResult } from '../../../packages/server/src/formula/formula-values';
import type { FormulaGraph } from '../../../packages/server/src/formula-engine/graph';
import type { RunResult } from '../../../packages/server/src/formula-engine/run';

export interface ResultSummary {
  /** Results of a run, or formulas of a build. */
  readonly results: number;
  /** A 53-bit check value, a safe integer. */
  readonly digest: number;
}

/** Two 32-bit FNV-1a lanes with different offsets, joined into 53 bits. */
class Digest {
  readonly #bits = new DataView(new ArrayBuffer(8));
  #a = 0x811c9dc5;
  #b = 0x01000193 ^ 0x5bd1e995;
  #byte(v: number): void {
    this.#a = Math.imul(this.#a ^ (v & 0xff), 0x01000193) >>> 0;
    this.#b = Math.imul(this.#b ^ (v & 0xff), 0x01000193) >>> 0;
    this.#b = (this.#b ^ (this.#b >>> 13)) >>> 0;
  }
  int(v: number): void {
    // Safe integers and negative markers: two 32-bit halves.
    const hi = Math.floor(v / 0x1_0000_0000);
    const lo = v - hi * 0x1_0000_0000;
    for (const part of [hi | 0, lo >>> 0]) for (let s = 0; s < 32; s += 8) this.#byte(part >>> s);
  }
  text(t: string): void {
    this.int(t.length);
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i);
      this.#byte(c);
      this.#byte(c >>> 8);
    }
  }
  number(n: number): void {
    const view = this.#bits;
    view.setFloat64(0, n);
    for (let i = 0; i < 8; i++) this.#byte(view.getUint8(i));
  }
  value(): number {
    return (this.#a & 0x1fffff) * 0x1_0000_0000 + this.#b;
  }
}

const KIND_CODES: Readonly<Record<FormulaResult['kind'], number>> = {
  number: 1,
  string: 2,
  boolean: 3,
  error: 4,
  unsupported: 5,
};

function addResult(d: Digest, r: FormulaResult): void {
  d.int(KIND_CODES[r.kind]);
  switch (r.kind) {
    case 'number':
      d.number(r.value);
      break;
    case 'string':
      d.text(r.text);
      break;
    case 'boolean':
      d.int(r.value ? 1 : 0);
      break;
    case 'error':
      d.text(r.code);
      break;
    case 'unsupported':
      d.text(r.reason);
      d.text(r.subject ?? '');
      break;
  }
}

/** The summary of a done run. The results map holds sheets by id, then cells by A1 text. */
export function summarizeRun(run: Extract<RunResult, { status: 'done' }>): ResultSummary {
  const d = new Digest();
  let results = 0;
  for (const sheet of [...run.results.keys()].sort()) {
    const cells = run.results.get(sheet)!;
    d.text(sheet);
    const refs = [...cells.keys()].map((ref) => ({ ref, key: cellOrder(ref) }));
    refs.sort((a, b) => a.key - b.key || (a.ref < b.ref ? -1 : a.ref > b.ref ? 1 : 0));
    for (const { ref } of refs) {
      d.text(ref);
      addResult(d, cells.get(ref)!);
      results++;
    }
  }
  d.int(results);
  return { results, digest: d.value() };
}

/** Row-major order of an A1 reference such as `AB12`; unknown text sorts last. */
function cellOrder(ref: string): number {
  const m = /^([A-Z]{1,3})(\d{1,7})$/.exec(ref);
  if (!m) return Number.MAX_SAFE_INTEGER;
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
  return Number(m[2]) * 16384 + col;
}

/** The summary of a done build. */
export function summarizeGraph(graph: FormulaGraph): ResultSummary {
  const d = new Digest();
  d.int(graph.formulas.length);
  d.int(graph.references);
  for (const f of graph.formulas) {
    d.text(f.ref.sheet);
    d.int(f.ref.row);
    d.int(f.ref.col);
    d.int(f.available ? 1 : 0);
    const nodes = f.tree?.nodes ?? [];
    d.int(f.tree === null ? -1 : f.tree.root);
    d.int(nodes.length);
    for (const node of nodes) {
      // A token at the same offset can change value or operator. The parser constructs
      // plain nodes in field order. Include their operands, constants and reference ends.
      if (node.kind === 'number') {
        d.text(node.kind);
        d.int(node.start);
        d.number(node.value);
      } else if (node.kind === 'binary') {
        d.text(node.kind);
        d.int(node.start);
        d.text(node.op);
        d.int(node.left);
        d.int(node.right);
      } else d.text(JSON.stringify(node));
    }
    d.int(f.inputs.length);
    for (const input of f.inputs) {
      d.text(input.sheet);
      d.int(input.start);
      d.int(input.areas.length);
      for (const a of input.areas) {
        d.int(a.top);
        d.int(a.left);
        d.int(a.bottom);
        d.int(a.right);
      }
    }
  }
  for (const sheet of [...graph.positions.keys()].sort()) {
    const positions = graph.positions.get(sheet)!;
    d.text(sheet);
    for (const key of [...positions.keys()].sort((a, b) => a - b)) {
      d.int(key);
      d.int(positions.get(key)!);
    }
  }
  for (let i = 0; i < graph.rank.length; i++) d.int(graph.rank[i]!);
  return { results: graph.formulas.length, digest: d.value() };
}
