/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Order x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) from the current
// dependencies. A file's x:calcChain and x:c (CT_CalcChain and CT_CalcCell,
// 18.6.2, 18.6.1 and 18.17.6.4) can describe an earlier revision. Neither
// the chain nor a stored x:v (ST_Xstring, 18.3.1.96) proves an input current.
import { GraphStopped, type GraphBudget } from './budget';
import type { GraphRevision } from './revision';

type Frame = Pick<GraphRevision, 'index' | 'dirty'>;

export interface OrderRequest {
  /** Omit for dirty workbook calculation. An empty scope requests nothing. */
  readonly targets?: Iterable<number>;
  /** Include every formula, even with proof. */
  readonly full?: boolean;
  /** Omit these formulas even during a full automatic calculation. */
  readonly deferred?: ReadonlySet<number>;
  /** Scope the starting wave, never its prerequisites. */
  readonly dirtySheet?: string;
  /** Formulas that a work limit refused. Calculate them and their readers again. */
  readonly retry?: Iterable<number>;
  /** Force the requested cells only. Valid prerequisites can still supply proof. */
  readonly forceTargets?: boolean;
  /** Only a result with unchanged dependencies can supply proof. */
  readonly verified?: (id: number) => boolean;
  /** A proven circular reference. The first result of one of its inputs cannot end it. */
  readonly circular?: (id: number) => boolean;
  /** A tentative set of reads during dynamic discovery. */
  readonly reads?: (
    id: number
  ) => readonly import('../formula-engine/graph').FormulaInput[] | undefined;
}

export interface CalculationStep {
  readonly kind: 'formula' | 'cycle';
  readonly members: readonly number[];
}

export interface CalculationOrder {
  readonly required: ReadonlySet<number>;
  /** Possible reads. The executor checks selected branches and dynamic targets. */
  readonly steps: readonly CalculationStep[];
  /** The volatile formulas and all their readers, unless the request names every formula. */
  readonly volatile?: ReadonlySet<number>;
  /** The `retry` formulas that no volatile formula is known to start again. */
  readonly lasting: ReadonlySet<number>;
}

interface Component {
  readonly members: number[];
  readonly readers: Component[];
  pending: number;
}

interface Vertex {
  readonly id: number;
  readonly inputs: ReadonlySet<number>;
  rank: number;
  low: number;
  group?: Component;
}

// A small ready queue ordered by worksheet, row and column. Compare on each
// move. IDs and insertion order can both change on formula replacement.
class Ready {
  readonly ids: number[] = [];
  constructor(private readonly before: (a: number, b: number) => boolean) {}

  add(id: number) {
    const a = this.ids;
    let i = a.length;
    while (i > 0) {
      const parent = Math.floor((i - 1) / 2);
      if (!this.before(id, a[parent]!)) break;
      a[i] = a[parent]!;
      i = parent;
    }
    a[i] = id;
  }

  take(): number {
    const a = this.ids;
    const first = a[0]!;
    const last = a.pop()!;
    if (a.length) {
      let i = 0;
      while (i * 2 + 1 < a.length) {
        let child = i * 2 + 1;
        if (child + 1 < a.length && this.before(a[child + 1]!, a[child]!)) child++;
        if (!this.before(a[child]!, last)) break;
        a[i] = a[child]!;
        i = child;
      }
      a[i] = last;
    }
    return first;
  }
}

/** Tarjan's algorithm. Keep the unfinished calls separate from the open components. */
function* components(nodes: Map<number, Vertex>, ready: Ready): Generator<void, Component[]> {
  const groups: Component[] = [];
  const path: { node: Vertex; next: Iterator<number> }[] = [];
  const open: Vertex[] = [];
  let rank = 0;
  function enter(node: Vertex) {
    node.low = node.rank = rank++;
    open.push(node);
    path.push({ node, next: node.inputs.values() });
  }
  for (const root of nodes.values()) {
    yield;
    if (root.rank !== -1) continue;
    enter(root);
    while (path.length) {
      yield;
      const { node, next } = path[path.length - 1]!;
      const edge = next.next();
      if (!edge.done) {
        const input = nodes.get(edge.value)!;
        if (input.rank === -1) enter(input);
        else if (!input.group) node.low = Math.min(node.low, input.rank);
        continue;
      }
      path.pop();
      const parent = path[path.length - 1]?.node;
      if (parent) parent.low = Math.min(parent.low, node.low);
      if (node.rank !== node.low) continue;
      // A single member needs no ordering comparisons. Keep the two work steps
      // for removing that member and recording it, including a self-reference.
      if (open[open.length - 1] === node) {
        yield;
        open.pop();
        node.group = { members: [node.id], pending: 0, readers: [] };
        groups.push(node.group);
        yield;
        continue;
      }
      const group: Component = { members: [], pending: 0, readers: [] };
      groups.push(group);
      for (;;) {
        yield;
        const member = open.pop()!;
        member.group = group;
        ready.add(member.id);
        if (member === node) break;
      }
      while (ready.ids.length) {
        yield;
        group.members.push(ready.take());
      }
    }
  }
  return groups;
}

function* plan(
  { index, dirty }: Frame,
  request: OrderRequest,
  budget: GraphBudget
): Generator<void, CalculationOrder> {
  const {
    circular,
    full,
    targets,
    verified,
    reads: discover,
    deferred,
    forceTargets,
    dirtySheet,
  } = request;
  const required = new Set<number>();
  /** These can have a new result without an edit. */
  const volatile = new Set<number>();
  let unedited: ReadonlySet<number> | undefined;
  const retried: number[] = [];
  // A scoped request can omit unrelated readers. Their proofs cannot be
  // used to cut a path from a volatile input to a requested cell.
  function* collectVolatile() {
    if (dirty.size === index.size) return;
    const add = (id: number) => {
      if (!unedited || !circular?.(id)) volatile.add(id);
    };
    index.matching('volatile', budget, add);
    for (const id of volatile) {
      yield;
      index.readers(index.formula(id).ref, budget, add);
    }
    unedited = new Set(volatile);
    for (const id of request.retry ?? []) {
      yield;
      retried.push(id);
      add(id);
    }
    for (const id of volatile) {
      yield;
      if (!unedited.has(id)) index.readers(index.formula(id).ref, budget, add);
    }
  }

  function requireInput(id: number, force = false): boolean {
    if (deferred?.has(id)) return false;
    if (required.has(id)) return true;
    const formula = index.formula(id);
    if (
      !full &&
      !force &&
      !dirty.has(id) &&
      !volatile.has(id) &&
      formula.available &&
      formula.tree &&
      verified?.(id)
    )
      return false;
    if (required.size >= budget.limits.formulas) throw new GraphStopped('formulas');
    required.add(id);
    return true;
  }
  if (full && dirty.size !== index.size) index.forEach(budget, requireInput);
  else if (!full && targets !== undefined) {
    // Defer this walk until there is a target and proof could cut the path.
    let checkVolatile = !!verified;
    for (const id of targets) {
      yield;
      if (checkVolatile) {
        yield* collectVolatile();
        checkVolatile = false;
      }
      requireInput(id, forceTargets);
    }
  } else {
    yield* collectVolatile();
    for (const ids of [dirty, volatile]) {
      for (const id of ids) {
        yield;
        if (dirtySheet === undefined || index.formula(id).ref.sheet === dirtySheet)
          requireInput(id);
      }
    }
  }

  // Set iteration appends newly discovered inputs. A range can intersect
  // many formulas, and overlapping references can name the same input.
  // With ordinary input cells as the only precedents, there is no formula edge.
  // Share the empty set within this plan. Keep a distinct set for each reader.
  const noEdges: ReadonlySet<number> = new Set();
  const nodes = new Map<number, Vertex>();
  for (const id of required) {
    yield;
    let inputs: Set<number> | undefined;
    const include = (input: number) => {
      budget.step();
      if (!inputs?.has(input) && requireInput(input)) {
        budget.charge('graph-references', 1);
        (inputs ??= new Set()).add(input);
      }
    };
    const reads = discover?.(id);
    if (reads) {
      for (const input of reads) {
        yield;
        for (const area of input.areas) index.inArea(input.sheet, area, budget, include);
      }
    } else index.prerequisites(id, budget, include);
    nodes.set(id, { id, inputs: inputs ?? noEdges, rank: -1, low: -1 });
  }
  // A possible read of a refused call is no input here. It can name a volatile formula that the
  // call never reads.
  const lasting = new Set<number>();
  if (!unedited?.size) retried.length = 0;
  for (const id of retried) {
    yield;
    const inputs = nodes.get(id)?.inputs;
    if (!inputs || index.formula(id).volatile) continue;
    lasting.add(id);
    for (const input of inputs) {
      yield;
      if (!unedited?.has(input)) continue;
      lasting.delete(id);
      break;
    }
  }
  // Independent formulas in x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40)
  // already in worksheet order need no component search or priority queue.
  // Check the current positions. An edit can change the order of formula IDs.
  let previous: number | undefined;
  let ordered = true;
  for (const node of nodes.values()) {
    yield;
    if (node.inputs.size || (previous !== undefined && index.compare(previous, node.id) >= 0)) {
      ordered = false;
      break;
    }
    previous = node.id;
  }
  if (ordered) {
    const steps: CalculationStep[] = [];
    for (const id of required) {
      yield;
      steps.push({ kind: 'formula', members: [id] });
    }
    return { required, steps, volatile: unedited, lasting };
  }
  const ready = new Ready((a, b) => {
    budget.step();
    return index.compare(a, b) < 0;
  });
  const groups = yield* components(nodes, ready);
  // Count each crossing edge in both directions. Multiple edges between
  // two components retire together when all members of the input finish.
  for (const node of nodes.values()) {
    yield;
    const reader = node.group!;
    for (const id of node.inputs) {
      yield;
      const input = nodes.get(id)!.group!;
      if (input === reader) continue;
      input.readers.push(reader);
      reader.pending++;
    }
  }
  for (const group of groups) {
    yield;
    if (!group.pending) ready.add(group.members[0]!);
  }
  const steps: CalculationStep[] = [];
  while (ready.ids.length) {
    yield;
    const first = nodes.get(ready.take())!;
    const { members, readers } = first.group!;
    const cycle = members.length > 1 || first.inputs.has(first.id);
    steps.push({ kind: cycle ? 'cycle' : 'formula', members });
    for (const reader of readers) {
      yield;
      if (--reader.pending === 0) ready.add(reader.members[0]!);
    }
  }
  if (steps.length !== groups.length) throw new GraphStopped('invalid-source');
  return { required, steps, volatile: unedited, lasting };
}

/** One meter for the entire job, including sparse lookups, comparisons and repeated passes. */
export function* schedule(
  frame: Frame,
  request: OrderRequest,
  budget: GraphBudget
): Generator<void, CalculationOrder> {
  budget.check();
  const work = plan(frame, request, budget);
  let checkpoint = budget.visits;
  for (;;) {
    const step = work.next();
    if (step.done) {
      budget.check();
      return step.value;
    }
    budget.step();
    if (budget.visits - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = budget.visits;
    }
  }
}
