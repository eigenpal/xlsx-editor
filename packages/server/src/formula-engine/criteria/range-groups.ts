/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cells of a shared scan by value, and the cells that meet one criterion. The selection
// criteria of AVERAGEIF (ECMA-376 Part 1, 18.17.7.20) and of the other conditional functions depend
// on the value of a cell only, so equal values need one comparison (`cellMatches`).
//
// - A group is one distinct value: a number, a text with its exact case, a logical value, or an
//   error. It lists its positions in sheet order.
// - A match list holds the groups of one criterion that do not fail. It grows with the scan, so a
//   range that grows by one row compares one new value.
// - An equality reads the groups of one number or of one text without ASCII case. The key of a
//   number is its decimal at 15 digits, so each number that can be open is a candidate too.
// - An order comparison with a number reads each distinct number once. When several criteria do so,
//   the numbers are sorted, and each later criterion takes a part of the sorted list.
// - Some texts give one verdict for every value of the operand: a text with no digit and a text
//   that can read as a number in more than one way against a number, and a text outside ASCII
//   against a text. Each such crowd has one comparison and one list of positions.
//
// Each shortcut only leaves out groups that `cellMatches` fails. `shared-equivalence.test.ts`
// checks that against a comparison of each cell.
import { asciiUpper, isAsciiText, toNumber, type OperandValue } from '../../formula/formula-values';
import type { RunCounter } from '../engine-limits';
import { decimal15 } from '../families/integer-part';
import {
  cellMatches,
  hasDigit,
  isSignedDigits,
  type CellRules,
  type Criterion,
  type Outcome,
} from './criteria';
import {
  keySteps,
  lowerBound,
  type RangeScan,
  type RangeView,
  type SharedRanges,
} from './shared-ranges';

/** One distinct value of a scan and its positions, in sheet order. */
interface Group {
  readonly value: OperandValue;
  readonly positions: number[];
  /** Whether a criterion already compared it. The step that read the cell pays for the first. */
  compared: boolean;
  /** The crowd of a text against a number, and against a text. */
  asNumber: Crowd | undefined;
  asText: Crowd | undefined;
}

/** Texts that give one verdict. Their positions are merged when a call first needs them. */
class Crowd {
  sample: Group | undefined;
  readonly positions: number[] = [];
  /** The text cells that the merge read. */
  read = 0;
}

type Source = Group | Crowd;

/** Groups of one verdict other than false. */
interface Entry {
  readonly source: Source;
  readonly verdict: Outcome;
}

/** The distinct numbers in ascending order. */
interface Sorted {
  readonly groups: readonly Group[];
  readonly values: readonly number[];
  /** The count of the cells before each number of the list, and the cells that it covers. */
  counts: readonly number[];
  cells: number;
}

/** A part of the sorted numbers that meets a criterion: from `low`, before `high`. */
interface Run {
  readonly sorted: Sorted;
  readonly low: number;
  readonly high: number;
  /** The least and the greatest number of the part. A place in the list can change, these cannot. */
  readonly least: number;
  readonly greatest: number;
}

/** The cells of one range that do not fail a criterion. */
export interface Measure {
  /** The cells that match. */
  readonly matched: number;
  /** The cells that match or are open. */
  readonly size: number;
  /** The first open cell: its position, and its verdict. */
  readonly open: { readonly position: number; readonly verdict: Outcome } | undefined;
}

/** The sources that can meet some criteria, and the count of their cells in a range. */
export interface Candidates {
  readonly sources: readonly Source[] | undefined;
  readonly size: number;
  /** Whether each source matches every criterion, so a visit needs no check of them. */
  readonly sure: boolean;
  /** The positions of the sources in the range, once a call merged them. */
  merged?: Positions;
}

/** A part of an ascending list of positions. */
interface Positions {
  readonly list: readonly number[];
  readonly low: number;
  readonly high: number;
}

type Mode = 'number' | 'order' | 'text' | 'each';

/** How the groups of a criterion are found. */
function modeOf(criterion: Criterion): Mode {
  const only = criterion.readings.length === 1 ? criterion.readings[0]! : undefined;
  if (only?.kind !== 'compare') return 'each';
  if (only.operand.kind === 'number')
    return only.op === '=' ? 'number' : only.op === '<>' ? 'each' : 'order';
  return only.op === '=' && only.operand.pattern === null ? 'text' : 'each';
}

/** Whether a number needs its own comparison: it can equal `v` at 15 significant digits. */
const near = (n: number, v: number) =>
  n === v || Math.abs(n - v) <= 1e-13 * Math.max(Math.abs(n), Math.abs(v));

/**
 * One ascending list of several ascending lists. Each item that a merge moves is one step, so the
 * work is the item count times the logarithm of the list count.
 */
export function mergeAscending<T>(
  lists: readonly (readonly T[])[],
  key: (item: T) => number,
  counter: RunCounter
): readonly T[] {
  let current = lists;
  while (current.length > 1) {
    const next: (readonly T[])[] = [];
    for (let i = 0; i < current.length; i += 2) {
      const a = current[i]!;
      const b = current[i + 1];
      if (!b) {
        next.push(a);
        continue;
      }
      counter.step(a.length + b.length);
      const out: T[] = [];
      let x = 0;
      let y = 0;
      while (x < a.length || y < b.length) {
        if (y >= b.length || (x < a.length && key(a[x]!) <= key(b[y]!))) out.push(a[x++]!);
        else out.push(b[y++]!);
      }
      next.push(out);
    }
    current = next;
  }
  return current[0] ?? [];
}

/** The ascending parts of a list, in order. */
function ascendingParts(groups: readonly Group[], counter: RunCounter): Group[][] {
  counter.step(groups.length);
  const parts: Group[][] = [];
  let last = Number.NEGATIVE_INFINITY;
  for (const g of groups) {
    const n = numberOf(g);
    if (parts.length === 0 || n < last) parts.push([]);
    parts[parts.length - 1]!.push(g);
    last = n;
  }
  return parts;
}

const numberOf = (g: Group) => (g.value.kind === 'number' ? g.value.value : 0);

/** The groups that meet one criterion under the rules of one function family. */
export class MatchList {
  /** The verdict of a position with no value. */
  readonly empty: Outcome;
  readonly mode: Mode;
  entries: Entry[] = [];
  readonly verdicts = new Map<Group, Outcome>();
  readonly crowds = new Map<Crowd, Outcome>();
  run: Run | undefined;
  /** Whether a number next to the operand is open, so the sorted list has no matching part. */
  unsorted = false;
  /** The groups of each list that this criterion already compared. */
  numbers = 0;
  texts = 0;
  others = 0;
  bucket = 0;
  /** The last measured range. */
  measured: (Measure & { readonly low: number; readonly high: number }) | undefined;

  constructor(
    readonly id: number,
    readonly criterion: Criterion,
    readonly rules: CellRules,
    counter: RunCounter
  ) {
    this.mode = modeOf(criterion);
    this.empty = cellMatches(criterion, { kind: 'empty' }, rules, counter);
  }

  /** The crowd that decides a text, when the criterion has one for it. */
  crowdOf(group: Group, texts: Crowd): Crowd | undefined {
    if (group.value.kind !== 'string') return undefined;
    if (this.mode === 'number' || this.mode === 'order') return group.asNumber;
    if (this.mode !== 'text') return undefined;
    return this.crowds.has(texts) ? texts : group.asText;
  }

  clear(): void {
    this.entries = [];
    this.verdicts.clear();
    this.crowds.clear();
    this.run = undefined;
    this.unsorted = false;
    this.numbers = this.texts = this.others = this.bucket = 0;
    this.measured = undefined;
  }
}

/** The groups of one scan. */
export class RangeGroups {
  readonly #scan: RangeScan;
  readonly #shared: SharedRanges;
  /** The group of each cell of the scan. */
  readonly #cells: Group[] = [];
  readonly #numbers: Group[] = [];
  readonly #texts: Group[] = [];
  readonly #others: Group[] = [];
  readonly #byNumber = new Map<number, Group>();
  readonly #byText = new Map<string, Group>();
  readonly #byOther = new Map<string, Group>();
  /** The numbers and the texts of digits by their 15-digit decimal. */
  readonly #decimals = new Map<number, Group[]>();
  #decimalNumbers = 0;
  /** The ASCII texts in upper case. */
  readonly #folded = new Map<string, Group[]>();
  #classified = 0;
  /** Each text cell, for the merge of a crowd. */
  readonly #textPositions: number[] = [];
  readonly #textCells: Group[] = [];
  readonly #plain = new Crowd();
  readonly #opaque = new Crowd();
  readonly #foreign = new Crowd();
  readonly #all = new Crowd();
  readonly #digits: Group[] = [];
  #sorted: Sorted | undefined;
  /** The numbers that order comparisons read since the last new number. */
  #ordered = 0;
  /** The candidates of several values. Reports repeat one condition with different others. */
  readonly #candidates = new Map<string, Candidates>();
  readonly #lists = new Map<CellRules, Map<Criterion, MatchList>>();

  constructor(scan: RangeScan, shared: SharedRanges) {
    this.#scan = scan;
    this.#shared = shared;
  }

  /** The match list of a criterion. `refresh` brings it up to the cells of a range. */
  list(criterion: Criterion, rules: CellRules, counter: RunCounter): MatchList {
    counter.step();
    let lists = this.#lists.get(rules);
    if (!lists) this.#lists.set(rules, (lists = new Map()));
    let list = lists.get(criterion);
    if (!list) {
      list = new MatchList(this.#shared.id(), criterion, rules, counter);
      lists.set(criterion, list);
      this.#shared.retain(4);
    }
    return list;
  }

  /** Put each cell before `high` in its group. A number needs no step: the scan read it. */
  grow(high: number, counter: RunCounter): void {
    const { positions, values } = this.#scan;
    for (let i = this.#cells.length; i < high; i += 1) {
      const value = values[i]!;
      if (typeof value === 'string') counter.step(keySteps(value));
      const group = this.#groupOf(value);
      group.positions.push(positions[i]!);
      if (typeof value === 'string') {
        this.#textPositions.push(positions[i]!);
        this.#textCells.push(group);
      }
      this.#cells.push(group);
      this.#shared.retain(1);
    }
  }

  #groupOf(value: RangeScan['values'][number]): Group {
    const make = (operand: OperandValue, list: Group[]): Group => {
      const group: Group = {
        value: operand,
        positions: [],
        compared: false,
        asNumber: undefined,
        asText: undefined,
      };
      list.push(group);
      this.#shared.retain(2);
      return group;
    };
    if (typeof value === 'number') {
      let group = this.#byNumber.get(value);
      if (!group) {
        this.#byNumber.set(value, (group = make({ kind: 'number', value }, this.#numbers)));
        this.#sorted = undefined;
        this.#ordered = 0;
      }
      return group;
    }
    if (typeof value === 'string') {
      let group = this.#byText.get(value);
      if (!group)
        this.#byText.set(value, (group = make({ kind: 'string', text: value }, this.#texts)));
      return group;
    }
    const key = typeof value === 'boolean' ? String(value) : value.code;
    let group = this.#byOther.get(key);
    if (!group) {
      const operand = typeof value === 'boolean' ? { kind: 'boolean' as const, value } : value;
      this.#byOther.set(key, (group = make(operand, this.#others)));
    }
    return group;
  }

  /** The group of a cell of the scan. */
  at(index: number): Group {
    return this.#cells[index]!;
  }

  /** The class of each new text. Each code unit of a distinct text is one step, once. */
  #classify(counter: RunCounter): void {
    for (; this.#classified < this.#texts.length; this.#classified += 1) {
      const group = this.#texts[this.#classified]!;
      const { text } = group.value as { text: string };
      counter.step(text.length);
      const n = hasDigit(text)
        ? isSignedDigits(text)
          ? toNumber(group.value)
          : undefined
        : 'plain';
      if (typeof n === 'number') {
        this.#digits.push(group);
        this.#bucket(this.#decimals, decimal15(n), group);
      } else {
        group.asNumber = n === 'plain' ? this.#plain : this.#opaque;
        group.asNumber.sample ??= group;
      }
      if (isAsciiText(text)) this.#bucket(this.#folded, asciiUpper(text), group);
      else {
        group.asText = this.#foreign;
        this.#foreign.sample ??= group;
      }
      this.#all.sample ??= group;
      this.#shared.retain(1 + (text.length >> 3));
    }
  }

  #bucket<K>(map: Map<K, Group[]>, key: K, group: Group): void {
    const list = map.get(key);
    if (list) list.push(group);
    else map.set(key, [group]);
  }

  #compare(list: MatchList, group: Group, counter: RunCounter): Outcome {
    if (group.compared) counter.step();
    group.compared = true;
    this.#shared.work.matches += 1;
    return cellMatches(list.criterion, group.value, list.rules, counter);
  }

  /** Compare one group, and keep its verdict when it does not fail. */
  #add(list: MatchList, group: Group, counter: RunCounter): void {
    const verdict = this.#compare(list, group, counter);
    if (verdict !== false) this.#hold(list, group, verdict);
  }

  #hold(list: MatchList, group: Group, verdict: Outcome): void {
    list.verdicts.set(group, verdict);
    list.entries.push({ source: group, verdict });
    this.#shared.retain(2);
  }

  /** Compare one text of a crowd. Its verdict is the verdict of the crowd. */
  #addCrowd(list: MatchList, crowd: Crowd, counter: RunCounter): void {
    if (!crowd.sample || list.crowds.has(crowd)) return;
    const verdict = this.#compare(list, crowd.sample, counter);
    list.crowds.set(crowd, verdict);
    if (verdict !== false) list.entries.push({ source: crowd, verdict });
  }

  /** Compare each group that the criterion has not read. Each cell of the ranges is grouped. */
  refresh(list: MatchList, counter: RunCounter): void {
    if (list.mode === 'order' && !list.unsorted) {
      // The sort can come after this criterion read each number. Then take its part of the list.
      const sorted = this.#sort(counter);
      if (list.run ? list.run.sorted !== sorted : sorted) list.clear();
    }
    for (; list.others < this.#others.length; list.others += 1)
      this.#add(list, this.#others[list.others]!, counter);
    switch (list.mode) {
      case 'each':
        this.#refreshNumbers(list, counter);
        for (; list.texts < this.#texts.length; list.texts += 1)
          this.#add(list, this.#texts[list.texts]!, counter);
        return;
      case 'number':
      case 'order': {
        this.#classify(counter);
        this.#addCrowd(list, this.#plain, counter);
        this.#addCrowd(list, this.#opaque, counter);
        if (list.mode === 'number') {
          this.#refreshEqual(list, counter);
          return;
        }
        for (; list.texts < this.#digits.length; list.texts += 1)
          this.#add(list, this.#digits[list.texts]!, counter);
        if (list.numbers === 0 && this.#sorted) this.#refreshOrder(list, this.#sorted, counter);
        if (!list.run) this.#refreshNumbers(list, counter);
        return;
      }
      case 'text':
        this.#refreshText(list, counter);
    }
  }

  #refreshNumbers(list: MatchList, counter: RunCounter): void {
    if (list.mode === 'order') this.#ordered += this.#numbers.length - list.numbers;
    for (; list.numbers < this.#numbers.length; list.numbers += 1)
      this.#add(list, this.#numbers[list.numbers]!, counter);
  }

  /** The groups of one number at 15 significant digits. */
  #refreshEqual(list: MatchList, counter: RunCounter): void {
    for (; this.#decimalNumbers < this.#numbers.length; this.#decimalNumbers += 1) {
      const group = this.#numbers[this.#decimalNumbers]!;
      const n = numberOf(group);
      // An integer of 15 digits or fewer is its own decimal.
      const whole = Number.isInteger(n) && Math.abs(n) < 1e15;
      if (!whole) counter.step();
      this.#bucket(this.#decimals, whole ? n : decimal15(n), group);
    }
    counter.step();
    const bucket = this.#decimals.get(decimal15(operandNumber(list.criterion)));
    if (!bucket) return;
    for (; list.bucket < bucket.length; list.bucket += 1)
      this.#add(list, bucket[list.bucket]!, counter);
  }

  /** The groups of one text without ASCII case. */
  #refreshText(list: MatchList, counter: RunCounter): void {
    this.#classify(counter);
    // A number cannot equal plain text (18.17.2.2). For a separated label
    // keep the same conversion refusal as a direct comparison (18.17.2.6).
    if (list.criterion.textOnly) this.#refreshNumbers(list, counter);
    const text = operandText(list.criterion);
    if (!isAsciiText(text)) {
      this.#addCrowd(list, this.#all, counter);
      return;
    }
    this.#addCrowd(list, this.#foreign, counter);
    counter.step();
    const bucket = this.#folded.get(asciiUpper(text));
    if (!bucket) return;
    // Two ASCII texts that are equal in upper case match (`TextEqualCase`).
    for (; list.bucket < bucket.length; list.bucket += 1) {
      const group = bucket[list.bucket]!;
      this.#shared.work.matches += 1;
      this.#hold(list, group, true);
    }
  }

  /**
   * The sorted numbers, once the reads of each number cost as much as half a sort. A sort that
   * could use most of the steps left in the pass never starts: the reads then answer more calls.
   */
  #sort(counter: RunCounter): Sorted | undefined {
    if (this.#sorted) return this.#sorted;
    const count = this.#numbers.length;
    const cost = count * Math.ceil(Math.log2(count + 1));
    if (count < 16 || this.#ordered * 2 < cost) return undefined;
    if (cost * 2 > counter.maxSteps - counter.steps) return undefined;
    const groups = mergeAscending(ascendingParts(this.#numbers, counter), numberOf, counter);
    this.#sorted = { groups, values: groups.map(numberOf), counts: [], cells: -1 };
    this.#shared.retain(2 * count);
    return this.#sorted;
  }

  /** Take the part of the sorted numbers that matches an order comparison. */
  #refreshOrder(list: MatchList, sorted: Sorted, counter: RunCounter): void {
    const { groups, values } = sorted;
    const count = groups.length;
    const v = operandNumber(list.criterion);
    let low = lowerBound(values, v, counter);
    let high = low;
    while (low > 0 && near(values[low - 1]!, v)) {
      counter.step();
      low -= 1;
    }
    while (high < count && near(values[high]!, v)) {
      counter.step();
      high += 1;
    }
    // Every number on one side of the operand has one order with it.
    const before = low > 0 ? this.#compare(list, groups[low - 1]!, counter) : false;
    const after = high < count ? this.#compare(list, groups[high]!, counter) : false;
    if (typeof before !== 'boolean' || typeof after !== 'boolean' || (before && after)) {
      list.unsorted = true;
      return;
    }
    // Compare the numbers next to the operand first. A stop at the step cap then changes nothing.
    const next = groups.slice(low, high).map((g) => [g, this.#compare(list, g, counter)] as const);
    for (const [group, verdict] of next) if (verdict !== false) this.#hold(list, group, verdict);
    const first = before ? 0 : high;
    const end = before ? low : after ? count : high;
    list.run = {
      sorted,
      low: first,
      high: end,
      // No number is in an empty part.
      least: first < end ? values[first]! : Number.POSITIVE_INFINITY,
      greatest: first < end ? values[end - 1]! : Number.NEGATIVE_INFINITY,
    };
    list.numbers = count;
  }

  /** The verdict of a cell of the scan. */
  verdict(list: MatchList, index: number): Outcome {
    return this.#verdictOf(list, this.#cells[index]!);
  }

  #verdictOf(list: MatchList, source: Source): Outcome {
    if (source instanceof Crowd) return list.crowds.get(source) ?? false;
    const crowd = list.crowdOf(source, this.#all);
    if (crowd) return list.crowds.get(crowd) ?? false;
    if (list.run && source.value.kind === 'number')
      if (source.value.value >= list.run.least && source.value.value <= list.run.greatest)
        return true;
    return list.verdicts.get(source) ?? false;
  }

  #positions(source: Source, counter: RunCounter): readonly number[] {
    if (!(source instanceof Crowd)) return source.positions;
    if (source === this.#all) return this.#textPositions;
    for (; source.read < this.#textCells.length; source.read += 1) {
      counter.step();
      const group: Group = this.#textCells[source.read]!;
      if (group.asNumber === source || group.asText === source) {
        source.positions.push(this.#textPositions[source.read]!);
        this.#shared.retain(1);
      }
    }
    return source.positions;
  }

  /** Whether a range holds every grouped cell. */
  #whole(view: RangeView): boolean {
    return view.low === 0 && view.high === this.#cells.length;
  }

  #counts(sorted: Sorted, counter: RunCounter): readonly number[] {
    if (sorted.cells !== this.#cells.length) {
      counter.step(sorted.groups.length);
      const counts = [0];
      let sum = 0;
      for (const g of sorted.groups) counts.push((sum += g.positions.length));
      sorted.counts = counts;
      sorted.cells = this.#cells.length;
    }
    return sorted.counts;
  }

  /** The cells of a range that do not fail, and the first open one. */
  measure(list: MatchList, view: RangeView, counter: RunCounter): Measure {
    // The same range gives the same measure, also after the scan grows.
    const last = list.measured;
    if (last && last.low === view.low && last.high === view.high) return last;
    let matched = 0;
    let size = 0;
    let open: { position: number; verdict: Outcome } | undefined;
    const whole = this.#whole(view);
    const { entries, run } = list;
    const span = view.high - view.low;
    const part = run && !whole ? run.high - run.low : 0;
    if (!whole && entries.length + part > span) {
      // A short part of a long scan: read its cells, not every distinct value.
      counter.step(span);
      this.#shared.work.visits += span;
      for (let i = view.low; i < view.high; i += 1) {
        const verdict = this.verdict(list, i);
        if (verdict === false) continue;
        size += 1;
        if (verdict === true) matched += 1;
        else open ??= { position: this.#scan.positions[i]!, verdict };
      }
    } else {
      const add = (positions: readonly number[], verdict: Outcome) => {
        const a = whole ? 0 : lowerBound(positions, view.from, counter);
        const b = whole ? positions.length : lowerBound(positions, view.to, counter, a);
        size += b - a;
        if (verdict === true) matched += b - a;
        else if (b > a && (!open || positions[a]! < open.position))
          open = { position: positions[a]!, verdict };
      };
      counter.step(entries.length + part);
      for (const { source, verdict } of entries) add(this.#positions(source, counter), verdict);
      if (run) {
        if (whole) {
          const counts = this.#counts(run.sorted, counter);
          const count = counts[run.high]! - counts[run.low]!;
          size += count;
          matched += count;
        } else
          for (let i = run.low; i < run.high; i += 1) add(run.sorted.groups[i]!.positions, true);
      }
    }
    list.measured = { matched, size, open, low: view.low, high: view.high };
    return list.measured;
  }

  /**
   * The sources that can meet every list, and the count of their cells: the shortest list, or for
   * order comparisons such as `">=5"` with `"<9"`, the part of the sorted numbers in both. No
   * sources when the shortest list has every cell of the range.
   */
  candidates(lists: readonly MatchList[], view: RangeView, counter: RunCounter): Candidates {
    counter.step();
    const key = `${lists.map((l) => l.id).join(',')} ${view.low} ${view.high}`;
    const known = this.#candidates.get(key);
    if (known) return known;
    const found = this.#find(lists, view, counter);
    if (found.sources && found.sources.length > 1) {
      this.#candidates.set(key, found);
      this.#shared.retain(2 + found.sources.length);
    }
    return found;
  }

  #find(lists: readonly MatchList[], view: RangeView, counter: RunCounter): Candidates {
    let best = lists[0]!;
    for (const l of lists)
      if (this.measure(l, view, counter).size < this.measure(best, view, counter).size) best = l;
    const size = this.measure(best, view, counter).size;
    const sorted = best.run?.sorted;
    if (
      sorted &&
      lists.length > 1 &&
      this.#whole(view) &&
      lists.every((l) => l.run?.sorted === sorted)
    ) {
      const low = Math.max(...lists.map((l) => l.run!.low));
      const high = Math.max(low, Math.min(...lists.map((l) => l.run!.high)));
      const counts = this.#counts(sorted, counter);
      let count = counts[high]! - counts[low]!;
      // A number next to an operand is an entry of one list, and can be in the part of another.
      // Keep the ones that no list fails.
      const seen = new Set<Source>();
      const sources: Source[] = [];
      let sure = true;
      for (const l of lists) {
        counter.step(l.entries.length * lists.length);
        for (const { source } of l.entries) {
          if (seen.has(source)) continue;
          seen.add(source);
          const verdicts = lists.map((other) => this.#verdictOf(other, source));
          if (verdicts.includes(false)) continue;
          if (!verdicts.every((v) => v === true)) sure = false;
          sources.push(source);
          count += this.#positions(source, counter).length;
        }
      }
      if (count < size) {
        counter.step(high - low);
        for (let i = low; i < high; i += 1) sources.push(sorted.groups[i]!);
        return { sources, size: count, sure };
      }
    }
    if (size >= view.high - view.low) return { sources: undefined, size, sure: false };
    const sources: Source[] = best.entries.map((e) => e.source);
    if (best.run) {
      const { low, high } = best.run;
      counter.step(high - low);
      for (let i = low; i < high; i += 1) sources.push(best.run.sorted.groups[i]!);
    }
    const sure = lists.length === 1 && best.entries.every((e) => e.verdict === true);
    return { sources, size, sure };
  }

  /**
   * The positions of some sources in a range, in sheet order. Undefined when a read of each cell
   * of the range costs less than the merge.
   */
  merged(found: Candidates, view: RangeView, counter: RunCounter): Positions | undefined {
    if (found.merged) return found.merged;
    const { sources, size } = found;
    if (!sources) return undefined;
    const whole = this.#whole(view);
    const levels = Math.ceil(Math.log2(sources.length + 1));
    if (sources.length > 1 && size * levels + sources.length >= view.high - view.low)
      return undefined;
    counter.step(sources.length);
    const parts: (readonly number[])[] = [];
    for (const source of sources) {
      const list = this.#positions(source, counter);
      const low = whole ? 0 : lowerBound(list, view.from, counter);
      const high = whole ? list.length : lowerBound(list, view.to, counter, low);
      if (sources.length === 1) return { list, low, high };
      if (high > low) parts.push(whole ? list : list.slice(low, high));
    }
    const list = mergeAscending(parts, (p) => p, counter);
    this.#shared.retain(list.length);
    found.merged = { list, low: 0, high: list.length };
    return found.merged;
  }
}

/** The number operand of a criterion with one reading, and the text operand. */
function operandNumber(criterion: Criterion): number {
  const r = criterion.readings[0]!;
  return r.kind === 'compare' && r.operand.kind === 'number' ? r.operand.value : Number.NaN;
}
function operandText(criterion: Criterion): string {
  const r = criterion.readings[0]!;
  return r.kind === 'compare' && r.operand.kind === 'string' ? r.operand.text : '';
}
