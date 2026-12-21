// The texts that a reader can take from a formula carrier that holds elements (change
// `workbook-table-editing`, task 2.1).
//
// Formula text is simple content: `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) and
// `x:definedName` (`CT_DefinedName`, 18.2.5) extend `ST_Formula` (18.18.35), and the formulas of
// rules, validations and tables are `ST_Formula` elements too. So a carrier holds no element in
// SpreadsheetML. Markup Compatibility (Part 3) can still put one there:
// - an element of an ignorable namespace (7.2) is removed with its content, or, when
//   `mc:ProcessContent` (7.3) names it, replaced by its content (9.2);
// - an `mc:AlternateContent` (7.5) gives the content of one `mc:Choice` (7.6), or of its
//   `mc:Fallback` (7.7), which is selected when no `mc:Choice` is; only one with no
//   `mc:Fallback` can give nothing (9.3).
// Which one a reader takes depends on what it understands, so a check reads each text. A carrier
// with only text has one reading: its text. The readings are built from the elements that exist,
// with a depth limit and a limit on their number; past a limit the carrier has no readings, and
// the check refuses it as text that it cannot read.
//
// One reader has one application configuration: the set of namespaces that it understands
// (9.3). A `mc:Choice` is selected when each namespace that its `Requires` names (7.6) is in the
// configuration and no `mc:Choice` before it is selected; the `mc:Fallback` (7.7) is selected
// when no `mc:Choice` is. So each reading carries the condition on the configuration that gives
// it, and two fragments join only when their conditions agree: two alternates that require one
// namespace give the branches of one configuration, not every pair. A prefix resolves by the
// declarations inside the carrier; a prefix that the carrier does not declare names the one
// declaration in scope above it, so the prefix itself stands for it. Two such prefixes that
// name one namespace count as two namespaces, which gives more readings and refuses more, never
// fewer. An element of another namespace is read both ways: removed, or replaced by its content.

import { NS } from '../package/namespaces.ts';
import type { Element } from '../package/tree.ts';
import { decodeXstring } from '../workbook/xstring.ts';

/** The most readings of one carrier, and the deepest element that the readings read. */
export const MAX_CARRIER_READINGS = 16;
const MAX_DEPTH = 8;

/** A condition on the configuration: each namespace key, and whether it is understood. */
type When = ReadonlyMap<string, boolean>;
const ALWAYS: When = new Map();

/** One text that a reader takes, and the condition under which it takes it. */
interface Reading {
  readonly text: string;
  readonly when: When;
}

/** The condition of both `a` and `b`, or undefined when they disagree. */
function both(a: When, b: When): When | undefined {
  if (a.size === 0) return b;
  if (b.size === 0) return a;
  const out = new Map(a);
  for (const [key, understood] of b) {
    const had = out.get(key);
    if (had === undefined) out.set(key, understood);
    else if (had !== understood) return undefined;
  }
  return out;
}

/** Distinct readings, at most {@link MAX_CARRIER_READINGS}. */
class Readings {
  readonly list: Reading[] = [];
  private readonly seen = new Set<string>();
  /** Adds `r`; false past the limit. */
  add(r: Reading): boolean {
    const id = `${r.text}\u0000${[...r.when]
      .map(([k, v]) => `${v ? '+' : '-'}${k}`)
      .sort()
      .join('\u0000')}`;
    if (this.seen.has(id)) return true;
    if (this.list.length === MAX_CARRIER_READINGS) return false;
    this.seen.add(id);
    this.list.push(r);
    return true;
  }
}

/** The prefixes in scope inside `el`: each one's namespace key. */
function scopeOf(el: Element, scope: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  if (el.nsDecls.length === 0) return scope;
  const out = new Map(scope);
  for (const d of el.nsDecls) out.set(d.prefix, `namespace ${d.uri}`);
  return out;
}

/** The namespace keys that the `Requires` of a `mc:Choice` names, or undefined for none. */
function requires(choice: Element, scope: ReadonlyMap<string, string>): string[] | undefined {
  const value = choice.attrs.find((a) => a.ns === '' && a.local === 'Requires')?.value;
  const prefixes = value?.split(/[ \t\r\n]+/).filter(Boolean) ?? [];
  if (prefixes.length === 0) return undefined;
  return prefixes.map((p) => scope.get(p) ?? `prefix ${p}`);
}

/**
 * The conditions of `none`, under which no earlier `mc:Choice` is selected, narrowed by one more
 * `mc:Choice` that requires `keys`: some namespace of `keys` is not understood. Undefined past
 * the limit.
 */
function narrowed(none: readonly When[], keys: readonly string[]): When[] | undefined {
  const next = new Readings();
  for (const w of none)
    for (const key of keys) {
      const when = both(w, new Map([[key, false]]));
      if (when && !next.add({ text: '', when })) return undefined;
    }
  return next.list.map((r) => r.when);
}

/** The conditions of `none` that also understand each namespace of `keys`. */
function selecting(none: readonly When[], keys: readonly string[]): When[] {
  const need: When = new Map(keys.map((k) => [k, true]));
  const out: When[] = [];
  for (const w of none) {
    const when = both(w, need);
    if (when) out.push(when);
  }
  return out;
}

/**
 * The readings of an `mc:AlternateContent`, or undefined past a limit. One running list holds
 * the conditions under which no `mc:Choice` so far is selected, narrowed once for each
 * `mc:Choice`, so the work for each branch is bounded by the limit on readings. A branch that no
 * condition selects (a repeat of an earlier `mc:Choice`) is skipped, with its content unread.
 */
function alternateReadings(
  alt: Element,
  depth: number,
  outer: ReadonlyMap<string, string>
): Reading[] | undefined {
  const scope = scopeOf(alt, outer);
  const out = new Readings();
  let none: When[] = [ALWAYS];
  let fallback = false;
  for (const b of alt.children) {
    if (b.type !== 'element' || b.ns !== NS.mc) continue;
    if (b.local !== 'Choice' && b.local !== 'Fallback') continue;
    const inner = scopeOf(b, scope);
    let conditions: When[];
    let keys: string[] | undefined;
    if (b.local === 'Choice') {
      keys = requires(b, inner);
      if (!keys) return undefined;
      conditions = selecting(none, keys);
    } else {
      fallback = true;
      conditions = none;
    }
    if (conditions.length > 0) {
      const content = readingsOf(b, depth + 1, inner);
      if (!content) return undefined;
      for (const c of conditions)
        for (const r of content) {
          const when = both(c, r.when);
          if (when && !out.add({ text: r.text, when })) return undefined;
        }
      if (keys) {
        const next = narrowed(none, keys);
        if (!next) return undefined;
        none = next;
      }
    }
  }
  // With no `mc:Fallback`, a reader that selects no `mc:Choice` takes nothing.
  if (!fallback) for (const when of none) if (!out.add({ text: '', when })) return undefined;
  return out.list;
}

/** The readings of the content of `el`, or undefined past a limit. */
function readingsOf(
  el: Element,
  depth: number,
  scope: ReadonlyMap<string, string>
): Reading[] | undefined {
  let acc: Reading[] = [{ text: '', when: ALWAYS }];
  for (const n of el.children) {
    let options: Reading[] | undefined;
    if (n.type === 'text') options = [{ text: n.value, when: ALWAYS }];
    else if (depth >= MAX_DEPTH) return undefined;
    else if (n.ns === NS.mc && n.local === 'AlternateContent')
      options = alternateReadings(n, depth, scope);
    else {
      // An element in another namespace, removed or unwrapped. An element in SpreadsheetML is
      // not valid here; it is read both ways too, so that no text of it is lost.
      const inner = readingsOf(n, depth + 1, scopeOf(n, scope));
      options = inner && [{ text: '', when: ALWAYS }, ...inner];
    }
    if (!options) return undefined;
    const next = new Readings();
    for (const a of acc)
      for (const o of options) {
        const when = both(a.when, o.when);
        if (when && !next.add({ text: a.text + o.text, when })) return undefined;
      }
    acc = next.list;
  }
  return acc;
}

/**
 * The texts that a reader can take from the formula carrier `el`: its text when it holds only
 * text, else each text that Markup Compatibility processing can give (Part 3, 9.2 and 9.3), or
 * undefined when there are more than {@link MAX_CARRIER_READINGS} or the content is too deep.
 */
export function carrierReadings(el: Element): readonly string[] | undefined {
  let text = '';
  for (const n of el.children) {
    if (n.type !== 'text') {
      const readings = readingsOf(el, 0, scopeOf(el, new Map()));
      if (!readings) return undefined;
      const texts = [...new Set(readings.map((r) => r.text))];
      return texts.length > MAX_CARRIER_READINGS ? undefined : texts;
    }
    text += n.value;
  }
  return [text];
}

/**
 * The texts of a formula carrier, each decoded once (`ST_Formula`, 18.18.35, and `ST_Xstring`,
 * 22.9.2.19): a SpreadsheetML carrier gives its decoded texts, and a carrier in another namespace
 * gives both forms when they differ. `raw` is the text of an attribute carrier; an element
 * carrier gives each of its readings (`carrier-text.ts`), or undefined past the limit.
 */
export function carrierTexts(el: Element, raw?: string): readonly string[] | undefined {
  const texts = raw !== undefined ? [raw] : carrierReadings(el);
  if (!texts) return undefined;
  const out: string[] = [];
  for (const text of texts) {
    const decoded = decodeXstring(text);
    if (!out.includes(decoded)) out.push(decoded);
    if (el.ns !== NS.x && decoded !== text && !out.includes(text)) out.push(text);
  }
  return out;
}
