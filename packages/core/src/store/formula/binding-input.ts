// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5 define calls and names.
// The stored prefixes and the two lists of an immediate call are extensions.
// See binding-input.test.ts for entry, scope, translation and stored text.
// This module checks syntax only. There is no function execution in the store.
import { extensionAccepts, extensionName, storedExtension } from './extension-input.ts';
import { fieldCalls } from './field-syntax.ts';
import { isA1Cell, type FormulaToken } from './tokenizer.ts';
import { PREDEFINED_FUNCTIONS } from './predefined-functions.generated.ts';

const functions = new Set([
  'LET',
  'LAMBDA',
  'ISOMITTED',
  'MAP',
  'BYROW',
  'BYCOL',
  'REDUCE',
  'SCAN',
  'MAKEARRAY',
]);
// These local calls have no callback or new variable. Check the
// complete argument list before writing x:f (18.3.1.40, CT_CellFormula).
// See encoding-input.test.ts and pattern-input.test.ts for stored calls.
const checkedCalls = new Map<string, readonly [number, number]>([
  ['FORMATNUMBER', [1, 2]],
  ['VALUETOTEXT', [1, 2]],
  ['ENTITY', [3, 253]],
  ['FIELDVALUE', [2, 2]],
  ['DBCS', [1, 1]],
  ['EUROCONVERT', [3, 5]],
  ['FORECAST.ETS', [3, 6]],
  ['FORECAST.ETS.CONFINT', [3, 7]],
  ['FORECAST.ETS.SEASONALITY', [2, 4]],
  ['FORECAST.ETS.STAT', [3, 6]],
  ['ENCODEURL', [1, 1]],
  ['FILTERXML', [2, 2]],
  ['TEXTJOIN', [3, 255]],
  ['REGEXTEST', [2, 3]],
  ['REGEXEXTRACT', [2, 4]],
  ['REGEXREPLACE', [3, 5]],
]);
// Aggregate shortcuts are valid only in the designated callback slot.
// See group-input.test.ts for translation across sheets.
const groupFunctions = new Set([
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'COUNT',
  'COUNTA',
  'PRODUCT',
  'MEDIAN',
  'STDEV',
  'VAR',
  'SUMSQ',
  'PERCENTOF',
]);
const reserved = new Set([
  'TRUE',
  'FALSE',
  'R',
  'C',
  'CALL',
  'HYPERLINK',
  'REGISTER.ID',
  'RTD',
  'WEBSERVICE',
  'PY',
]);

interface Slot {
  start: number;
  end: number;
}
interface List {
  open: number;
  end: number;
  slots: Slot[];
  invocation?: List;
}

function localName(t: FormulaToken | undefined) {
  if (!t || t.kind !== 'name' || t.sheet) return;
  const raw = t.text.replace(/^_xlpm\./i, '');
  if (!/^[A-Za-z_][A-Za-z_0-9]{0,254}$/.test(raw)) return;
  const key = raw.toUpperCase();
  if (reserved.has(key) || isA1Cell(key) || /^R\d*C\d*$/.test(key)) return;
  return { raw, key };
}

// Collect argument boundaries without recursion. Each token belongs to the
// innermost open list. Array separators do not split the enclosing call.
function argumentLists(tokens: readonly FormulaToken[]) {
  const calls = new Map<number, List>();
  const stack: List[] = [];
  let previous: List | undefined;
  for (const [i, t] of tokens.entries()) {
    if (t.kind === 'open' || t.kind === 'arrayOpen') {
      const list: List = { open: i, end: i, slots: [] };
      if (tokens[i - 1]?.kind === 'function') calls.set(i - 1, list);
      else if (
        previous &&
        t.kind === 'open' &&
        previous.end === i - 1 &&
        tokens[i - 1]!.start + 1 === t.start
      )
        previous.invocation = list;
      stack.push(list);
    } else if (t.kind === 'close' || t.kind === 'arrayClose' || t.kind === 'separator') {
      const list = stack.at(-1);
      if (!list) return;
      const from = (list.slots.at(-1)?.end ?? list.open) + 1;
      if (t.kind === 'separator' || from !== i || list.slots.length)
        list.slots.push({ start: from, end: i });
      if (t.kind !== 'separator') {
        list.end = i;
        previous = stack.pop();
      }
    }
  }
  if (!stack.length) return calls;
}

type Checked =
  | { ok: true; tokens: readonly FormulaToken[]; locals: ReadonlySet<FormulaToken> }
  | { ok: false; problem: 'unsupported-function'; at: number; subject: string };
const reject = (token: FormulaToken): Checked => ({
  ok: false,
  problem: 'unsupported-function',
  at: token.start,
  subject: token.text,
});
const functionKey = (t: FormulaToken) => extensionName(t.text);
const empty = (slot: Slot) => slot.start === slot.end;
const single = (slot: Slot) => slot.start + 1 === slot.end;

interface Binding {
  key: string;
  parameter: boolean;
  end: number;
}

/** Check verified local calls after the ordinary bounded grammar check.
 * A LET initializer can read an outer name. A second list is evaluated
 * in the caller's scope. A sheet-qualified name never denotes a parameter.
 */
export function bindingInput(input: readonly FormulaToken[], names: ReadonlySet<string>): Checked {
  const tokens = input.filter((t) => t.kind !== 'space');
  const calls = argumentLists(tokens);
  if (!calls) return reject(tokens[0]!);
  const callbacks = new Set<number>();
  const spelling = new Map<FormulaToken, string>();
  const locals = new Set<FormulaToken>();
  const shortcuts = new Set<FormulaToken>();
  const starts = new Map<number, Binding[]>();
  const omitted = new Set<number>();
  const bind = (token: FormulaToken, raw: string) => {
    spelling.set(token, '_xlpm.' + raw);
    locals.add(token);
  };

  // A callback must be the entire designated argument, with the correct number
  // of parameters. Arbitrary function names do not become valid callbacks.
  for (const [i, call] of calls) {
    const t = tokens[i]!;
    if (!/^[a-zA-Z0-9_.]+$/.test(t.text)) return reject(t);
    if (PREDEFINED_FUNCTIONS.has(t.text.toUpperCase())) continue;
    const key = functionKey(t);
    if (names.has(key) || names.has('_XLFN.' + key)) return reject(t);
    const args = call.slots;
    if (key === 'GROUPBY' || key === 'PIVOTBY') {
      const pivot = key === 'PIVOTBY';
      const at = pivot ? 3 : 2;
      const slot = args[at];
      if (
        !slot ||
        call.invocation ||
        args.length > (pivot ? 11 : 8) ||
        args.slice(0, at + 1).some(empty)
      )
        return reject(t);
      const token = tokens[slot.start]!;
      const callback = calls.get(slot.start);
      if (callback) {
        if (
          callback.end !== slot.end - 1 ||
          callback.invocation ||
          functionKey(token) !== 'LAMBDA' ||
          (callback.slots.length !== 2 && callback.slots.length !== 3)
        )
          return reject(t);
        callbacks.add(slot.start);
      } else {
        const name = token.text.toUpperCase();
        if (
          !single(slot) ||
          token.kind !== 'name' ||
          token.sheet ||
          !groupFunctions.has(name) ||
          names.has(name)
        )
          return reject(t);
        spelling.set(token, name);
        shortcuts.add(token);
        locals.add(token);
      }
      spelling.set(t, '_xlfn.' + key);
      continue;
    }
    const method = fieldCalls.get(key);
    if (method) {
      if (
        !t.text.startsWith('.') ||
        call.invocation ||
        args.length < method[0] ||
        args.length > method[1] ||
        args.some(empty) ||
        (key === '.SETFIELDS' && args.length % 2 !== 0)
      )
        return reject(t);
      spelling.set(t, key);
      continue;
    }
    if (key === 'ENTITY' && (args.length % 2 === 0 || args.some(empty))) return reject(t);
    const size = checkedCalls.get(key);
    if (size !== undefined) {
      const [min, max] = size;
      if (
        call.invocation ||
        args.length < min ||
        args.length > max ||
        args.some((arg, i) => (key === 'TEXTJOIN' || i < min) && empty(arg))
      )
        return reject(t);
      spelling.set(t, key === 'DBCS' || key === 'EUROCONVERT' ? key : '_xlfn.' + key);
      continue;
    }
    if (extensionAccepts(key, args)) {
      const stored = storedExtension(key);
      if (call.invocation || names.has(stored.toUpperCase())) return reject(t);
      spelling.set(t, stored);
      continue;
    }
    if (!functions.has(key)) return reject(t);
    spelling.set(t, '_xlfn.' + key);
    const last = args.at(-1);
    if (!last || empty(last)) return reject(t);
    if (key === 'LET' || key === 'LAMBDA') {
      const lambda = key === 'LAMBDA';
      if (lambda) {
        if (call.invocation ? call.invocation.slots.length !== args.length - 1 : !callbacks.has(i))
          return reject(t);
      } else if (args.length < 3 || args.length % 2 === 0) return reject(t);
      const stride = lambda ? 1 : 2;
      if (args.some(empty) || args.length > 126 * stride + 1) return reject(t);
      const seen = new Set<string>();
      for (let j = 0; j < args.length - 1; j += stride) {
        const slot = args[j]!;
        const token = tokens[slot.start]!;
        const name = localName(token);
        if (!single(slot) || !name || seen.has(name.key) || names.has('_XLPM.' + name.key))
          return reject(t);
        seen.add(name.key);
        bind(token, name.raw);
        const start = lambda ? last.start : args[j + 2]!.start;
        const group = starts.get(start) ?? [];
        group.push({ key: name.key, parameter: lambda, end: call.end });
        starts.set(start, group);
      }
    } else if (key === 'ISOMITTED') {
      if (args.length !== 1 || !single(last) || !localName(tokens[last.start])) return reject(t);
      omitted.add(last.start);
    } else {
      const fold = key === 'SCAN' || key === 'REDUCE';
      const two = fold || key === 'MAKEARRAY';
      const count = key === 'MAP' ? args.length - 1 : two ? 2 : 1;
      if (
        count < 1 ||
        args.length !== count + 1 ||
        args.some((arg, k) => empty(arg) && !(fold && k === 0))
      )
        return reject(t);
      const fn = calls.get(last.start);
      if (
        !fn ||
        fn.end !== last.end - 1 ||
        functionKey(tokens[last.start]!) !== 'LAMBDA' ||
        fn.slots.length !== count + 1
      )
        return reject(t);
      callbacks.add(last.start);
    }
  }
  // End nested bindings before their enclosing bindings. These intervals
  // are disjoint or nested, so each declaration is pushed and popped once.
  const active = new Map<string, Binding[]>();
  const stack: Binding[] = [];
  for (const [i, t] of tokens.entries()) {
    while (stack.length && stack.at(-1)!.end <= i) {
      const key = stack.pop()!.key;
      active.get(key)!.pop();
    }
    for (const binding of starts.get(i) ?? []) {
      stack.push(binding);
      const bindings = active.get(binding.key) ?? [];
      bindings.push(binding);
      active.set(binding.key, bindings);
    }
    if (shortcuts.has(t) && active.get(t.text.toUpperCase())?.length) return reject(t);
    if (locals.has(t)) continue;
    const name = localName(t);
    const binding = name && active.get(name.key)?.at(-1);
    if (omitted.has(i) && !binding?.parameter) return reject(tokens[i - 2]!);
    if (name && binding) bind(t, name.raw);
    else if (t.kind === 'name' && !t.sheet && /^_xlpm\./i.test(t.text)) return reject(t);
    else if (t.kind === 'function' && active.get(t.text.toUpperCase())?.length) return reject(t);
  }
  return {
    ok: true,
    locals,
    tokens: input.map((t) => (spelling.has(t) ? { ...t, text: spelling.get(t)! } : t)),
  };
}
