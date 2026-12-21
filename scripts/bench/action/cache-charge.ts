// The `structural-v1` estimate of retained bytes for the reference cache ledger
// (`cache-ledger.ts`; diagnostics.md, "Calibrate browser memory"), and the checks of a charge.
// The walk reads values through intrinsics and descriptors only, within a node budget: it never
// runs a getter, a proxy trap or an iterator of the value, and an unknown form proves nothing.

import { types } from 'node:util';

/** The estimate of one value: its own bytes, and the backing buffers that it shares. */
export interface Charge {
  readonly own: number;
  /** Each backing buffer that the value reaches, with its bytes. Charged once per ledger. */
  readonly shared: ReadonlyMap<object, number>;
  /** False when the walk stopped at its node budget or met a form that it cannot charge. */
  readonly complete: boolean;
}

/** The nodes that one estimate visits at most. The indices of a typed array count as nodes. */
const CHARGE_NODES = 100_000;
/** The largest magnitude of a bigint that the estimate charges as one word. */
export const BIGINT_LIMIT = 2n ** 64n;

// The intrinsics that the walk uses, taken once: the walk never reads a property through the
// value, so a getter, a proxy trap or an own property that hides an intrinsic never runs.
const { apply, getOwnPropertyDescriptor, getPrototypeOf, ownKeys } = Reflect;
const { hasOwn } = Object;
const getterOf = (target: object, key: PropertyKey) =>
  getOwnPropertyDescriptor(target, key)!.get! as (this: unknown) => unknown;
const TYPED_ARRAY = getPrototypeOf(Uint8Array.prototype) as object;
const typedLength = getterOf(TYPED_ARRAY, 'length');
const typedBuffer = getterOf(TYPED_ARRAY, 'buffer');
const dataViewBuffer = getterOf(DataView.prototype, 'buffer');
const bufferBytes = getterOf(ArrayBuffer.prototype, 'byteLength');
const sharedBufferBytes = getterOf(SharedArrayBuffer.prototype, 'byteLength');
const mapSize = getterOf(Map.prototype, 'size');
const setSize = getterOf(Set.prototype, 'size');
const symbolDescription = getterOf(Symbol.prototype, 'description');
const { forEach: mapForEach } = Map.prototype;
const { forEach: setForEach } = Set.prototype;
const { deref: weakRefDeref } = WeakRef.prototype;
const { unregister: registryUnregister } = FinalizationRegistry.prototype;
/** A token that no registry holds: unregistering it changes nothing. */
const UNREGISTERED = Object.freeze({});
const TYPED_PROTOTYPES = new Set<unknown>(
  [
    Int8Array,
    Uint8Array,
    Uint8ClampedArray,
    Int16Array,
    Uint16Array,
    Int32Array,
    Uint32Array,
    Float32Array,
    Float64Array,
    BigInt64Array,
    BigUint64Array,
    (globalThis as { Float16Array?: { prototype: object } }).Float16Array,
  ].flatMap((c) => (c ? [c.prototype] : []))
);
/** The internal slots that retain storage the walk cannot see, with a replaced prototype too. */
const OPAQUE_BRANDS: readonly ((v: object) => boolean)[] = [
  types.isExternal,
  types.isPromise,
  types.isWeakMap,
  types.isWeakSet,
  types.isBoxedPrimitive,
  types.isRegExp,
  types.isDate,
  types.isNativeError,
  types.isArgumentsObject,
  types.isGeneratorObject,
  types.isMapIterator,
  types.isSetIterator,
  types.isModuleNamespaceObject,
];
/** True when an intrinsic method accepts `v` as its receiver: a brand check that runs no getter. */
const hasBrand = (
  method: (this: unknown, ...a: never[]) => unknown,
  v: object,
  args: unknown[]
) => {
  try {
    apply(method, v, args);
    return true;
  } catch {
    return false;
  }
};

/** The forms that the walk charges. Any other object makes the charge incomplete. */
type Form = 'plain' | 'array' | 'map' | 'set' | 'buffer' | 'shared' | 'typed' | 'view' | 'weak-ref';

/**
 * The form of `v`, from its internal slots and its prototype, or null when the walk cannot
 * charge it: a proxy, a weak collection whose values stay reachable, a promise, a class instance
 * or any object with a replaced prototype. An owner with such values passes its own `charge`.
 */
const formOf = (v: object): Form | null => {
  if (types.isProxy(v)) return null;
  const proto = getPrototypeOf(v);
  if (Array.isArray(v)) return proto === Array.prototype ? 'array' : null;
  if (types.isMap(v)) return proto === Map.prototype ? 'map' : null;
  if (types.isSet(v)) return proto === Set.prototype ? 'set' : null;
  if (types.isArrayBuffer(v)) return proto === ArrayBuffer.prototype ? 'buffer' : null;
  if (types.isSharedArrayBuffer(v)) return proto === SharedArrayBuffer.prototype ? 'shared' : null;
  if (types.isTypedArray(v)) return TYPED_PROTOTYPES.has(proto) ? 'typed' : null;
  if (types.isDataView(v)) return proto === DataView.prototype ? 'view' : null;
  if (proto === WeakRef.prototype) return hasBrand(weakRefDeref, v, []) ? 'weak-ref' : null;
  // A weak reference with a replaced prototype still retains nothing: it charges as plain.
  if (proto !== Object.prototype && proto !== null) return null;
  if (OPAQUE_BRANDS.some((is) => is(v))) return null;
  if (hasBrand(registryUnregister, v, [UNREGISTERED])) return null;
  return 'plain';
};

export const stringBytes = (s: string) => 16 + 2 * s.length;
const symbolBytes = (s: symbol) => {
  const d = apply(symbolDescription, s, []) as string | undefined;
  return 16 + (d === undefined ? 0 : 2 * d.length);
};
/** A canonical array index below `length`, as `ownKeys` names it. */
const isIndex = (key: PropertyKey, length: number) =>
  typeof key === 'string' && /^(?:0|[1-9][0-9]*)$/.test(key) && Number(key) < length;

/**
 * The `structural-v1` estimate of the retained bytes of `value`: keys, payloads, containers and
 * indexes, with each object counted once. It visits at most `CHARGE_NODES` nodes. It reads every
 * own property, symbols and nonenumerable ones too, through descriptors only: an accessor, an
 * unknown form or a container larger than the budget makes the charge incomplete, and the walk
 * never invokes a getter, a proxy trap or an iterator of the value. A typed array costs a node
 * for each element, since proving it has no named property reads every index name; an owner
 * holds a large payload as an `ArrayBuffer`, or passes its own `charge`. `budget` lowers the
 * node budget, for a test; it never raises it above `CHARGE_NODES`.
 */
export function chargeOf(value: unknown, budget: number = CHARGE_NODES): Charge {
  const limit = Number.isSafeInteger(budget) && budget >= 0 ? Math.min(budget, CHARGE_NODES) : 0;
  const seen = new Set<object>();
  const shared = new Map<object, number>();
  let own = 0;
  let nodes = 0;
  const stack: unknown[] = [value];
  const incomplete = (): Charge => ({ own, shared, complete: false });
  /** False when the pushed values cannot fit in the node budget. */
  const fits = (more: number) => nodes + stack.length + more <= limit;
  while (stack.length > 0) {
    if (++nodes > limit) return incomplete();
    const v = stack.pop();
    switch (typeof v) {
      case 'string':
        own += stringBytes(v);
        continue;
      case 'symbol':
        own += symbolBytes(v);
        continue;
      case 'bigint':
        if (v <= -BIGINT_LIMIT || v >= BIGINT_LIMIT) return incomplete();
        own += 16;
        continue;
      case 'function':
        // The walk cannot see a closure.
        own += 64;
        return incomplete();
      case 'object':
        break;
      default:
        own += 8;
        continue;
    }
    if (v === null) {
      own += 8;
      continue;
    }
    if (seen.has(v)) continue;
    seen.add(v);
    const form = formOf(v);
    if (form === null) return incomplete();
    /** The elements that the form charges, whose index names are not charged again. */
    let indexed = 0;
    switch (form) {
      case 'buffer':
        shared.set(v, apply(bufferBytes, v, []) as number);
        break;
      case 'shared':
        shared.set(v, apply(sharedBufferBytes, v, []) as number);
        break;
      case 'typed':
        indexed = apply(typedLength, v, []) as number;
        // Reading the index names below costs one node for each element.
        if (!fits(indexed + 1)) return incomplete();
        nodes += indexed;
        own += 48;
        stack.push(apply(typedBuffer, v, []));
        break;
      case 'view':
        own += 48;
        stack.push(apply(dataViewBuffer, v, []));
        break;
      case 'weak-ref':
        // A weak reference retains nothing through this edge.
        own += 32;
        break;
      case 'map': {
        const size = apply(mapSize, v, []) as number;
        if (!fits(2 * size)) return incomplete();
        own += 64 + 40 * size;
        apply(mapForEach, v, [(x: unknown, k: unknown) => stack.push(k, x)]);
        break;
      }
      case 'set': {
        const size = apply(setSize, v, []) as number;
        if (!fits(size)) return incomplete();
        own += 64 + 32 * size;
        apply(setForEach, v, [(x: unknown) => stack.push(x)]);
        break;
      }
      case 'array':
        // `length` of an array is a data property; a sparse array never sets the loop bound.
        indexed = (v as unknown[]).length;
        if (!fits(indexed)) return incomplete();
        own += 32 + 8 * indexed;
        break;
      case 'plain':
        own += 32;
        break;
    }
    for (const key of ownKeys(v)) {
      const index = indexed > 0 && isIndex(key, indexed);
      if (index && form === 'typed') continue;
      if (form === 'array' && key === 'length') continue;
      const d = getOwnPropertyDescriptor(v, key);
      if (d === undefined || !hasOwn(d, 'value') || !fits(1)) return incomplete();
      if (!index) own += 16 + (typeof key === 'string' ? stringBytes(key) : symbolBytes(key));
      stack.push(d.value);
    }
  }
  return { own, shared, complete: true };
}

/** A whole nonnegative number of bytes, as the collector accepts it. */
export const isBytes = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n >= 0;

/** The charge of a key and its value together. A buffer that both reach counts once. */
export const joinCharges = (a: Charge, b: Charge, extra: number): Charge => {
  const shared = new Map(a.shared);
  for (const [buf, bytes] of b.shared) if (!shared.has(buf)) shared.set(buf, bytes);
  return { own: a.own + b.own + extra, shared, complete: a.complete && b.complete };
};

/** True when every byte count of the charge is valid and the walk was complete. */
export const isProvenCharge = (c: Charge | null): c is Charge => {
  if (c === null || typeof c !== 'object' || c.complete !== true || !isBytes(c.own)) return false;
  if (!(c.shared instanceof Map)) return false;
  let total = c.own;
  for (const [buf, bytes] of c.shared) {
    if (typeof buf !== 'object' || buf === null || !isBytes(bytes)) return false;
    total += bytes;
  }
  return Number.isSafeInteger(total);
};

/** All bytes of a proven charge, shared buffers included. */
export const totalOf = (c: Charge): number => {
  let n = c.own;
  for (const bytes of c.shared.values()) n += bytes;
  return n;
};
