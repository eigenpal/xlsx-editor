// The bytes that a file session owns (change `workbook-everyday-editing`, task 1.2). An open
// copies the exact view that the host gave, synchronously at the call, before any wait: a host
// that reads its next file into the same array while the open runs changes nothing. The copy is
// an ordinary `Uint8Array` of this window with its own buffer, so a subclass of the host, a view
// with an offset, or an array of another window never aliases it. The checks read the internal
// slots of the value through the built-in getters, never a property that a host object can
// define, and a value larger than the read limit is refused before any copy.

import { DEFAULT_ZIP_LIMITS } from '@eigenpal/ooxml-core';

const typedArrayProto = Object.getPrototypeOf(Uint8Array.prototype) as object;
const getter = (proto: object, key: PropertyKey) =>
  Object.getOwnPropertyDescriptor(proto, key)?.get as ((this: unknown) => unknown) | undefined;
/** The `[[TypedArrayName]]` of a typed array of any window, or undefined for any other value. */
const typedArrayName = getter(typedArrayProto, Symbol.toStringTag)!;
const viewByteLength = getter(typedArrayProto, 'byteLength')!;
const bufferByteLength = getter(ArrayBuffer.prototype, 'byteLength')!;
const sharedByteLength =
  typeof SharedArrayBuffer === 'function'
    ? getter(SharedArrayBuffer.prototype, 'byteLength')
    : undefined;

/** An owned copy of the bytes, or why the value gives none. */
export type OwnedBytes =
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly code: 'not-a-package' | 'package-too-large' };

/** The byte length of an `ArrayBuffer` or a `SharedArrayBuffer` of any window, else null. */
function bufferLength(value: unknown): number | null {
  for (const read of [bufferByteLength, sharedByteLength]) {
    if (!read) continue;
    try {
      return read.call(value) as number;
    } catch {
      // Not a buffer of this kind.
    }
  }
  return null;
}

/**
 * An independent copy of `source`: a `Uint8Array` (also a subclass, a view with an offset, or
 * one of another window), an `ArrayBuffer`, or a `SharedArrayBuffer`. A detached buffer and any
 * other value give `not-a-package`. More than `maxBytes` gives `package-too-large`, before a
 * copy is made. The copy holds exactly the bytes of the view.
 */
export function ownedBytes(
  source: unknown,
  maxBytes: number = DEFAULT_ZIP_LIMITS.maxTotalBytes
): OwnedBytes {
  const refused = { ok: false, code: 'not-a-package' } as const;
  try {
    if (ArrayBuffer.isView(source)) {
      if (typedArrayName.call(source) !== 'Uint8Array') return refused;
      const size = viewByteLength.call(source) as number;
      if (size > maxBytes) return { ok: false, code: 'package-too-large' };
      // The constructor reads the view's own slots, and throws for a detached buffer.
      return { ok: true, bytes: new Uint8Array(source as Uint8Array) };
    }
    const size = bufferLength(source);
    if (size === null) return refused;
    if (size > maxBytes) return { ok: false, code: 'package-too-large' };
    return { ok: true, bytes: new Uint8Array(new Uint8Array(source as ArrayBuffer)) };
  } catch {
    return refused;
  }
}

// The bytes that an engine producer made for one session and gave away, such as the save of the
// file session's own store. Nobody else holds them, so the session takes them without a copy.
const handedOver = new WeakSet<object>();

/** Mark `bytes` as made for one session and given away, with no other holder. @internal */
export function handOver(bytes: Uint8Array): Uint8Array {
  handedOver.add(bytes);
  return bytes;
}

/**
 * The bytes of a public boundary as the session's own: bytes that were handed over (`handOver`)
 * as they are, once, and any other value as an owned copy (`ownedBytes`). @internal
 */
export function takeBytes(source: unknown, maxBytes?: number): OwnedBytes {
  if (typeof source === 'object' && source !== null && handedOver.delete(source))
    return { ok: true, bytes: source as Uint8Array };
  return ownedBytes(source, maxBytes);
}
