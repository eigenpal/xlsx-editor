/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The content digest of a command: SHA-256 of its canonical bytes, through an injected port.
 *
 * The default port is the standard Web Crypto `crypto.subtle.digest`, read from the global object
 * when it is called. It needs no `node:` module, so the worker bundle can use it. A host can inject
 * another port. A port that throws, rejects or answers other than 32 bytes is a typed refusal.
 */
import type { CommandRefusal, ContentDigest, DigestPort } from './types';

const DIGEST_BYTES = 32;
const HEX = Array.from({ length: 256 }, (_, n) => n.toString(16).padStart(2, '0'));

interface SubtleDigest {
  digest(algorithm: 'SHA-256', data: Uint8Array): Promise<ArrayBuffer>;
}

/** SHA-256 through Web Crypto. Rejects when the runtime has no Web Crypto. */
export const webCryptoDigest: DigestPort = async (bytes) => {
  const subtle = (globalThis as { crypto?: { subtle?: SubtleDigest } }).crypto?.subtle;
  if (subtle === undefined) throw new Error('Web Crypto is not available');
  return new Uint8Array(await subtle.digest('SHA-256', bytes));
};

/** Lowercase hexadecimal of 32 bytes, or `null` for any other answer. */
export function hexDigest(bytes: unknown): ContentDigest | null {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength !== DIGEST_BYTES) return null;
  let out = '';
  for (let i = 0; i < DIGEST_BYTES; i += 1) out += HEX[bytes[i]!]!;
  return out as ContentDigest;
}

/** Whether `value` is the text form of a digest. */
export function isContentDigest(value: unknown): value is ContentDigest {
  if (typeof value !== 'string' || value.length !== DIGEST_BYTES * 2) return false;
  for (let i = 0; i < value.length; i += 1) {
    const c = value.charCodeAt(i);
    if (!((c >= 0x30 && c <= 0x39) || (c >= 0x61 && c <= 0x66))) return false;
  }
  return true;
}

/**
 * The digest of canonical command bytes. The port gets an owned plain copy, so it cannot change
 * the bytes that the record keeps. `slice` is not enough: on a `Buffer` it returns a view.
 */
export async function contentDigest(
  canonical: Uint8Array,
  port: DigestPort = webCryptoDigest
): Promise<{ readonly ok: true; readonly digest: ContentDigest } | CommandRefusal> {
  let answer: unknown;
  try {
    answer = await port(new Uint8Array(canonical));
  } catch {
    return Object.freeze({ ok: false, code: 'digest-failed', field: 'body' });
  }
  const digest = hexDigest(answer);
  if (digest === null) return Object.freeze({ ok: false, code: 'digest-failed', field: 'body' });
  return { ok: true, digest };
}
