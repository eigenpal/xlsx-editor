// The redaction rules of the action inventory. Source files, evidence files and exemption files
// are untrusted. Only three kinds of string leave this directory: a repository-relative path that
// passes `safePath`, a token that passes `safeToken`, and a lowercase hexadecimal digest. Any
// other string literal becomes an opaque digest token, so a report never carries source text,
// workbook data, an absolute path or a secret.

import { createHash } from 'node:crypto';

/** Hexadecimal SHA-256 of a string. */
export function sha256(text: string): string {
  return createHash('sha256').update(text).digest('hex');
}

const TOKEN = /^[A-Za-z0-9_.:+\-=[\]()<>,|?*#@]{1,96}$/;
const KEY_NAMES: Readonly<Record<string, string>> = { ' ': 'Space', '\t': 'Tab', '': 'empty' };

// Keep the fixed command choices readable. Other literal arguments can hold
// arbitrary data even when they consist entirely of identifier characters.
const COMMAND_WORDS = new Set([
  '',
  'bold',
  'italic',
  'underline',
  'edit',
  'enter',
  'undo',
  'redo',
  'left',
  'right',
  'up',
  'down',
  'data-no-focus-ring',
]);

export function argumentToken(text: string): string {
  return COMMAND_WORDS.has(text) ? safeToken(text) : `lit#${sha256(text).slice(0, 12)}`;
}

/**
 * A literal from source as an allowlisted token, or `lit#` and the first 12 digits of its digest.
 * A key name of one space or one tab, and the empty string, get a readable name.
 */
export function safeToken(text: string): string {
  if (Object.hasOwn(KEY_NAMES, text)) return KEY_NAMES[text]!;
  if (TOKEN.test(text) && !text.includes('..')) return text;
  return `lit#${sha256(text).slice(0, 12)}`;
}

const PATH = /^[A-Za-z0-9_@.\-]+(\/[A-Za-z0-9_@.\-]+)*$/;

/** True for a repository-relative POSIX path with no `..`, no empty part and no leading `/`. */
export function safePath(path: string): boolean {
  if (path.length === 0 || path.length > 300 || !PATH.test(path)) return false;
  return !path.split('/').some((part) => part === '..' || part === '.');
}

// `&` joins the `when` tokens of a route ID, as in `key:...:Escape?expr&readOnly>...`.
const ID = /^[A-Za-z0-9_.:+\-=/[\]()<>,|?#@*&]{1,400}$/;

/** True for a subject ID or a check ID that a report may carry. */
export function safeId(id: string): boolean {
  return ID.test(id) && !id.includes('..') && !/(^|[^A-Za-z0-9_)-])\//.test(id);
}

const HEX = /^[0-9a-f]{16,64}$/;

/** True for a lowercase hexadecimal digest of 16 to 64 digits. */
export function safeDigest(text: string): boolean {
  return HEX.test(text);
}

const LABEL = /^[A-Za-z0-9_.\- ]{1,120}$/;

/** True for a short reviewed label: an owner name or a reason. No paths, no markup. */
export function safeLabel(text: string): boolean {
  return LABEL.test(text) && text.trim() === text;
}
