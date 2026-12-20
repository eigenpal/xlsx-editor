// The reader of the planning inventory (server-workbook-calculation task 4.1): the table of
// `openspec/changes/server-workbook-calculation/function-register.md` and the separate cases of
// `functions.md`. Development-only. It reads trusted repository files and checks every field
// against the fixed column vocabulary, so a changed or misspelled row stops the build.
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  COSTS,
  RECHECKS,
  REFERENCE_RULES,
  TREATMENTS,
  type InventoryRow,
} from '../../packages/server/src/function-register/types';

export const REPO = join(import.meta.dir, '..', '..');
export const REGISTER_MD = join(
  REPO,
  'openspec/changes/server-workbook-calculation/function-register.md'
);
export const FUNCTIONS_MD = join(REPO, 'openspec/changes/server-workbook-calculation/functions.md');
export const PREDEFINED = join(REPO, 'reference/ecma-376/part1/predefined-functions.txt');
export const OUT = join(REPO, 'packages/server/src/function-register/inventory.generated.ts');

/** The most rows and the longest line that the reader takes: trusted planning bounds. */
export const MAX_ROWS = 2000;
export const MAX_LINE = 400;

const NAME = /^(?:_xl[a-z]+\.)?\.?[A-Za-z][A-Za-z0-9._]*$/;
const CLAUSE = /^18\.17\.7\.([1-9][0-9]*)$/;

function oneOf<T extends string>(list: readonly T[], value: string, what: string, line: number): T {
  if (!(list as readonly string[]).includes(value))
    throw new Error(`function-register.md:${line}: unknown ${what} "${value}"`);
  return value as T;
}

/** The table rows of the register text, in order, with the exact lines that they come from. */
export function registerRows(text: string): { rows: InventoryRow[]; lines: string[] } {
  const rows: InventoryRow[] = [];
  const lines: string[] = [];
  const seen = new Set<string>();
  text.split('\n').forEach((line, i) => {
    // Account for whitespace around optional edge pipes. A row with an
    // unfamiliar first field must be rejected, never dropped from the digest.
    const trimmed = line.trim();
    if (!trimmed.includes('|')) return;
    if (/^\|\s*Identifier\s*\|/.test(trimmed) || /^\|[\s:|-]+\|$/.test(trimmed)) return;
    const at = i + 1;
    if (line.length > MAX_LINE || rows.length >= MAX_ROWS)
      throw new Error(`function-register.md:${at}: bound`);
    const fields = trimmed
      .replace(/^\|/, '')
      .replace(/\|$/, '')
      .split('|')
      .map((s) => s.trim());
    if (fields.length !== 7 || fields.some((f) => f === ''))
      throw new Error(`function-register.md:${at}: a row needs seven fields`);
    const [quoted, family, definition, treatment, recheck, references, cost] = fields as [
      string,
      string,
      string,
      string,
      string,
      string,
      string,
    ];
    const name = quoted.slice(1, -1);
    if (!quoted.startsWith('`') || !quoted.endsWith('`') || !NAME.test(name))
      throw new Error(`function-register.md:${at}: identifier ${quoted}`);
    const key = name.toUpperCase();
    if (seen.has(key)) throw new Error(`function-register.md:${at}: duplicate ${name}`);
    seen.add(key);
    if (definition !== 'Extension' && !CLAUSE.test(definition))
      throw new Error(`function-register.md:${at}: definition ${definition}`);
    rows.push({
      name,
      family,
      definition: definition === 'Extension' ? 'extension' : definition,
      treatment: oneOf(TREATMENTS, treatment, 'treatment', at),
      recheck: oneOf(RECHECKS, recheck, 'recheck', at),
      references: oneOf(REFERENCE_RULES, references, 'references', at),
      cost: oneOf(COSTS, cost, 'cost', at),
    });
    lines.push(line);
  });
  return { rows, lines };
}

/** The SHA-256 of the exact table lines: the digest that a version bump reviews. */
export function inventoryDigest(lines: readonly string[]): string {
  return createHash('sha256').update(lines.join('\n')).digest('hex');
}

/** The predefined names of ECMA-376 Part 1, 18.17.7, by subclause number. */
export function predefinedNames(text: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const line of text.split('\n')) {
    if (line.trim() === '' || line.startsWith('#')) continue;
    const m = /^18\.17\.7\.(\d+) ([A-Z][A-Z0-9.]*)$/.exec(line);
    if (!m) throw new Error(`predefined-functions.txt: ${line}`);
    out.set(Number(m[1]), m[2]!);
  }
  return out;
}

/** The identifiers that `functions.md` lists in backquotes under a heading, in order. */
export function quotedUnder(text: string, heading: string): string[] {
  const start = text.indexOf(`## ${heading}`);
  if (start < 0) throw new Error(`functions.md: no heading ${heading}`);
  const end = text.indexOf('\n## ', start + 3);
  const section = text.slice(start, end < 0 ? undefined : end);
  return [...section.matchAll(/`([^`\s]+)`/g)].map((m) => m[1]!);
}

export const readText = (path: string): string => readFileSync(path, 'utf8');
