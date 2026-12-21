/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Inert file declarations of external data.
 *
 * A workbook can declare where its data came from:
 *
 * - `x:connection` (`CT_Connection`, ECMA-376 Part 1, 18.13.1) in the connections part, with its
 *   `sourceFile`, `odcFile`, `refreshOnLoad` and `credentials` (`ST_CredMethod`) attributes.
 * - `x:queryTable` (`CT_QueryTable`, ECMA-376 Part 1, 18.12.2), with its `connectionId` and
 *   `refreshOnLoad` attributes.
 * - `x:externalLink` (`CT_ExternalLink`, ECMA-376 Part 1, 18.14.8), and its `x:externalBook`
 *   (`CT_ExternalBook`, ECMA-376 Part 1, 18.14.7) with the `r:id` of the external workbook.
 *
 * Each of these is attacker-controlled data. It is never a grant, a source identity or a request.
 * This module keeps only the kind, the part name, a bounded display label and whether the file
 * asks for a refresh on load. It drops every address, file name, relationship target and
 * credential setting. The result has no member that the authority accepts, so a declaration
 * cannot start a read, a refresh or a request. The host shows each one as unavailable until the
 * host itself registers a source and grants it.
 */

export const DECLARATION_KINDS = ['connection', 'queryTable', 'externalLink'] as const;
export type DeclarationKind = (typeof DECLARATION_KINDS)[number];

export interface InertFileDeclaration {
  readonly kind: DeclarationKind;
  /** The package part that holds the declaration, such as `/xl/connections.xml`. */
  readonly part: string;
  /** The stored `name`, bounded and without control characters, or `null`. Display only. */
  readonly label: string | null;
  /** The stored `refreshOnLoad` value. Recorded, never acted on. */
  readonly refreshOnLoadRequested: boolean;
  /** Always `unavailable`: only a host grant can make data available. */
  readonly availability: 'unavailable';
}

export interface DeclarationLimits {
  readonly maxDeclarations: number;
  readonly maxLabelLength: number;
}

export const DEFAULT_DECLARATION_LIMITS: DeclarationLimits = Object.freeze({
  maxDeclarations: 1024,
  maxLabelLength: 255,
});

export interface InertDeclarationSet {
  readonly declarations: readonly InertFileDeclaration[];
  /** Entries past `maxDeclarations`, counted and not read. */
  readonly skipped: number;
  /** Entries with an unknown kind or an unsafe part name. */
  readonly rejected: number;
}

const PART_PATTERN = /^\/xl\/[A-Za-z0-9._/-]{1,200}$/;
// Control characters of C0 and C1, which a display label never keeps.
const CONTROL = /[\u0000-\u001f\u007f-\u009f]/g;

function safePart(value: unknown): string | null {
  if (typeof value !== 'string' || !PART_PATTERN.test(value)) return null;
  if (value.includes('..') || value.includes('//')) return null;
  return value;
}

function safeLabel(value: unknown, maxLength: number): string | null {
  if (typeof value !== 'string') return null;
  const clean = value.slice(0, maxLength).replace(CONTROL, '');
  return clean.length === 0 ? null : clean;
}

/**
 * Checks host limits before any use: each must be a non-negative safe integer. A fraction, a
 * negative number, `NaN` or `Infinity` throws `RangeError`, so a count or a label length is never
 * computed from a value that is not a whole number.
 */
function checkedLimits(limits: DeclarationLimits): DeclarationLimits {
  for (const key of ['maxDeclarations', 'maxLabelLength'] as const) {
    const value: unknown = limits?.[key];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) {
      throw new RangeError(`Declaration limit ${key} must be a non-negative safe integer.`);
    }
  }
  return limits;
}

/**
 * Copies the inert facts of each declaration from parser output. Reads at most
 * `maxDeclarations` entries. Never reads an address, a file name or a relationship target.
 */
export function inertDeclarations(
  entries: readonly unknown[],
  limits: DeclarationLimits = DEFAULT_DECLARATION_LIMITS
): InertDeclarationSet {
  const { maxDeclarations, maxLabelLength } = checkedLimits(limits);
  const total = Array.isArray(entries) ? entries.length : 0;
  const readCount = Math.min(total, maxDeclarations);
  const declarations: InertFileDeclaration[] = [];
  let rejected = 0;
  for (let i = 0; i < readCount; i += 1) {
    const entry: unknown = entries[i];
    if (typeof entry !== 'object' || entry === null) {
      rejected += 1;
      continue;
    }
    const raw = entry as Record<string, unknown>;
    const kind = raw.kind;
    const part = safePart(raw.part);
    if (!(DECLARATION_KINDS as readonly unknown[]).includes(kind) || part === null) {
      rejected += 1;
      continue;
    }
    declarations.push(
      Object.freeze({
        kind: kind as DeclarationKind,
        part,
        label: kind === 'externalLink' ? null : safeLabel(raw.name, maxLabelLength),
        refreshOnLoadRequested: raw.refreshOnLoad === true,
        availability: 'unavailable' as const,
      })
    );
  }
  return Object.freeze({
    declarations: Object.freeze(declarations),
    skipped: total - readCount,
    rejected,
  });
}
