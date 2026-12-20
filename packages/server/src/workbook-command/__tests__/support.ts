/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/** Shared helpers for the command boundary tests. Synthetic values only. */
import { createHash } from 'node:crypto';
import { decodeCommand } from '../decode';
import { contentDigest } from '../digest';
import type { CommandEnvelope, ContentDigest, DigestPort, SessionGeneration } from '../types';

export const GEN = 'a1b2c3d4e5f60718293a4b5c6d7e8f90' as SessionGeneration;

/** SHA-256 through the host hash: the reference for the Web Crypto port. */
export const nodeDigest: DigestPort = async (bytes) =>
  new Uint8Array(createHash('sha256').update(bytes).digest());

export function bytes(value: unknown): Uint8Array {
  return new TextEncoder().encode(typeof value === 'string' ? value : JSON.stringify(value));
}

export function text(b: Uint8Array): string {
  return new TextDecoder('utf-8', { ignoreBOM: true }).decode(b);
}

export function setValue(ref: string, value: unknown, sheet = 'Sheet1'): Record<string, unknown> {
  return { op: 'setCellValue', sheet, ref, value };
}

export function edit(
  requestId: number,
  baseRevision: number,
  ops: unknown[],
  extra: Record<string, unknown> = {}
): Record<string, unknown> {
  return { protocol: 1, generation: GEN, requestId, baseRevision, kind: 'edit', ops, ...extra };
}

export function history(
  kind: 'undo' | 'redo',
  requestId: number,
  baseRevision: number
): Record<string, unknown> {
  return { protocol: 1, generation: GEN, requestId, baseRevision, kind };
}

export function number(n: number): Record<string, unknown> {
  return { type: 'number', value: n };
}

/** Decodes a command that must be valid. */
export function envelope(input: unknown): CommandEnvelope {
  const out = decodeCommand(bytes(input));
  if (!out.ok) throw new Error(`refused: ${out.code} ${out.field ?? ''}`);
  return out.envelope;
}

export async function digestOf(env: CommandEnvelope): Promise<ContentDigest> {
  const out = await contentDigest(env.canonical, nodeDigest);
  if (!out.ok) throw new Error('digest failed');
  return out.digest;
}

/** A selection of one cell. */
export function oneCell(row: number, col: number, sheet = 'Sheet1'): Record<string, unknown> {
  return {
    sheet,
    active: { row, col },
    anchor: { row, col },
    focus: { row, col },
    range: [row, col, row, col],
  };
}
