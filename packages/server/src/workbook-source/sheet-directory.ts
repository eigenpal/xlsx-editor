/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// x:sheets (CT_Sheets, 18.2.20) stores workbook order. x:sheet/@sheetId
// (CT_Sheet, 18.2.19) does not identify the current position of a sheet.
import { sheetNameKey } from '@xlsx-editor.dev/core/store';
import type { SheetId, SheetLookup, SheetOrder } from '../formula-engine/source';
import type { WorkbookSnapshot } from './snapshot';

export function sheetDirectory<T extends { readonly id: SheetId; readonly available: boolean }>(
  snapshot: WorkbookSnapshot,
  dataAt: (position: number) => T
) {
  const ordinals = new Map<SheetId, number>();
  const byKey = new Map<string, number | null>();
  for (const [i, sheet] of snapshot.sheets.entries()) {
    ordinals.set(sheet.id, i);
    const key = sheetNameKey(sheet.name);
    byKey.set(key, byKey.has(key) ? null : i);
  }
  // Preserve a missing name and a collision as distinct outcomes. A name
  // or position query needs no worksheet index, even for a hidden sheet.
  const order: SheetOrder = Object.freeze({
    count: snapshot.sheets.length,
    position: (id: SheetId) => ordinals.get(id),
    named: (key: string) => byKey.get(key),
  });
  function sheet(key: string): SheetLookup {
    const ordinal = order.named(key);
    if (ordinal === undefined) return undefined;
    if (ordinal === null) return { unavailable: true };
    const data = dataAt(ordinal);
    return data.available ? { id: data.id } : { unavailable: true };
  }
  function byId(id: SheetId): T | undefined {
    const ordinal = order.position(id);
    return ordinal === undefined ? undefined : dataAt(ordinal);
  }
  return { order, sheet, byId };
}
