// The entry of the shipped bundle of the report checks (`shipped.ts`). `Bun.build` bundles it
// with `__XLSX_SHIPPING__` defined as `true` and syntax minification, as the package build does
// (`packages/core/tsup.config.ts`). The guarded work probes of `pivot-cells.ts` are then dead
// code, and `indexOf` runs its shipped branch. The entry keeps the counter recorder of the report
// preview so that a check can show that no guarded call ran; no package entry exports it. The
// sheet index module is exported whole: in the bundle, and only there, it also holds the call
// counter that `shipped.ts` adds to `sheetIndex` (`SHIPPED_PROBE`).

export { readXlsx } from '../../../../packages/core/src/store/package/package.ts';
export { storedCellsIn } from '../../../../packages/core/src/store/pivot/pivot-cells.ts';
export { pivotWorkTestRecorder } from '../../../../packages/core/src/store/pivot/pivot-work.ts';
export * as sheetIndexModule from '../../../../packages/core/src/store/workbook/sheet-index.ts';
