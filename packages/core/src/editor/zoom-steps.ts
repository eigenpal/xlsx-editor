// The zoom of a sheet view: its limits (`x:sheetView/@zoomScale`, `CT_SheetView`, ECMA-376 Part 1,
// 18.3.1.87) and the steps of the zoom commands.

/** The zoom limits of `x:sheetView/@zoomScale` (10 to 400%). */
export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 4;

export const clampZoom = (z: number): number =>
  Number.isFinite(z) ? Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Math.round(z * 100) / 100)) : 1;

/** The steps of the zoom commands. A fit uses those from 50% (`FIT_ZOOMS`, `grid-fit.ts`). */
export const ZOOM_STEPS: readonly number[] = [
  0.1, 0.25, 0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4,
];

/** The zoom one step in (+1) or out (-1) from `z`, held at the first or the last step. */
export const zoomStepFrom = (z: number, direction: 1 | -1): number =>
  direction > 0
    ? (ZOOM_STEPS.find((s) => s > z + 0.001) ?? ZOOM_STEPS[ZOOM_STEPS.length - 1]!)
    : ([...ZOOM_STEPS].reverse().find((s) => s < z - 0.001) ?? ZOOM_STEPS[0]!);
