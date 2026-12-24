/** One corner mark of a stale cell, in CSS pixels of the grid overlay. */
export interface StaleMark {
  readonly x: number;
  readonly y: number;
  readonly leg: number;
}

/** The corner marks in the overlay of the grid, from the one path that draws them. */
export function staleMarksOf(host: ParentNode): StaleMark[] {
  const path = host.querySelector('.xlsx-overlay > .xlsx-stale-cells > .xlsx-stale-cells__edge');
  return [...(path?.getAttribute('d') ?? '').matchAll(/M(\S+) (\S+)h([^l]+)l/g)].map((m) => ({
    x: Number(m[1]),
    y: Number(m[2]),
    leg: Number(m[3]),
  }));
}

/** One sign of a formula cell with no result, in CSS pixels of the grid overlay. */
export interface NoResultSign {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** The signs of the cells with no result, from the one path that draws their plates. */
export function noResultSignsOf(host: ParentNode): NoResultSign[] {
  const path = host.querySelector('.xlsx-stale-cells > [data-no-result="plate"]');
  const scale = Number(/^scale\((.+)\)$/.exec(path?.getAttribute('transform') ?? '')?.[1]);
  // Each plate is 15 by 13 units.
  return [...(path?.getAttribute('d') ?? '').matchAll(/M(\S+) ([\d.]+)m/g)].map((m) => ({
    x: Number(m[1]) * scale,
    y: Number(m[2]) * scale,
    width: 15 * scale,
    height: 13 * scale,
  }));
}
