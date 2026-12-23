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
