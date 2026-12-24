// Measure elapsed times on the observer clock. A callback in the page cannot prove presentation.
import { strict as assert } from 'node:assert';
import { numeric } from './digits';
import type { Step, Observed } from './links';
import {
  captureFrame,
  FrameStream,
  readFacts,
  type RawFrame,
  type Session,
} from '../../action-response/session';
import {
  crop,
  decodePng,
  difference,
  caretColumns,
  pixel,
  type Rect,
  type Image,
} from '../../action-response/pixels';

const same = (a: Image, b: Image) => difference(a, b, 0).pixels === 0;
function round({ x, y, width, height }: Rect): Rect {
  return {
    x: Math.round(x),
    y: Math.round(y),
    width: Math.round(width),
    height: Math.round(height),
  };
}

type Active = 'A1' | 'B3' | 'C3';
const places = { A1: [0, 0], B3: [1, 2], C3: [2, 2] } as const;

// The name box follows the selection at once. The outline moves in the next animation frame.
// Between them the name is new and the outline is on the old cell. The synthetic sheet has
// uniform rows and columns, so the outline must also be at the position of the wanted cell.
// This function runs in the page.
function geometry({ name, col, row }: { name: string; col: number; row: number }) {
  if (document.querySelector<HTMLInputElement>('.xlsx-name-box')?.value !== name) return null;
  const scroller = document.querySelector('.xlsx-scroller');
  const origin = document.querySelector('.xlsx-overlay')?.getBoundingClientRect();
  const box = document.querySelector('.xlsx-active-cell')?.getBoundingClientRect();
  const header = document.querySelector('.answer')?.getBoundingClientRect();
  const status = document.querySelector('#status')?.getBoundingClientRect();
  const end = document.querySelector('#end')?.getBoundingClientRect();
  const notice = document.querySelector('.xlsx-status-strip')?.getBoundingClientRect();
  const footer = document.querySelector('.xlsx-footer')?.getBoundingClientRect();
  if (!notice?.height || !footer?.height) return null;
  if (!scroller || !origin || !status?.width || !box?.width || !header?.width || !end?.width)
    return null;
  const dx = box.x - origin.x + scroller.scrollLeft - col * box.width;
  const dy = box.y - origin.y + scroller.scrollTop - row * box.height;
  if (Math.abs(dx) >= 1 || Math.abs(dy) >= 1) return null;
  return {
    belowGrid:
      scroller.getBoundingClientRect().bottom <= notice.top + 1 && notice.bottom <= footer.top + 1,
    status: status.toJSON() as Rect,
    box: box.toJSON() as Rect,
    header: header.toJSON() as Rect,
    end: end.toJSON() as Rect,
  };
}

// D4 moves by one row when the view returns from the distant cell. The status strip keeps
// its space between the grid and the footer in every frame that we check.
async function regions(session: Session, active: Active, step: Step) {
  const [col, row] = places[active];
  const handle = await session.page
    .waitForFunction(geometry, { name: active, col, row })
    .catch((cause) => {
      throw Error('missing selection geometry at ' + step, { cause });
    });
  const bounds = await handle.jsonValue();
  await handle.dispose();
  assert(bounds, 'missing frame geometry');
  assert(bounds.belowGrid, 'expected the status strip between the grid and footer at ' + step);
  const { box, header, end } = bounds;
  const { x, y, width, height } = box;
  const rect = round({
    x: x + (3 - col) * width + 2,
    y: y + (3 - row) * height + 2,
    width: width - 2,
    height: height - 4,
  });
  const singleColumn = step === 'warm' || step === 'current' ? 1 : 2;
  const singleRow = step === 'warm' ? 2 : 1;
  const offset = (c: number, r: number) => ({
    ...rect,
    x: rect.x + Math.round((c - 3) * width),
    y: rect.y + Math.round((r - 3) * height),
  });
  return (im: Image) => ({
    quantity: crop(im, offset(1, 1)),
    single: crop(im, offset(singleColumn, singleRow)),
    pair: crop(im, offset(3, 2)),
    cell: crop(im, rect),
    header: crop(im, round(header)),
    active: crop(im, round(box)),
    status: crop(im, round(bounds.status)),
    b3: crop(im, round({ x: x + (1 - col) * width, y: y + (2 - row) * height, width, height })),
    c3: crop(im, round({ x: x + (2 - col) * width, y: y + (2 - row) * height, width, height })),
    end: crop(im, round(end)),
  });
}
type Picture = ReturnType<Awaited<ReturnType<typeof regions>>>;
type Sample = Picture & { at: number };

// The fixture has a light sheet and a two-pixel selection outline. Look for
// all four edges in the same two cells on both sides of the arrow key.
function dark(im: Image, x: number, y: number) {
  const { r, g, b } = pixel(im, x, y);
  return (r + g + b) / 3 < 164;
}
function selected(im: Image) {
  const w = im.width,
    h = im.height;
  if (w < 10 || h < 10) return false;
  function edge(length: number, hit: (i: number) => boolean) {
    let count = 0;
    for (let i = 2; i < length - 2; i++) if (hit(i)) count++;
    return count >= (length - 4) * 0.9;
  }
  return (
    edge(w, (x) => dark(im, x, 0) || dark(im, x, 1)) &&
    edge(w, (x) => dark(im, x, h - 1) || dark(im, x, h - 2)) &&
    edge(h, (y) => dark(im, 0, y) || dark(im, 1, y)) &&
    edge(h, (y) => dark(im, w - 1, y) || dark(im, w - 2, y))
  );
}
function labelInk(im: Image) {
  // Ignore the outside of the badge. Its background alone cannot prove text.
  let ink = 0,
    light = 0;
  for (let y = 2; y < im.height - 2; y++)
    for (let x = 3; x < im.width - 3; x++) {
      if (dark(im, x, y)) ink++;
      else light++;
    }
  return ink >= 12 && light > ink;
}
function transitions(pending: Picture, stale: Picture, calculating: Picture, key: Picture) {
  const changed = (a: Image, b: Image) =>
    a.width !== b.width || a.height !== b.height || !same(a, b);
  assert(
    !changed(calculating.status, key.status) &&
      changed(pending.status, stale.status) &&
      changed(stale.status, calculating.status) &&
      changed(pending.status, calculating.status),
    'unchanged status'
  );
  assert(
    selected(calculating.b3) && !selected(calculating.c3) && !selected(key.b3) && selected(key.c3),
    'selection did not move'
  );
}

function judge(p: Picture, f: Sample, after: number, expected?: Picture) {
  // If the header changed before the canvas, the two owners disagree in this frame.
  const match = same(f.header, p.header);
  if (match) assert(same(f.cell, p.cell), 'header with wrong cell');
  if (expected) {
    assert(same(f.cell, expected.cell), 'obsolete paint');
    assert(same(f.header, expected.header), 'obsolete header');
    assert(same(f.quantity, expected.quantity), 'obsolete quantity');
    assert(
      same(f.active, expected.active) && same(f.b3, expected.b3) && same(f.c3, expected.c3),
      'obsolete selection'
    );
  }
  return (
    f.at >= after &&
    match &&
    same(f.quantity, p.quantity) &&
    same(f.active, p.active) &&
    same(f.status, p.status) &&
    same(f.b3, p.b3) &&
    same(f.c3, p.c3) &&
    (!expected || same(f.end, p.end))
  );
}

export class Frames {
  readonly stream: FrameStream;
  readonly observed: Observed = {};
  private queue: RawFrame[] = [];
  private start = 0;
  private loss = 0;
  constructor(
    private driver: Session,
    private origin: number
  ) {
    this.stream = new FrameStream(driver);
  }

  async draft() {
    const draft = (await readFacts(this.driver)).editor;
    assert(draft?.value === '4' && draft.selection.every((n) => n === 1));
    assert(
      await this.driver.page
        .locator('textarea.xlsx-cell-editor')
        .evaluate((t) => t === document.activeElement)
    );
    const columns = caretColumns(decodePng(await captureFrame(this.driver)), draft.rect, 13);
    assert(
      columns.some((c) => Math.abs(c - draft.caretX!) <= 2),
      'caret pixels'
    );
  }
  // The name is correct in each control. Only the position of the outline can refuse it.
  async misplaced(active: Active) {
    const [col, row] = places[active];
    const at = (c: number, r: number) =>
      this.driver.page.evaluate(geometry, { name: active, col: c, row: r });
    assert(await at(col, row), 'missing frame geometry');
    assert.equal(await at(col + 1, row), null, 'accepted an outline in another column');
    assert.equal(await at(col, row + 1), null, 'accepted an outline in another row');
  }
  begin() {
    this.queue = [];
    let bytes = 0;
    this.stream.listen((f) => {
      bytes += f.png.length;
      if (this.queue.length >= 20 || bytes > 900 * 1024) this.loss++;
      else this.queue.push(f);
    });
    this.start = performance.now();
    return this.start;
  }
  async see(label: Step, active: Active, ink: boolean, expected?: Picture, after = this.start) {
    const take = await regions(this.driver, active, label);
    const png = await captureFrame(this.driver);
    const p = take(decodePng(png));
    assert(
      p.quantity.data.some((v) => v < 80),
      'missing quantity at ' + label
    );
    assert(labelInk(p.status), 'missing status at ' + label);
    assert(selected(p.active), 'missing selection at ' + label);
    assert.equal(
      p.cell.data.some((v) => v < 80),
      ink,
      'grid ink at ' + label
    );
    if (expected) {
      assert(!same(expected.end, p.end), 'missing post-delivery hover');
      assert(same(expected.cell, p.cell) && same(expected.header, p.header), 'late result');
    }
    let first: number | undefined;
    for (let i = 0; i < 60 && first === undefined; i++) {
      if (!this.queue.length) await Bun.sleep(8);
      for (const f of this.queue.splice(0)) {
        const frame = { ...take(decodePng(f.png)), at: f.receivedAt };
        if (judge(p, frame, after, expected)) first ??= frame.at;
      }
    }
    this.stream.listen(null);
    assert.equal(this.loss, 0, 'lost frame');
    assert(first !== undefined, 'missing frame ' + label);
    this.observed[label] = { start: this.start - this.origin, end: first - this.origin };
    return p;
  }
}

// Reuse the observed old total as a faulty post-delivery frame.
export function controls(
  warm: Picture,
  old: Picture,
  newer: Picture,
  pending: Picture,
  stale: Picture,
  late: Picture,
  calculating: Picture,
  key: Picture
) {
  transitions(pending, stale, calculating, key);
  assert.throws(
    () =>
      transitions(pending, stale, calculating, { ...key, b3: calculating.b3, c3: calculating.c3 }),
    /selection did not move/
  );
  assert.throws(
    () => transitions(pending, { ...stale, status: calculating.status }, calculating, key),
    /unchanged status/
  );
  assert(
    same(warm.quantity, pending.quantity) &&
      same(stale.quantity, calculating.quantity) &&
      same(calculating.quantity, key.quantity) &&
      same(newer.quantity, late.quantity) &&
      !same(newer.quantity, warm.quantity) &&
      same(stale.quantity, old.quantity) &&
      !same(stale.quantity, pending.quantity) &&
      !same(newer.quantity, old.quantity),
    'quantity pixels'
  );
  for (const p of [warm, old, newer, late]) numeric(p.cell, p.single, p.pair, pending.cell);
  assert.throws(
    () => numeric(old.cell, newer.single, newer.pair, pending.cell),
    /wrong leading digit/
  );
  assert(!same(old.cell, warm.cell) && !same(old.cell, newer.cell) && !same(newer.cell, warm.cell));
  assert.throws(() => judge(pending, { ...pending, cell: warm.cell, at: 1 }, 0), /wrong cell/);
  assert.throws(
    () => judge(late, { ...late, header: old.header, cell: old.cell, at: 1 }, 0, newer),
    /obsolete paint/
  );
  assert.throws(
    () => judge(late, { ...late, header: old.header, at: 1 }, 0, newer),
    /obsolete header/
  );
  assert.throws(
    () => judge(late, { ...late, quantity: old.quantity, at: 1 }, 0, newer),
    /obsolete quantity/
  );
  assert(!judge(late, { ...late, at: 1 }, 2, newer), 'accepted an earlier capture');
}
