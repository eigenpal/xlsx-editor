// Pixel reads of the response observer: crop, compare, and find the cell editor box, the caret
// and the text ink in one painted frame. Pure functions over RGBA buffers, with no browser and
// no editor import, so a unit test can feed them synthetic images.
//
// No ECMA-376 subclause applies: these functions read the pixels of a browser frame, not the
// content of a workbook.

import { PNG } from 'pngjs';

/** An RGBA image, 4 bytes for each pixel, row by row. */
export interface Image {
  readonly width: number;
  readonly height: number;
  readonly data: Uint8Array;
}

/** A rectangle in whole CSS pixels of the frame. */
export interface Rect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** An sRGB color, 0 to 255 for each channel. */
export interface Rgb {
  readonly r: number;
  readonly g: number;
  readonly b: number;
}

/** The largest frame that the observer decodes: a bound on memory for one frame. */
export const MAX_FRAME_PIXELS = 4096 * 4096;

/** Decodes a PNG frame. Throws on a frame larger than `MAX_FRAME_PIXELS`. */
export function decodePng(bytes: Uint8Array): Image {
  // The width and height are in the IHDR chunk, at bytes 16 to 23, before any allocation.
  if (bytes.length < 24) throw new Error('frame: not a PNG');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const width = view.getUint32(16);
  const height = view.getUint32(20);
  if (width === 0 || height === 0 || width * height > MAX_FRAME_PIXELS)
    throw new Error('frame: size out of bounds');
  const png = PNG.sync.read(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
  return { width: png.width, height: png.height, data: new Uint8Array(png.data) };
}

/** Encodes an image as PNG, for the screenshots of the local evidence. */
export function encodePng(image: Image): Uint8Array {
  const png = new PNG({ width: image.width, height: image.height });
  png.data.set(image.data);
  return new Uint8Array(PNG.sync.write(png));
}

/** `rect` cut to the bounds of `image`, or null when nothing is left. */
export function clampRect(image: Image, rect: Rect): Rect | null {
  const x0 = Math.max(0, Math.floor(rect.x));
  const y0 = Math.max(0, Math.floor(rect.y));
  const x1 = Math.min(image.width, Math.ceil(rect.x + rect.width));
  const y1 = Math.min(image.height, Math.ceil(rect.y + rect.height));
  return x1 > x0 && y1 > y0 ? { x: x0, y: y0, width: x1 - x0, height: y1 - y0 } : null;
}

/** The pixels of `rect`, as a new image. Throws when `rect` is outside the image. */
export function crop(image: Image, rect: Rect): Image {
  const r = clampRect(image, rect);
  if (!r || r.width !== rect.width || r.height !== rect.height)
    throw new RangeError('crop: rectangle outside the frame');
  const data = new Uint8Array(r.width * r.height * 4);
  for (let y = 0; y < r.height; y += 1) {
    const from = ((r.y + y) * image.width + r.x) * 4;
    data.set(image.data.subarray(from, from + r.width * 4), y * r.width * 4);
  }
  return { width: r.width, height: r.height, data };
}

/** The color at `x`, `y`. */
export function pixel(image: Image, x: number, y: number): Rgb {
  const i = (y * image.width + x) * 4;
  return { r: image.data[i]!, g: image.data[i + 1]!, b: image.data[i + 2]! };
}

/** Whether two colors differ by at most `tolerance` in each channel. */
export const near = (a: Rgb, b: Rgb, tolerance: number): boolean =>
  Math.abs(a.r - b.r) <= tolerance &&
  Math.abs(a.g - b.g) <= tolerance &&
  Math.abs(a.b - b.b) <= tolerance;

/** The differences of two images of the same size. */
export interface Difference {
  /** The pixels that differ by more than the tolerance in some channel. */
  readonly pixels: number;
  /** The differing pixels of each column. */
  readonly columns: readonly number[];
}

/**
 * The pixels where `a` and `b` differ by more than `tolerance` in any channel, outside the `mask`
 * rectangles (in the coordinates of the images). Two frames of one build on one machine paint the
 * same pixels, so the default tolerance only absorbs rounding.
 */
export function difference(
  a: Image,
  b: Image,
  tolerance = 24,
  mask: readonly Rect[] = []
): Difference {
  if (a.width !== b.width || a.height !== b.height)
    throw new RangeError('difference: sizes differ');
  const columns = new Array<number>(a.width).fill(0);
  const masked = (x: number, y: number) =>
    mask.some((m) => x >= m.x && x < m.x + m.width && y >= m.y && y < m.y + m.height);
  let pixels = 0;
  for (let y = 0; y < a.height; y += 1)
    for (let x = 0; x < a.width; x += 1) {
      if (mask.length > 0 && masked(x, y)) continue;
      const i = (y * a.width + x) * 4;
      if (
        Math.abs(a.data[i]! - b.data[i]!) > tolerance ||
        Math.abs(a.data[i + 1]! - b.data[i + 1]!) > tolerance ||
        Math.abs(a.data[i + 2]! - b.data[i + 2]!) > tolerance
      ) {
        pixels += 1;
        columns[x]! += 1;
      }
    }
  return { pixels, columns };
}

/** The luminance of a color, 0 to 255. */
export const luminance = (c: Rgb): number => 0.2126 * c.r + 0.7152 * c.g + 0.0722 * c.b;

/** The highest luminance that counts as caret color. */
export const CARET_DARK = 80;

/**
 * The columns of `rect` that hold a caret: a vertical run of dark pixels at least `minRun` tall.
 * A caret spans the whole line box, from above the ascenders to below the descenders, so it is
 * taller than any glyph stem of the synthetic texts. `dark` is the highest luminance that counts
 * as caret color.
 */
export function caretColumns(
  image: Image,
  rect: Rect,
  minRun: number,
  dark = CARET_DARK
): number[] {
  const r = clampRect(image, rect);
  if (!r) return [];
  const out: number[] = [];
  for (let x = r.x; x < r.x + r.width; x += 1) {
    let run = 0;
    let best = 0;
    for (let y = r.y; y < r.y + r.height; y += 1) {
      run = luminance(pixel(image, x, y)) <= dark ? run + 1 : 0;
      best = Math.max(best, run);
    }
    if (best >= minRun) out.push(x);
  }
  return out;
}

/**
 * The first and last columns of `rect` that hold ink: a pixel that differs from `background` by
 * more than `tolerance`. Null when the rectangle holds no ink.
 */
export function inkSpan(
  image: Image,
  rect: Rect,
  background: Rgb,
  tolerance = 48
): { first: number; last: number } | null {
  const r = clampRect(image, rect);
  if (!r) return null;
  let first = -1;
  let last = -1;
  for (let x = r.x; x < r.x + r.width; x += 1)
    for (let y = r.y; y < r.y + r.height; y += 1)
      if (!near(pixel(image, x, y), background, tolerance)) {
        if (first < 0) first = x;
        last = x;
        break;
      }
  return first < 0 ? null : { first, last };
}

/** The pixels of a horizontal run of `color` that starts at `x`, `y`. */
function runRight(image: Image, x: number, y: number, color: Rgb, tolerance: number, end: number) {
  let n = 0;
  while (x + n < end && near(pixel(image, x + n, y), color, tolerance)) n += 1;
  return n;
}

function runDown(image: Image, x: number, y: number, color: Rgb, tolerance: number, end: number) {
  let n = 0;
  while (y + n < end && near(pixel(image, x, y + n), color, tolerance)) n += 1;
  return n;
}

/** The most border boxes that one search returns: a bound for a frame full of lines. */
const MAX_BOXES = 64;

/**
 * The outer boxes of borders of `color` in `search`: each is a top edge at least `minSide` wide
 * that meets a left edge at least `minSide` tall at a top left corner. At most 64 boxes, in
 * reading order.
 */
export function borderBoxes(
  image: Image,
  search: Rect,
  color: Rgb,
  minSide = 10,
  tolerance = 40
): Rect[] {
  const r = clampRect(image, search);
  if (!r) return [];
  const xEnd = r.x + r.width;
  const yEnd = r.y + r.height;
  const out: Rect[] = [];
  for (let y = r.y; y < yEnd && out.length < MAX_BOXES; y += 1)
    for (let x = r.x; x < xEnd && out.length < MAX_BOXES; x += 1) {
      if (!near(pixel(image, x, y), color, tolerance)) continue;
      // Only a top left corner: no border pixel above or to the left.
      if (y > r.y && near(pixel(image, x, y - 1), color, tolerance)) continue;
      if (x > r.x && near(pixel(image, x - 1, y), color, tolerance)) continue;
      const width = runRight(image, x, y, color, tolerance, xEnd);
      const height = runDown(image, x, y, color, tolerance, yEnd);
      if (width >= minSide && height >= minSide) out.push({ x, y, width, height });
      x += Math.max(width, 1) - 1;
    }
  return out;
}

/** The columns of `image` whose every pixel is near `color`: a vertical border line inside a crop. */
export function fullColumns(image: Image, color: Rgb, tolerance = 40): number[] {
  const out: number[] = [];
  for (let x = 0; x < image.width; x += 1) {
    let y = 0;
    while (y < image.height && near(pixel(image, x, y), color, tolerance)) y += 1;
    if (y === image.height) out.push(x);
  }
  return out;
}

/**
 * The rows of `rect` that hold text ink: a pixel of luminance at most `dark`. The default is the
 * caret's, darker than the gridlines, the fills, and the saturated colors of an outline or a
 * selection, so a blank paint and a lone outline hold none.
 */
export function darkRows(image: Image, rect: Rect, dark = CARET_DARK): number {
  const r = clampRect(image, rect);
  if (!r) return 0;
  let rows = 0;
  for (let y = r.y; y < r.y + r.height; y += 1)
    for (let x = r.x; x < r.x + r.width; x += 1)
      if (luminance(pixel(image, x, y)) <= dark) {
        rows += 1;
        break;
      }
  return rows;
}
