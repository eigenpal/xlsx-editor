import { strict as assert } from 'node:assert';
import { crop, difference, type Image } from '../../action-response/pixels';

// A two-digit result uses the leading digit of B3 (3), B2 (4) or C2 (5).
// D3 always shows 21. Its two digits establish the gap and the trailing 1.
// Identify both glyphs on the same grid independently of the current D4 text.
export function numeric(total: Image, single: Image, pair: Image, blank: Image) {
  const marks = (image: Image) => difference(image, blank, 0).columns;
  const digits = marks(pair);
  const left = digits.findIndex(Boolean);
  const split = digits.findIndex((v, i) => i > left && !v) + 1;
  const offset = marks(single).findIndex(Boolean) - left;
  assert(
    left > 0 && split > left + 1 && digits.slice(split).some(Boolean) && offset > 0,
    'unreadable digit controls'
  );
  const band = (im: Image, x: number, width: number) =>
    crop(im, { x, y: 0, width, height: im.height });
  const same = (a: Image, b: Image) => difference(a, b, 0).pixels === 0;
  assert(same(band(total, 0, split), band(single, offset, split)), 'wrong leading digit');
  assert(
    same(band(total, split, total.width - split), band(pair, split, pair.width - split)),
    'wrong units digit'
  );
}
