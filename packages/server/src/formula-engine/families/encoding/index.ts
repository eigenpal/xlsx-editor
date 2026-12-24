/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6. These extension calls
// are local transformations. See writer-encoding.test.ts for saved results.
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, MANY, type FunctionEntry, type FunctionContext } from '../../functions/table';
import { firstStop, MAX_TEXT, single } from '../extra-text/args';
import { notCalculated, textOf } from '../text/args';
import { selectXml } from './select';

const hex = '0123456789ABCDEF';

// One UTF-8 byte becomes one unreserved character or three ASCII
// characters. Measure the exact encoded length before writing the output.
// Encoding a string does not resolve, parse or follow a link.
function encode(text: string, counter: RunCounter): StackValue {
  counter.step(text.length);
  if (text.length > MAX_TEXT) return notCalculated('ENCODEURL');
  const bytes = new TextEncoder().encode(text);
  const plain = (b: number) =>
    (b >= 65 && b <= 90) ||
    (b >= 97 && b <= 122) ||
    (b >= 48 && b <= 57) ||
    b === 45 ||
    b === 46 ||
    b === 95 ||
    b === 126;
  counter.step(bytes.length);
  let size = 0;
  for (const b of bytes) size += plain(b) ? 1 : 3;
  if (size > MAX_TEXT) return notCalculated('ENCODEURL');
  counter.step(size);
  let out = '';
  for (const b of bytes)
    out += plain(b) ? String.fromCharCode(b) : '%' + hex[b >> 4]! + hex[b & 15]!;
  return { kind: 'string', text: out };
}

// Use the width conversion of JIS (18.17.7.187). Normalize only the
// half-width katakana segment. Other compatibility characters, full-width
// spaces, combining accents and supplementary characters keep their text.
function wide(text: string, counter: RunCounter): StackValue {
  if (text.length > MAX_TEXT) return notCalculated('DBCS');
  counter.step(3 * text.length);
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0x21 && code <= 0x7e) out += String.fromCharCode(code + 0xfee0);
    else if (code >= 0xff61 && code <= 0xff9d) {
      const mark = text.charCodeAt(i + 1);
      const n = mark === 0xff9e || mark === 0xff9f ? 2 : 1;
      out += text.slice(i, i + n).normalize('NFKC');
      i += n - 1;
    } else if (code === 0xff9e || code === 0xff9f) out += code === 0xff9e ? '\u309b' : '\u309c';
    else out += text[i]!;
  }
  return { kind: 'string', text: out };
}

function entry(
  name: string,
  size: number,
  transform: (text: string[], context: FunctionContext) => StackValue
): FunctionEntry {
  return eager(size, size, MANY, (args, context) => {
    const values = args.map((a) => single(a, context, name));
    const stop = firstStop(values);
    if (stop) return stop;
    const text: string[] = [];
    for (const value of values) {
      const v = textOf(value, context.counter);
      if (typeof v !== 'string') return v;
      text.push(v);
    }
    return transform(text, context);
  });
}

export const encodingEntries: readonly (readonly [string, FunctionEntry])[] = [
  ['DBCS', entry('DBCS', 1, (values, ctx) => wide(values[0]!, ctx.counter))],
  ['ENCODEURL', entry('ENCODEURL', 1, (values, ctx) => encode(values[0]!, ctx.counter))],
  ['FILTERXML', entry('FILTERXML', 2, (values, ctx) => selectXml(values[0]!, values[1]!, ctx))],
];
