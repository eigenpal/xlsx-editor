// The expected results are written out here. The real writer, evaluator and save make the actual
// ones. The checks read the stored parts of each saved package and calculate nothing again.
import { expect, test } from 'bun:test';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import { openWriter } from '../../packages/server/src/workbook-writer/writer';
import { calculateSample, storedSample } from './calculate.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const BOOK = '/xl/workbook.xml';

function parts(bytes: Uint8Array): Map<string, string> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  return new Map([...zip.entries].map(([name, data]) => [name, new TextDecoder().decode(data)]));
}

/** Each x:c with a number (CT_Cell, ECMA-376 Part 1, 18.3.1.4): its formula, if any, and value. */
function numbers(bytes: Uint8Array): Record<string, string> {
  const cells = parts(bytes)
    .get(SHEET)!
    .matchAll(/<c r="([A-Z]+\d+)">(?:<f>([^<]*)<\/f>)?<v>([^<]*)<\/v><\/c>/g);
  return Object.fromEntries(
    [...cells].map(([, ref, f, v]) => [String(ref), f ? `=${f} ${v}` : String(v)])
  );
}

const items = (quantity: number, line: number, total: number) => ({
  B2: String(quantity),
  C2: '5',
  D2: `=B2*C2 ${line}`,
  B3: '3',
  C3: '7',
  D3: '=B3*C3 21',
  D4: `=SUM(D2:D3) ${total}`,
});

test.each([
  [0, 0, 21],
  [1, 5, 26],
  [2, 10, 31],
  [3, 15, 36],
  [4, 20, 41],
  [6, 30, 51],
  [10, 50, 71],
])('quantity %d saves the line total %d and the total %d', async (quantity, line, total) => {
  const saved = await calculateSample(quantity);
  expect(numbers(saved)).toEqual(items(quantity, line, total));
  const before = parts(storedSample());
  const after = parts(saved);
  expect([...after.keys()].sort()).toEqual([...before.keys()].sort());
  // Results are current: manual mode stays, and no flag asks for another calculation.
  expect(after.get(BOOK)).toContain('calcMode="manual"');
  expect(after.get(BOOK)).not.toMatch(/fullCalcOnLoad="(?:1|true)"|calcCompleted="(?:0|false)"/);
  const reopened = openWriter(saved, 1);
  expect(reopened.ok).toBe(true);
  if (reopened.ok) reopened.writer.dispose();
});

test('the stored workbook holds the committed cells and its total of 31', async () => {
  const committed = await Bun.file(
    new URL('../../fixtures/items/items-manual.xlsx', import.meta.url)
  ).bytes();
  const sample = parts(storedSample());
  const sheet = sample.get(SHEET)!;
  expect(sheet).toContain('showGridLines="1" showRowColHeaders="1"');
  // Only the view and print flags differ from the manual workbook.
  sample.set(
    SHEET,
    sheet
      .replace('showGridLines="1" showRowColHeaders="1"', 'showGridLines="0" showRowColHeaders="0"')
      .replace('gridLines="1" headings="1"', 'gridLines="0" headings="0"')
  );
  expect(sample).toEqual(parts(committed));
  expect(numbers(storedSample())).toEqual(items(2, 10, 31));
});

test('only the seven numbers are accepted, and nothing is converted', async () => {
  let conversions = 0;
  const convertible = {
    [Symbol.toPrimitive]() {
      conversions += 1;
      return 4;
    },
  };
  const refused: unknown[] = [
    ...[-1, -0, 5, 7, 8, 9, 11, 2.5, 4 + Number.EPSILON * 4, 1e9, NaN, Infinity],
    ...['4', '', '=1+1', 4n, true, null, undefined, [4], {}, convertible, Object(4)],
    storedSample(),
  ];
  for (const value of refused)
    await expect(calculateSample(value as number)).rejects.toThrow(RangeError);
  expect(conversions).toBe(0);
});

test('calls share no state', async () => {
  const [ten, zero, again] = await Promise.all([10, 0, 10].map(calculateSample));
  expect(again).toEqual(ten!);
  expect(numbers(zero!)).toEqual(items(0, 0, 21));
  ten!.fill(0);
  storedSample().fill(0);
  expect(await calculateSample(10)).toEqual(again!);
  expect(numbers(storedSample())).toEqual(items(2, 10, 31));
});
