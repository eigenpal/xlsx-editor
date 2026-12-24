import { expect, test } from 'bun:test';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';
import { sample } from './handler.ts';

const route = 'http://localhost/api/calculation';

test('the sample serves stored and calculated workbooks with no request data in the file name', async () => {
  for (const [quantity, total] of [
    ['stored', '31'],
    ['4', '41'],
    ['0', '21'],
    ['10', '71'],
  ]) {
    const response = await sample(new Request(route + '?quantity=' + quantity));
    expect(response.status).toBe(200);
    expect(response.headers.get('cache-control')).toContain('no-store');
    expect(response.headers.get('content-type')).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    expect(response.headers.get('content-disposition')).toBe('attachment; filename="Items.xlsx"');
    const zip = readZip(new Uint8Array(await response.arrayBuffer()));
    if (!zip.ok) throw new Error('The response is not a workbook.');
    const xml = new TextDecoder().decode(zip.entries.get('/xl/worksheets/sheet1.xml'));
    expect(xml).toContain('<c r="D4"><f>SUM(D2:D3)</f><v>' + total + '</v></c>');
  }
});

test('the server accepts one complete choice only', async () => {
  for (const query of [
    '',
    'quantity=',
    'quantity=-0',
    'quantity=04',
    'quantity=5',
    'quantity=4.0',
    'quantity=1e1',
    'quantity=4&quantity=0',
    'quantity=stored&file=item',
    'quantity=4&formula=B2',
    'quantity=%3D2%2B2',
    'quantity=' + '0'.repeat(1000),
  ]) {
    const response = await sample(new Request(route + '?' + query));
    expect(response.status).toBe(400);
    expect(await response.text()).toBe('');
  }
  const path = route + '?quantity=4';
  const upload = await sample(new Request(path, { method: 'POST', body: '4' }));
  expect(upload.status).toBe(405);
  expect(upload.headers.get('Allow')).toBe('GET');
  expect((await sample(new Request(route + '/extra?quantity=4'))).status).toBe(404);
  const body = new Request(path, { headers: { 'Content-Length': '1000' } });
  expect((await sample(body)).status).toBe(400);
});
