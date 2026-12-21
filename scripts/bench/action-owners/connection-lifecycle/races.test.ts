import { expect, test } from 'bun:test';
import { hubRetry, hubRetryExpected, viewRetry, viewRetryExpected } from './server.ts';

test('a late callback cannot advance a replacement delivery or retain its timer', async () => {
  expect(await hubRetry(false)).toEqual(hubRetryExpected);
  expect(await hubRetry(true)).toEqual(hubRetryExpected);
});

test('a view retry remains the only owner of the recycled timer handle', async () => {
  expect(await viewRetry(false)).toEqual(viewRetryExpected);
  expect(await viewRetry(true)).toEqual(viewRetryExpected);
});
