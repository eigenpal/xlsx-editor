import { calculateSample, QUANTITIES, storedSample } from './calculate.ts';

const type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// Match a complete request to a constant. Never send text from the request to the writer.
export async function sample(request: Request): Promise<Response> {
  const { pathname, search } = new URL(request.url);
  if (pathname !== '/api/calculation') return new Response(null, { status: 404 });
  if (request.method !== 'GET')
    return new Response(null, { status: 405, headers: { Allow: 'GET' } });
  if (
    request.body ||
    request.headers.has('transfer-encoding') ||
    (request.headers.get('content-length') ?? '0') !== '0'
  )
    return new Response(null, { status: 400 });
  const quantity = QUANTITIES.find((value) => search === '?quantity=' + value);
  if (search !== '?quantity=stored' && quantity === undefined)
    return new Response(null, { status: 400 });
  try {
    const bytes = quantity === undefined ? storedSample() : await calculateSample(quantity);
    return new Response(new Uint8Array(bytes), {
      headers: {
        'Content-Type': type,
        'Content-Disposition': 'attachment; filename="Items.xlsx"',
        'Cache-Control': 'private, no-store',
        'X-Content-Type-Options': 'nosniff',
      },
    });
  } catch {
    return new Response(null, { status: 500 });
  }
}
