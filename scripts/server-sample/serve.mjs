import { readdir } from 'node:fs/promises';
import { sample } from './dist/handler.mjs';

// Serve only the files that the sample build produced. A request never supplies a file path.
const root = new URL('../../examples/dist/calculate/', import.meta.url);
const index = Bun.file(new URL('index.html', root));
const files = new Map([
  ['/calculate', index],
  ['/calculate/', index],
]);
for (const name of await readdir(new URL('assets/', root))) {
  files.set('/calculate/assets/' + name, Bun.file(new URL('assets/' + name, root)));
}
const hostname = '127.0.0.1';
const port = 5350;
const hosts = new Set([hostname + ':' + port, 'localhost:' + port]);
try {
  const server = Bun.serve({
    hostname,
    port,
    development: false,
    maxRequestBodySize: 1,
    fetch(request) {
      const host = request.headers.get('host');
      const origin = request.headers.get('origin');
      if (!hosts.has(host) || (origin && origin !== 'http://' + host))
        return new Response(null, { status: 403 });
      const { pathname } = new URL(request.url);
      if (pathname === '/api/calculation') return sample(request);
      if (request.method !== 'GET') return new Response(null, { status: 405 });
      if (pathname === '/') return Response.redirect('http://' + host + '/calculate/');
      const file = files.get(pathname);
      return file ? new Response(file) : new Response(null, { status: 404 });
    },
  });
  console.log('Open ' + new URL('/calculate/', server.url).href);
  console.log('Choose 4. The total in D4 should change from 31 to 41.');
} catch (error) {
  if (error?.code !== 'EADDRINUSE') throw error;
  console.error('Port 5350 is in use. Stop the other server, then try again.');
  process.exitCode = 1;
}
