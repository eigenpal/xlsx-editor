// Preview deployments only.
export default {
  async fetch(request) {
    if (process.env.VERCEL_ENV !== 'preview') return new Response(null, { status: 404 });
    const { sample } = await import('../scripts/server-sample/dist/handler.mjs');
    return sample(request);
  },
};
