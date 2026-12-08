// senditleaders.com Worker.
// Static pages are served straight from the site files (see "assets" in wrangler.jsonc).
// Only /api/* reaches this code (run_worker_first), so normal page views cost nothing extra.
import { handleContact } from './contact.js';

export default {
  async fetch(request, env) {
    const { pathname } = new URL(request.url);

    if (pathname === '/api/contact') {
      if (request.method === 'POST') return handleContact(request, env);
      return new Response('Method Not Allowed', { status: 405, headers: { Allow: 'POST' } });
    }

    return env.ASSETS.fetch(request);
  },
};
