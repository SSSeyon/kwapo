// apowo.app — the app's old address, kept working after the move to kwapo.app.
//
// Browsers keep each site's saved data apart, so people who used the app at
// apowo.app without an account still have their data there. A plain redirect
// would cut them off from it. Instead this worker serves the same app from
// kwapo.app under the old address; the app sees it is on apowo.app and shows
// a "kwapo has moved" bar with a backup button (app.js, _renderModeBar).
//
// Set up (Cloudflare → Workers & Pages → Create → Worker, name it
// `apowo-old-site`, paste this, Deploy), then Settings → Domains & Routes →
// Add → Custom domain: `apowo.app` and `www.apowo.app`. Cloudflare replaces
// the old GitHub DNS records for those names when you add them.
//
// Later, once nobody needs it, replace the body of fetch() with:
//   return Response.redirect('https://kwapo.app' + new URL(request.url).pathname, 301);

const NEW = 'https://kwapo.app';
const OLD = 'https://apowo.app';

export default {
  async fetch(request) {
    const url = new URL(request.url);
    if (url.hostname !== 'apowo.app') return Response.redirect(OLD + url.pathname + url.search, 301);
    if (request.method !== 'GET' && request.method !== 'HEAD') return new Response('Method not allowed', { status: 405 });

    const fwd = new Headers();
    for (const h of ['Accept', 'Accept-Encoding', 'If-None-Match', 'If-Modified-Since']) {
      const v = request.headers.get(h);
      if (v) fwd.set(h, v);
    }
    const path = url.pathname + url.search;
    let res;
    // Right after the move GitHub may not have issued kwapo.app's certificate
    // yet; plain http works until "Enforce HTTPS" is on.
    try { res = await fetch(NEW + path, { method: request.method, headers: fwd, redirect: 'manual' }); }
    catch { res = await fetch('http://kwapo.app' + path, { method: request.method, headers: fwd, redirect: 'manual' }); }

    const headers = new Headers(res.headers);
    const loc = headers.get('Location');
    if (loc && loc.startsWith(NEW)) headers.set('Location', OLD + loc.slice(NEW.length));
    return new Response(res.body, { status: res.status, statusText: res.statusText, headers });
  },
};
