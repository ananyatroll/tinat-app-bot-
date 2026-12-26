// Tinat Bot API relay - Cloudflare Workers free tier (100k requests/day,
// no credit card). Forwards Bot API calls to api.telegram.org when the
// bot host's outbound allowlist blocks Telegram directly (PythonAnywhere
// free proxy 403). *.workers.dev IS on the PythonAnywhere free allowlist.
//
// Deploy: dash.cloudflare.com -> Workers & Pages -> Create -> Worker ->
// paste this file -> Deploy. Then Settings -> Variables and Secrets ->
// add RELAY_SECRET (a long random string you invent). In the bot .env:
//   TELEGRAM_API_BASE=https://<worker>.<account>.workers.dev
//   TELEGRAM_RELAY_SECRET=<same secret>
// Without the secret header every request is refused, so this is not an
// open proxy. Only /bot<token>/<method> paths are forwarded, only to
// api.telegram.org.

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (!env.RELAY_SECRET ||
        request.headers.get('X-Relay-Secret') !== env.RELAY_SECRET) {
      return new Response('forbidden', { status: 403 });
    }
    if (!/^\/bot[^/]+\/[A-Za-z]+$/.test(url.pathname)) {
      return new Response('not found', { status: 404 });
    }
    const target = 'https://api.telegram.org' + url.pathname + url.search;
    const headers = new Headers(request.headers);
    headers.delete('X-Relay-Secret');
    headers.delete('host');
    return fetch(target, {
      method: request.method,
      headers,
      body: request.method === 'GET' || request.method === 'HEAD'
        ? undefined
        : await request.arrayBuffer(),
    });
  },
};
