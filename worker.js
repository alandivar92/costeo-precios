// Cloudflare Worker: serves the app and /api/fx (USD→BOB rate, cached 1 h).
// Source: ExchangeRate-API (open.er-api.com, free, no key; attribution required).
const ER = 'https://open.er-api.com/v6/latest/USD';

export default {
  async fetch(req, env, ctx){
    const url = new URL(req.url);
    if(url.pathname === '/api/fx') return fx(ctx);
    return env.ASSETS.fetch(req);
  }
};

const json = (data, status = 200) => new Response(JSON.stringify(data), {
  status, headers: { 'Content-Type': 'application/json', 'Cache-Control': status === 200 ? 'public, max-age=3600' : 'no-store' }
});
const ok = r => r > 3 && r < 100;

async function fromEr(){
  const resp = await fetch(ER); if(!resp.ok) return null;
  const d = await resp.json(); const rate = d && d.rates && d.rates.BOB;
  if(!ok(rate)) return null;
  const date = d.time_last_update_unix ? new Date(d.time_last_update_unix * 1000).toISOString().slice(0, 10) : null;
  return { rate: Math.round(rate * 100) / 100, date, source: 'ExchangeRate-API', sourceUrl: 'https://www.exchangerate-api.com' };
}

async function fx(ctx){
  const cache = caches.default, key = new Request('https://fx.cache/usd-bob');
  const hit = await cache.match(key); if(hit) return hit;
  let r = null; try{ r = await fromEr(); }catch(e){}
  if(!r) return json({ error: 'No rate source reachable' }, 502);
  const res = json({ ...r, fetchedAt: new Date().toISOString() });
  ctx.waitUntil(cache.put(key, res.clone()));
  return res;
}
