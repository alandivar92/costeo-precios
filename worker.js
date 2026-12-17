// Cloudflare Worker: serves the app and /api/fx (USD→BOB rate, cached 1 h).
// 1st choice: official rate on bcb.gob.bo (often blocks cloud servers).
// Fallback: ExchangeRate-API (open.er-api.com, free, no key; attribution required).
const BCB = 'https://www.bcb.gob.bo/';
const ER = 'https://open.er-api.com/v6/latest/USD';
const UA = 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131 Safari/537.36';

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

async function fromBcb(){
  const resp = await fetch(BCB, { headers: { 'User-Agent': UA, 'Accept': 'text/html', 'Accept-Language': 'es-BO,es;q=0.9' } });
  if(!resp.ok) return null;
  const html = await resp.text();
  const i = html.indexOf('is-tc-oficial'); if(i < 0) return null;
  const card = html.slice(i, i + 5000);
  const num = card.match(/bcb-tco-num"[^>]*>\s*([\d.,]+)\s*</);
  const date = card.match(/datetime="(\d{4}-\d{2}-\d{2})"/);
  const rate = num ? parseFloat(num[1].replace(/\./g, '').replace(',', '.')) : NaN;
  return ok(rate) ? { rate, date: date ? date[1] : null, source: 'Banco Central de Bolivia (official)', sourceUrl: BCB } : null;
}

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
  let r = null;
  for(const get of [fromBcb, fromEr]){ try{ r = await get(); }catch(e){} if(r) break; }
  if(!r) return json({ error: 'No rate source reachable' }, 502);
  const res = json({ ...r, fetchedAt: new Date().toISOString() });
  ctx.waitUntil(cache.put(key, res.clone()));
  return res;
}
