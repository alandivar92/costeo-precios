# Costeo & Precios

Product cost & pricing app for an injection-molding plant in Santa Cruz, Bolivia.

- `src/app.js`: costing model and screens (products, parts, recipes, materials, machines, overhead)
- `src/cloud.js`: Supabase save/load (one row per user in `app_state`, history in `app_state_history`)
- `src/main.js`: login and startup
- `supabase/migrations/`: SQL to run in the Supabase SQL editor

## Run
```
cp .env.example .env.local   # paste Supabase URL + anon key
npm install
npm run dev                  # local
npm run deploy               # build + publish to Cloudflare Pages
```

Saved data upgrades itself: `upgrade()` in `src/app.js` runs `update4…updateN` on load. Add a new `updateN` for each data change.
