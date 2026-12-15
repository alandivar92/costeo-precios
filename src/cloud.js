import { createClient } from '@supabase/supabase-js';

export const sb = createClient(import.meta.env.VITE_SUPABASE_URL, import.meta.env.VITE_SUPABASE_ANON_KEY);

let userId = null, timer = null, pending = null, saving = false, lastSaved = null, label = '', bad = false;

export const setUser = id => { userId = id; };
export const syncLabel = () => label ? `<span class="${bad ? 'bad' : ''}">${label}</span>` : '';
export const isIdle = () => !pending && !timer && !saving;
export const lastSavedAt = () => lastSaved;

function status(text, isBad = false){
  label = text; bad = isBad;
  const el = document.getElementById('sync'); if(el) el.innerHTML = syncLabel();
}

/** Queue a save of the whole app state (debounced). */
export function cloudSave(state){
  if(!userId) return;
  pending = state; status('Saving…');
  clearTimeout(timer); timer = setTimeout(flush, 500);
}

export async function flush(){
  timer = null;
  const data = pending; if(!data || saving) return;
  pending = null; saving = true;
  const { data: row, error } = await sb.from('app_state')
    .upsert({ user_id: userId, data, version: data.version, updated_at: new Date().toISOString() })
    .select('updated_at').single();
  saving = false;
  if(error){
    pending = pending || data; status('Not saved: check internet', true);
    timer = setTimeout(flush, 5000); return;
  }
  lastSaved = row.updated_at; status('Saved to cloud ✓');
  if(pending) flush();
}

/** Returns {data, updated_at} or null when the user has no saved data yet. */
export async function cloudLoad(){
  const { data, error } = await sb.from('app_state').select('data, updated_at').eq('user_id', userId).maybeSingle();
  if(error) throw error;
  if(data){ lastSaved = data.updated_at; status('Saved to cloud ✓'); }
  return data;
}
