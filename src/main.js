import './style.css';
import { sb, setUser, cloudLoad, cloudSave, flush, isIdle, lastSavedAt } from './cloud.js';
import { setState, state, render, localData, toast, applyOfficialFx } from './app.js';

const login = document.getElementById('login');
const form = login.querySelector('form');
const msg = login.querySelector('.err');
let started = false;

async function start(session){
  if(started) return; started = true;
  setUser(session.user.id); login.hidden = true;
  try{
    const row = await cloudLoad();
    if(row) setState(row.data);
    else { setState(localData()); cloudSave(state); toast('Your data is now saved in the cloud'); }
  }catch(e){
    setState(localData()); toast('Could not reach the cloud: showing data saved on this device');
  }
  render();
  refreshFx();
}

async function refreshFx(){
  try{ const r = await fetch('/api/fx'); if(!r.ok) return; const d = await r.json(); applyOfficialFx(d.rate, d.date, d.source, d.sourceUrl); }catch(e){}
}

// Another device saved newer data: reload it when you come back to this tab.
window.addEventListener('focus', async () => {
  if(!started || !isIdle()) return;
  const before = lastSavedAt();
  try{ const row = await cloudLoad(); if(row && before && row.updated_at > before){ setState(row.data); render(); toast('Updated with changes from another device'); } }catch(e){}
});
window.addEventListener('beforeunload', e => { if(started && !isIdle()){ flush(); e.preventDefault(); } });
window.addEventListener('app-logout', async () => {
  if(!confirm('Sign out?')) return;
  await flush(); await sb.auth.signOut(); localStorage.clear(); location.reload();
});

form.addEventListener('submit', async e => {
  e.preventDefault(); msg.textContent = '';
  const email = form.email.value.trim(), password = form.password.value;
  const signup = e.submitter && e.submitter.value === 'signup';
  const { data, error } = signup ? await sb.auth.signUp({ email, password }) : await sb.auth.signInWithPassword({ email, password });
  if(error){ msg.textContent = error.message; return; }
  if(signup && !data.session){ msg.textContent = 'Account created. Confirm it from the email we sent you, then sign in.'; return; }
  start(data.session);
});

// Local preview only (npm run dev, then open /?demo): sample data, no login, nothing saved to the cloud.
if(import.meta.env.DEV && location.search.includes('demo')){ started = true; window.__demo = true; setState(null); render(); }
else {
  const { data: { session } } = await sb.auth.getSession();
  if(session) start(session); else login.hidden = false;
}
