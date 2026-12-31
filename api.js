import { SUPABASE_URL, SUPABASE_KEY } from './config.js';
export const url = SUPABASE_URL.replace(/\/+$/, ''), key = SUPABASE_KEY, configured = !!(url && key);
let s = JSON.parse(localStorage.getItem('ledger-session') || 'null'), refreshing;
const keep = v => { s = v; v ? localStorage.setItem('ledger-session', JSON.stringify(v)) : localStorage.removeItem('ledger-session'); };
export const signedIn = () => !!s;
export const signOut = () => keep(null);
async function token(grant, body) {
  const r = await fetch(`${url}/auth/v1/token?grant_type=${grant}`, { method: 'POST', headers: { apikey: key, 'content-type': 'application/json' }, body: JSON.stringify(body) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { const e = new Error(grant === 'password' ? '이메일 또는 비밀번호가 맞지 않습니다.' : '다시 로그인해 주세요.'); e.auth = r.status < 500; throw e; }
  keep({ a: j.access_token, r: j.refresh_token, exp: Date.now() + (j.expires_in - 60) * 1000 });
}
export const signIn = (email, password) => token('password', { email, password });
export async function rpc(fn, args = {}) {
  if (Date.now() > s.exp) {
    try { await (refreshing ??= token('refresh_token', { refresh_token: s.r }).finally(() => refreshing = null)); }
    catch (e) { if (e.auth) keep(null); throw e; }
  }
  const r = await fetch(`${url}/rest/v1/rpc/${fn}`, { method: 'POST', headers: { apikey: key, authorization: `Bearer ${s.a}`, 'content-type': 'application/json' }, body: JSON.stringify(args) });
  const t = await r.text(), j = t ? JSON.parse(t) : null;
  if (r.status === 401) { keep(null); throw Object.assign(new Error('다시 로그인해 주세요.'), { auth: true }); }
  if (!r.ok) throw new Error(j?.message || '저장소에 연결하지 못했습니다.');
  return j;
}
