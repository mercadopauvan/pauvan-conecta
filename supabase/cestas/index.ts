// @ts-nocheck
// Função "cestas" (Cestas Natalinas, módulo da gestão do Mercado Pauvan) — 02/12/2026.
// Independente do Conecta: tabelas no esquema "cestas". O PIN é o mesmo do App Pauvan (conferido lá, pela ação conectaPin).
const SB = Deno.env.get('SUPABASE_URL');
const SK = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY');
const PIN_URL = 'https://script.google.com/macros/s/AKfycby5E_gkrNjAOsBgpYbrfJvXaKcHqMbTwH8Jb5ma_U-ThOhAFnVstqabM8bbnbJOB4DA/exec';
const CORS = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': '*', 'Access-Control-Allow-Methods': 'POST, OPTIONS' };
const FALHAS = new Map();

async function rpc(fn, body) {
  const r = await fetch(`${SB}/rest/v1/rpc/${fn}`, { method: 'POST', headers: { apikey: SK, Authorization: `Bearer ${SK}`, 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const t = await r.text();
  if (!r.ok) { let m = t; try { m = JSON.parse(t).message || t; } catch (_) {} throw new Error(m); }
  return t ? JSON.parse(t) : null;
}
async function sha(t) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(t)); return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join(''); }
const chave = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();

async function nomeDoPin(pin, aparelho) {
  const h = await sha('conecta|' + pin + '|' + aparelho); // mesma conta do Conecta: aproveita o PIN já conferido
  const n = await rpc('conecta_pin', { h });
  if (n) return n;
  let r;
  try {
    const resp = await fetch(PIN_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ acao: 'conectaPin', pin, aparelho }), redirect: 'follow' });
    r = JSON.parse(await resp.text());
  } catch (_) { throw new Error('Não consegui conferir o PIN no App Pauvan. Tente de novo.'); }
  if (!r || !r.ok || !r.nome) throw new Error((r && r.erro) || 'PIN incorreto.');
  await rpc('conecta_pin', { h, nome: String(r.nome), horas: 6 });
  return String(r.nome);
}
async function entrar(p) {
  const f = FALHAS.get('x') || { n: 0, ate: 0 };
  if (f.ate > Date.now() && f.n > 20) return { ok: false, erro: 'Muitas tentativas. Aguarde 10 minutos.' };
  const pin = String(p.pin || '').trim(), aparelho = String(p.aparelho || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60);
  if (!/^\d{4}$/.test(pin)) return { ok: false, erro: 'Digite o PIN de 4 números.' };
  let nome;
  try { nome = await nomeDoPin(pin, aparelho); } catch (e) { FALHAS.set('x', { n: (f.ate > Date.now() ? f.n : 0) + 1, ate: Date.now() + 600e3 }); return { ok: false, erro: e.message }; }
  const gestao = String((await rpc('cestas_gestao', {})) || '').split(',').map((s) => s.trim()).filter(Boolean);
  const g = gestao.find((x) => chave(x) === chave(nome));
  if (!g) return { ok: false, erro: nome + ', este módulo é só da gestão.' };
  const token = crypto.randomUUID() + crypto.randomUUID();
  await rpc('cestas_sessao', { h: await sha(token), nome: g, dias: 30 });
  return { ok: true, nome: g, token };
}
async function quem(p) {
  const t = String(p.token || ''); if (t.length < 40) return null;
  return rpc('cestas_sessao', { h: await sha(t) });
}
async function tratar(p) {
  const a = String(p.acao || '');
  if (a === 'entrar') return entrar(p);
  const nome = await quem(p);
  if (!nome) return { ok: false, erro: 'Entre de novo com o seu PIN.', sair: true };
  if (a === 'inicio') return { ok: true, nome, ...(await rpc('cestas_inicio', {})) };
  if (a === 'produto') {
    const c = String(p.codigo || '').replace(/\D/g, '').replace(/^0+(?=\d{8,})/, '');
    if (!c) return { ok: false, erro: 'Bipe ou digite o código.' };
    let r = await rpc('cestas_produto', { codigo: c });
    if (!r && c.length === 13 && c.startsWith('0')) r = await rpc('cestas_produto', { codigo: c.slice(1) });
    return r ? { ok: true, k: r.sku, desc: r.desc, preco: Number(r.preco) } : { ok: false, erro: 'Código ' + c + ' não encontrado entre os produtos ativos.' };
  }
  if (a === 'salvar') {
    const c = p.cesta || {};
    const itens = (c.itens || []).map((i) => ({ k: String(i.k), qtd: Math.floor(Number(i.qtd)) }));
    try {
      const r = await rpc('cestas_salvar', { id: c.id || null, nome: String(c.nome || ''), itens, quem: nome });
      return { ok: true, id: r.id, total: Number(r.total) };
    } catch (e) { return { ok: false, erro: e.message }; }
  }
  return { ok: false, erro: 'Ação desconhecida.' };
}
Deno.serve(async (req) => {
  if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS });
  let p = {};
  try { const t = await req.text(); p = t ? JSON.parse(t) : {}; } catch (_) {}
  let r;
  try { r = await tratar(p); } catch (e) { console.error(e); r = { ok: false, erro: 'cestas: ' + String((e && e.message) || e) }; }
  return new Response(JSON.stringify(r), { headers: { ...CORS, 'Content-Type': 'application/json; charset=utf-8' } });
});
