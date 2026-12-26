// @ts-nocheck
// Função "conecta" do Pauvan Conecta no Supabase (v16, 26/12/2026: leitura do peso com plano B e inversão automática dos leitores; v15: leitura pelo Gemini). Roda o Code.gs do Conecta (mesmas regras) sobre o banco.
// O PIN continua sendo conferido no App Pauvan; a planilha PAUVAN CONECTA vira espelho (o Apps Script copia do banco).
import { criarEnv, embrulhar } from './shim.js';

const SB = Deno.env.get('SUPABASE_URL');
const SK = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY');
const PIN_URL = 'https://script.google.com/macros/s/AKfycby5E_gkrNjAOsBgpYbrfJvXaKcHqMbTwH8Jb5ma_U-ThOhAFnVstqabM8bbnbJOB4DA/exec';
const AS_URL = 'https://script.google.com/macros/s/AKfycbzt9FhuIynEsDIbT8eGRFR33OAytFZnF1SWtF4FHTkoM9-bD2OswCBY9RBKUUgcTGznAg/exec';
const CORS = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Headers': '*', 'Access-Control-Allow-Methods': 'GET, POST, OPTIONS' };
let FAB = null, FAB_MD5 = null, FAB_VISTO = 0, SNAP = null, CHAVE = null;

async function rpc(fn, body) {
  const r = await fetch(`${SB}/rest/v1/rpc/${fn}`, { method: 'POST', headers: { apikey: SK, Authorization: `Bearer ${SK}`, 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const t = await r.text();
  if (!r.ok) throw new Error(`${fn} ${r.status}: ${t.slice(0, 300)}`);
  return t ? JSON.parse(t) : null;
}
async function motor() { // o Code.gs fica na tabela conecta.codigo (confere a cada 1 min se mudou)
  if (FAB && Date.now() - FAB_VISTO < 60e3) return FAB;
  const md5 = await rpc('conecta_fonte_md5', {}); FAB_VISTO = Date.now();
  if (!FAB || md5 !== FAB_MD5) {
    const f = await rpc('conecta_fonte', {});
    let fonte = f.fonte; // pode ser o próprio código ou o endereço do Code.gs num commit do GitHub
    if (/^https:\/\/raw\.githubusercontent\.com\/mercadopauvan\/pauvan-conecta\/[0-9a-f]{7,40}\/servidor\/Code\.gs$/.test(fonte.trim())) {
      const r = await fetch(fonte.trim()); if (!r.ok) throw new Error('não consegui baixar o Code.gs (' + r.status + ')'); fonte = await r.text();
    }
    FAB = new Function('env', embrulhar(fonte)); FAB_MD5 = f.md5;
  }
  return FAB;
}
async function chave(nome) { if (nome) return rpc('conecta_chave', { nome }); return CHAVE || (CHAVE = await rpc('conecta_chave', { nome: 'SUPA_CHAVE' })); }
async function carregar() {
  const r = await rpc('conecta_carregar', { ver: SNAP ? SNAP.versao : null });
  if (!r.abas) return SNAP;
  const abas = {};
  for (const nome in r.abas) { const rows = []; for (const [linha, v] of r.abas[nome]) rows[linha - 1] = v; for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = []; abas[nome] = rows; }
  return (SNAP = { versao: r.versao, abas, props: r.props || {} });
}
async function sha(t) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(t)); return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join(''); }
function depois(pr) { try { EdgeRuntime.waitUntil(pr.catch((e) => console.error(e))); } catch (_) { pr.catch(() => {}); } }

// PIN: o Code.gs pergunta ao App Pauvan de quem é (nomeDoPin_). Aqui a pergunta é feita antes, e a resposta certa fica guardada 6 h (sem guardar o PIN).
async function resolverPin(req) {
  const pin = String(req.pin == null ? '' : req.pin).trim();
  if (String(req.token || '').trim() || !/^\d{4}$/.test(pin)) return null;
  const aparelho = String(req.aparelho == null ? '' : req.aparelho).trim().replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60);
  const h = await sha('conecta|' + pin + '|' + aparelho);
  const nome = await rpc('conecta_pin', { h });
  if (nome) return { nome };
  let r;
  try {
    const resp = await fetch(PIN_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify({ acao: 'conectaPin', pin, aparelho }), redirect: 'follow' });
    r = JSON.parse(await resp.text());
  } catch (_) { return { erro: 'Não consegui conferir o PIN no App Pauvan. Tente de novo.' }; }
  if (!r || !r.ok || !r.nome) return { erro: (r && r.erro) || 'PIN incorreto.' };
  await rpc('conecta_pin', { h, nome: String(r.nome), horas: 6 });
  return { nome: String(r.nome) };
}

// roda o Code.gs; se gravou, salva tudo de uma vez (se outro gravou no meio, refaz)
async function executar(fn, pinR) {
  for (let tent = 0; tent < 4; tent++) {
    const s = await carregar();
    const ctx = criarEnv(s, { pinNome: () => { if (!pinR || pinR.erro) throw new Error((pinR && pinR.erro) || 'PIN incorreto.'); return pinR.nome; } });
    const r = fn((await motor())(ctx.env));
    if (!ctx.ops.length && !ctx.temProps()) return r;
    try {
      const v = await rpc('conecta_gravar', { ops: ctx.ops, props: ctx.propsMud, base: s.versao });
      const abas = { ...s.abas }; for (const n in ctx.folhas) abas[n] = ctx.folhas[n].rows;
      const props = { ...s.props }; for (const k in ctx.propsMud) { if (ctx.propsMud[k] == null) delete props[k]; else props[k] = ctx.propsMud[k]; }
      SNAP = { versao: v, abas, props };
      depois(espelhar());
      return r;
    } catch (e) {
      if (/CONFLITO_VERSAO/.test(String(e.message))) { SNAP = null; continue; }
      throw e;
    }
  }
  return { ok: false, erro: 'Muita gente gravando ao mesmo tempo. Tente de novo.' };
}
async function espelhar() { // a planilha PAUVAN CONECTA copia o que mudou
  const k = await chave(); if (!k) return;
  await fetch(AS_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ acao: 'supaEspelhar', chave: k }), redirect: 'follow' });
}

// teste: devolve a tela de quem for pedido (sem PIN), só com a chave de teste
async function teste(req) {
  const t = await chave('SUPA_TESTE');
  if (!t || req.teste !== t) return { ok: false, erro: 'teste não liberado' };
  if (req.lerPath) { const r = await fetch(`${SB}/storage/v1/object/conecta-fotos/${String(req.lerPath)}`, { headers: { apikey: SK, Authorization: `Bearer ${SK}` } }); if (!r.ok) return { ok: false, erro: 'foto ' + r.status }; const u = new Uint8Array(await r.arrayBuffer()); let bs = ''; for (let i = 0; i < u.length; i += 0x8000) bs += String.fromCharCode(...u.subarray(i, i + 0x8000)); const m = req.modelo === 'A' ? MODELO_A : MODELO_B, t0 = Date.now(); let kg = null, erro = ''; try { kg = await lerPeso(btoa(bs), m); } catch (e) { erro = String(e.message || e); } return { ok: true, kg, via: m, ms: Date.now() - t0, erro }; }
  if (req.lerFoto) { const m = req.modelo === 'A' ? MODELO_A : MODELO_B, t0 = Date.now(); let kg = null, erro = ''; try { kg = await lerPeso(String(req.lerFoto), m); } catch (e) { erro = String(e.message || e); } return { ok: true, kg, via: m, ms: Date.now() - t0, erro }; }
  if (req.req) return executar((m) => m.rodar(req.req), req.pinNome ? { nome: req.pinNome } : null);
  return executar((m) => m.estadoDe(req.quem));
}

// fotos (balança da carcaça do frigorífico): ficam no Storage, pasta privada "conecta-fotos"; só quem é do mercado sobe e vê
const FOTO_RE = /^[a-z0-9_-]+\/\d{4}-\d{2}-\d{2}\/[A-Za-z0-9_-]+\.jpg$/;
async function doMercado(req) {
  const pinR = await resolverPin(req);
  if (!pinR || pinR.erro) throw new Error((pinR && pinR.erro) || 'Entre com o PIN.');
  const s = await carregar(), ps = (s.abas.PESSOAS || []).slice(1);
  const k = (v) => String(v || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
  if (!ps.some((r) => r && k(r[0]) === k(pinR.nome) && String(r[3] || '').toUpperCase() === 'SIM')) throw new Error(pinR.nome + ' ainda não tem acesso ao Conecta.');
  return pinR.nome;
}
async function fotoSubir(req) {
  await doMercado(req);
  const forn = String(req.fornecedor || '').toLowerCase().replace(/[^a-z0-9_-]/g, '').slice(0, 30) || 'geral';
  const b64 = String(req.foto || '').replace(/^data:image\/jpeg;base64,/, '');
  if (!b64 || b64.length > 2800000) throw new Error('Foto inválida ou grande demais.');
  const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  if (bin[0] !== 0xff || bin[1] !== 0xd8) throw new Error('A foto precisa ser JPG.');
  const dia = new Date(Date.now() - 4 * 3600e3).toISOString().slice(0, 10), nome = crypto.randomUUID().replace(/-/g, '').slice(0, 20);
  const path = `${forn}/${dia}/${nome}.jpg`;
  const r = await fetch(`${SB}/storage/v1/object/conecta-fotos/${path}`, { method: 'POST', headers: { apikey: SK, Authorization: `Bearer ${SK}`, 'Content-Type': 'image/jpeg' }, body: bin });
  if (!r.ok) throw new Error('Não consegui guardar a foto (' + r.status + ').');
  const out = { ok: true, foto: path };
  if (req.ler) { const x = await lerComLeitor(path, 0, b64).catch(() => null); out.kg = x ? x.kg : null; if (x) out.via = x.via; } // telas antigas (ainda abertas) que mandam ler junto
  return out;
}
// v16 (Celio 26/12/2026): dois leitores. A = gemini-flash-latest, B = gemini-3.5-flash-lite. A ordem fica em conecta.leitor (inv = B é o principal)
// e inverte sozinha quando, nas últimas 5 fotos, só o reserva resolveu (vale nos dois sentidos). Cada leitura fica anotada em conecta.leituras.
const MODELO_A = 'gemini-flash-latest', MODELO_B = 'gemini-3.5-flash-lite';
async function fotoLer(req) {
  await doMercado(req);
  const path = String(req.foto || ''), plano = Number(req.plano) === 1 ? 1 : 0;
  if (!FOTO_RE.test(path)) throw new Error('Foto inválida.');
  const r = await fetch(`${SB}/storage/v1/object/conecta-fotos/${path}`, { headers: { apikey: SK, Authorization: `Bearer ${SK}` } });
  if (!r.ok) throw new Error('Foto não encontrada.');
  const u = new Uint8Array(await r.arrayBuffer()); let bs = ''; for (let i = 0; i < u.length; i += 0x8000) bs += String.fromCharCode(...u.subarray(i, i + 0x8000));
  const x = await lerComLeitor(path, plano, btoa(bs));
  return { ok: true, kg: x.kg, via: x.via, plano };
}
async function lerComLeitor(path, plano, b64) {
  const o = await rpc('conecta_leitor_ordem', {}).catch(() => ({ inv: true }));
  const modelo = (plano === 1) !== !!(o && o.inv) ? MODELO_B : MODELO_A;
  const t0 = Date.now(); let kg = null, erro = '';
  try { kg = await lerPeso(b64, modelo); if (!(kg > 0)) erro = 'não leu o número'; } catch (e) { erro = String((e && e.message) || e).slice(0, 200); }
  const ms = Date.now() - t0;
  await rpc('conecta_leitor_registrar', { p_foto: path, p_plano: plano, p_modelo: modelo, p_ok: kg > 0, p_ms: ms, p_kg: kg > 0 ? kg : null, p_erro: erro || null }).catch((e) => console.error(e));
  return { kg: kg > 0 ? kg : null, via: modelo, ms };
}
// lê o peso do visor da balança pela foto com UM modelo; devolve número em kg ou null.
// Repete uma vez só se a recusa (429/500/503) vier rápida (< 12 s); resposta demorada não é repetida. Corta em 70 s.
async function lerPeso(b64, modelo) {
  const k = await chave('SUPA_GEMINI'); if (!k) throw new Error('sem chave do Gemini');
  const m = modelo || MODELO_B;
  const corpo = { contents: [{ parts: [{ text: 'Foto do visor de uma balança. Leia o número de peso mostrado no visor (em kg, com as casas decimais que aparecem). Se não der para ler com certeza, use null. Responda só JSON: {"kg": numero ou null}' }, { inline_data: { mime_type: 'image/jpeg', data: b64 } }] }], generationConfig: { responseMimeType: 'application/json', temperature: 0 } };
  for (let tent = 0; tent < 2; tent++) {
    const t0 = Date.now(), ac = new AbortController(), tm = setTimeout(() => ac.abort(), 70000);
    let r;
    try { r = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${m}:generateContent`, { method: 'POST', headers: { 'x-goog-api-key': k, 'Content-Type': 'application/json' }, body: JSON.stringify(corpo), signal: ac.signal }); }
    catch (e) { clearTimeout(tm); throw new Error(ac.signal.aborted ? 'passou de 70 s' : 'sem conexão com o Gemini'); }
    clearTimeout(tm);
    if (!r.ok) {
      if (tent === 0 && [429, 500, 503].includes(r.status) && Date.now() - t0 < 12000) { await new Promise((ok) => setTimeout(ok, 1500)); continue; }
      throw new Error('Gemini ' + r.status);
    }
    const j = await r.json().catch(() => ({}));
    const t = (j && j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts && j.candidates[0].content.parts[0] && j.candidates[0].content.parts[0].text) || '';
    try { const kg = Number(JSON.parse(t).kg); return kg > 0 && kg < 1000 ? Math.round(kg * 1000) / 1000 : null; } catch (_e) { return null; }
  }
  return null;
}
async function leitorAviso(req) {
  const nome = await doMercado(req);
  if (String(nome).toLowerCase() !== 'celio') return { ok: true };
  if (req.visto) { await rpc('conecta_leitor_visto', {}); return { ok: true }; }
  const o = await rpc('conecta_leitor_ordem', {});
  return { ok: true, aviso: (o && o.aviso) || '' };
}
async function fotoVer(req) {
  await doMercado(req);
  const path = String(req.foto || '');
  if (!FOTO_RE.test(path)) throw new Error('Foto inválida.');
  const r = await fetch(`${SB}/storage/v1/object/sign/conecta-fotos/${path}`, { method: 'POST', headers: { apikey: SK, Authorization: `Bearer ${SK}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ expiresIn: 3600 }) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || !j.signedURL) throw new Error('Foto não encontrada.');
  return { ok: true, url: `${SB}/storage/v1${j.signedURL}` };
}

async function tratar(req) {
  if (req.acao === 'supaTeste') return teste(req);
  if (req.acao === 'foto_subir' || req.acao === 'foto_ver' || req.acao === 'foto_ler' || req.acao === 'leitor_aviso') { try { return await (req.acao === 'foto_subir' ? fotoSubir(req) : req.acao === 'foto_ler' ? fotoLer(req) : req.acao === 'leitor_aviso' ? leitorAviso(req) : fotoVer(req)); } catch (e) { return { ok: false, erro: String((e && e.message) || e) }; } }
  if (/^supa/.test(String(req.acao || ''))) return { ok: false, erro: 'ação interna' };
  const pinR = await resolverPin(req);
  return executar((m) => m.rodar(req), pinR);
}

Deno.serve(async (req) => {
  if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS });
  let p = {};
  try {
    if (req.method === 'POST') { const t = await req.text(); p = t ? JSON.parse(t) : {}; }
    else return new Response(JSON.stringify({ ok: true, app: 'PAUVAN CONECTA' }), { headers: { ...CORS, 'Content-Type': 'application/json; charset=utf-8' } });
  } catch (_) { p = {}; }
  let r;
  try { r = await tratar(p); } catch (e) { console.error(e); r = { ok: false, erro: 'conecta: ' + String((e && e.message) || e) }; }
  return new Response(JSON.stringify(r), { headers: { ...CORS, 'Content-Type': 'application/json; charset=utf-8' } });
});
