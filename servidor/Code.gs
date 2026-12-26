/**
 * PAUVAN CONECTA - servidor (Google Apps Script)
 * Planilha: PAUVAN CONECTA (pasta ARQUIVOS CLAUDE)
 * Implantar como App da Web: executar como "Eu", acesso "Qualquer pessoa".
 * O aplicativo (GitHub Pages) conversa com este endereço por POST (texto JSON).
 */
var SS_ID = '1Gps3J5uFACgOT-icPzTE6zJqSdI607lrquiCvKrKSJo';
var TZ = 'America/Cuiaba';
var DIAS_HISTORICO = 75;
/* Consulta de PIN do App Pauvan: o mesmo PIN vale nos dois aplicativos. */
var PIN_URL = 'https://script.google.com/macros/s/AKfycby5E_gkrNjAOsBgpYbrfJvXaKcHqMbTwH8Jb5ma_U-ThOhAFnVstqabM8bbnbJOB4DA/exec';

function doGet() {
  return saida_({ ok: true, app: 'PAUVAN CONECTA' });
}

function doPost(e) {
  var r;
  SS_ = null; ABAS_ = {}; LIDO_ = {}; CAB_ = {};
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.acao === 'supaEspelhar') r = supaEspelharWeb_(req);
    else if (supaAtivo_()) r = { ok: false, erro: 'O Pauvan Conecta foi atualizado. Feche e abra o aplicativo de novo.' };
    else r = rotear_(req);
  } catch (err) {
    r = { ok: false, erro: String((err && err.message) || err) };
  }
  return saida_(r);
}

function saida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- planilha ----------
 * Regras de velocidade (valem para todo código novo ou alterado):
 * 1) a planilha é aberta uma vez só e cada aba é lida uma vez só por chamada, em bloco (getValues);
 * 2) abas que mudam pouco (fornecedores, produtos, pessoas) ficam em cache por CACHE_SEG segundos;
 * 3) ao celular vai só o que a tela mostra (ver estado_).
 */
var CACHE_ABAS = { FORNECEDORES: true, PRODUTOS: true, PESSOAS: true };
var CACHE_SEG = 600;
var SS_ = null, ABAS_ = {}, LIDO_ = {}, CAB_ = {};
function ss_() {
  if (!SS_) SS_ = SpreadsheetApp.openById(SS_ID);
  return SS_;
}
function aba_(nome) {
  if (!ABAS_[nome]) {
    var s = ss_().getSheetByName(nome);
    if (!s) throw new Error('Aba ' + nome + ' não encontrada');
    ABAS_[nome] = s;
  }
  return ABAS_[nome];
}
/* Depois de gravar numa aba, a próxima leitura da mesma chamada busca de novo. */
function sujo_(nome) { delete LIDO_[nome]; }
function txt_(v) {
  if (v instanceof Date) {
    var comHora = v.getHours() || v.getMinutes();
    return Utilities.formatDate(v, TZ, comHora ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  return String(v === null || v === undefined ? '' : v).trim();
}
function num_(v) {
  if (typeof v === 'number') return v;
  var s = String(v === null || v === undefined ? '' : v);
  if (s.indexOf(',') > -1) s = s.replace(/\./g, '').replace(',', '.');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}
function ler_(nome) {
  if (LIDO_[nome]) return LIDO_[nome];
  var cache = CACHE_ABAS[nome] ? CacheService.getScriptCache() : null, chave = 'aba_v4_' + nome;
  if (cache) {
    var j = cache.get(chave);
    if (j) return (LIDO_[nome] = JSON.parse(j));
  }
  var v = aba_(nome).getDataRange().getValues(), cab = v[0] || [], out = [];
  CAB_[nome] = cab.map(txt_);
  for (var i = 1; i < v.length; i++) {
    if (txt_(v[i][0]) === '') continue;
    var o = { _lin: i + 1 };
    for (var c = 0; c < cab.length; c++) o[txt_(cab[c])] = v[i][c];
    out.push(o);
  }
  LIDO_[nome] = out;
  if (cache) { try { cache.put(chave, JSON.stringify(out), CACHE_SEG); } catch (e) {} }
  return out;
}
function cab_(nome) {
  if (!CAB_[nome]) {
    var s = aba_(nome);
    CAB_[nome] = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(txt_);
  }
  return CAB_[nome];
}
function incluir_(nome, objs) {
  if (!objs.length) return;
  var s = aba_(nome), cab = cab_(nome);
  var linhas = objs.map(function (o) { return cab.map(function (k) { return o[k] === undefined ? '' : o[k]; }); });
  s.getRange(s.getLastRow() + 1, 1, linhas.length, cab.length).setValues(linhas);
  sujo_(nome);
}
function gravar_(nome, lin, campos) {
  var s = aba_(nome), cab = cab_(nome);
  Object.keys(campos).forEach(function (k) {
    var c = cab.indexOf(k);
    if (c > -1) s.getRange(lin, c + 1).setValue(campos[k]);
  });
  sujo_(nome);
}
function agora_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function hoje_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function sim_(v) { return txt_(v).toUpperCase() === 'SIM'; }

/* ---------- acesso ---------- */
function falhou_() {
  var c = CacheService.getScriptCache(), n = Number(c.get('falhas') || 0) + 1;
  c.put('falhas', String(n), 600);
}
function entrar_(req) {
  var c = CacheService.getScriptCache();
  if (Number(c.get('falhas') || 0) > 30) throw new Error('Muitas tentativas. Aguarde 10 minutos.');
  var pin = txt_(req.pin), token = txt_(req.token);
  if (token) {
    var fs = ler_('FORNECEDORES').filter(function (f) { return sim_(f.ativo) && txt_(f.token) === token; });
    if (!fs.length) { falhou_(); throw new Error('Link inválido.'); }
    var f = fs[0], fpin = txt_(f.pin);
    if (fpin && fpin !== pin) {
      if (pin) falhou_();
      return { precisaPin: true, nome: txt_(f.nome), erro: pin ? 'PIN incorreto.' : '' };
    }
    return { tipo: 'fornecedor', nome: txt_(f.nome), fornecedor: txt_(f.id) };
  }
  if (!/^\d{4}$/.test(pin)) throw new Error('Digite o PIN de 4 números.');
  var nome = nomeDoPin_(pin, txt_(req.aparelho).replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60));
  var ps = ler_('PESSOAS').filter(function (p) { return sim_(p.ativo) && chave_(p.nome) === chave_(nome); });
  if (!ps.length) throw new Error(nome + ' ainda não tem acesso ao Conecta.');
  return { tipo: 'mercado', nome: txt_(ps[0].nome), perfil: txt_(ps[0].perfil) };
}
function chave_(v) {
  return txt_(v).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}
/* Pergunta ao App Pauvan de quem é o PIN. Guarda a resposta certa por 6 horas (sem guardar o PIN). */
function nomeDoPin_(pin, aparelho) {
  var c = CacheService.getScriptCache();
  var k = 'pin_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'conecta|' + pin + '|' + aparelho));
  var nome = c.get(k);
  if (nome) return nome;
  var r;
  try {
    var resp = UrlFetchApp.fetch(PIN_URL, { method: 'post', contentType: 'text/plain', payload: JSON.stringify({ acao: 'conectaPin', pin: pin, aparelho: aparelho }), muteHttpExceptions: true });
    r = JSON.parse(resp.getContentText());
  } catch (e) {
    throw new Error('Não consegui conferir o PIN no App Pauvan. Tente de novo.');
  }
  if (!r || !r.ok || !r.nome) throw new Error((r && r.erro) || 'PIN incorreto.');
  c.put(k, String(r.nome), 21600);
  return String(r.nome);
}

/* ---------- dados ---------- */
function estado_(quem) {
  var corte = Utilities.formatDate(new Date(Date.now() - DIAS_HISTORICO * 86400000), TZ, 'yyyy-MM-dd');
  var meu = quem.tipo === 'fornecedor' ? quem.fornecedor : null;
  var forn = ler_('FORNECEDORES').filter(function (f) { return sim_(f.ativo) && (!meu || txt_(f.id) === meu) && podeVer_(f, quem); }).map(function (f) {
    var tp = txt_(f.tipo).toUpperCase();
    var o = { id: txt_(f.id), nome: txt_(f.nome), grupo: txt_(f.grupo), tem_pedido: sim_(f.tem_pedido), taxa: num_(f.taxa_coleta), fechamento: txt_(f.fechamento), kg: tp === 'KG' || tp === 'UN' || tp === 'AC' || tp === 'PL' || tp === 'FR', un: tp === 'UN', pl: tp === 'PL' || tp === 'FR', fr: tp === 'FR', mensal: tp === 'UN' && txt_(f.fechamento).toUpperCase() === 'MENSAL' };
    if (tp === 'AC') { o.gd = true; o.ap = o.nome.split(' · ')[0]; o.sub = 'Produtor rural · ' + (SUB_AC[o.fechamento.toUpperCase()] || 'acerto acumulado') + ' · nota fiscal depois'; }
    if (!meu) { o.whatsapp = txt_(f.whatsapp).replace(/\D/g, ''); o.contador = txt_(f.contador).replace(/\D/g, ''); o.token = txt_(f.token); }
    return o;
  });
  var prod = ler_('PRODUTOS').filter(function (p) { return sim_(p.ativo) && (!meu || txt_(p.fornecedor) === meu); }).map(function (p) {
    return { codigo: txt_(p.codigo), fornecedor: txt_(p.fornecedor), nome: txt_(p.nome), desenho: txt_(p.desenho), custo: num_(p.custo), ordem: num_(p.ordem), un: txt_(p.unidade).toUpperCase() === 'UN' };
  }).sort(function (a, b) { return a.ordem - b.ordem; });
  var itens = {};
  ler_('ITENS').forEach(function (i) {
    var k = txt_(i.pedido);
    (itens[k] = itens[k] || []).push({ codigo: txt_(i.codigo), nome: txt_(i.nome), custo: num_(i.custo), pedida: num_(i.pedida), enviada: txt_(i.enviada) === '' ? null : num_(i.enviada), recebida: txt_(i.recebida) === '' ? null : num_(i.recebida), validade: txt_(i.validade) });
  });
  var ped = ler_('PEDIDOS').filter(function (p) {
    return (!meu || txt_(p.fornecedor) === meu) && txt_(p.status) !== 'CANCELADO' && (txt_(p.dia) >= corte || txt_(p.status) !== 'RECEBIDO');
  }).map(function (p) {
    return { id: txt_(p.id), fornecedor: txt_(p.fornecedor), dia: txt_(p.dia), status: txt_(p.status), criado_em: txt_(p.criado_em), criado_por: txt_(p.criado_por), enviado_em: txt_(p.enviado_em), recebido_em: txt_(p.recebido_em), recebido_por: txt_(p.recebido_por), coleta: txt_(p.coleta), taxa: num_(p.taxa), itens: itens[txt_(p.id)] || [] };
  });
  var ehGd = {};
  forn.forEach(function (f) { if (f.gd) ehGd[f.id] = 1; });
  var perc = ler_('PERCAS').filter(function (p) { return !ehGd[txt_(p.fornecedor)] && (!meu || txt_(p.fornecedor) === meu) && (txt_(p.data) >= corte || txt_(p.troca) === 'PENDENTE' || (txt_(p.troca) === 'DESCONTO' && !txt_(p.acerto))); }).map(function (p) {
    var tr = txt_(p.troca);
    return { id: txt_(p.id), data: txt_(p.data), fornecedor: txt_(p.fornecedor), codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: num_(p.qtd), custo: num_(p.custo), motivo: txt_(p.motivo), por: txt_(p.lancado_por), troca: tr, pend: tr === 'PENDENTE' ? (txt_(p.pend) === '' ? num_(p.qtd) : num_(p.pend)) : 0, troca_em: txt_(p.troca_em), acerto: txt_(p.acerto) };
  });
  var intr = {}, props = PropertiesService.getScriptProperties();
  forn.forEach(function (f) { if (f.tem_pedido) return; var j = props.getProperty('interesse_' + f.id); if (j) { try { intr[f.id] = JSON.parse(j); } catch (e) {} } });
  var rec = recebimentos_(forn), ac = acumulado_(forn);
  return { quem: quem, hoje: hoje_(), fornecedores: forn, produtos: prod, pedidos: ped, percas: perc, interesses: intr, receb: rec.receb, un: rec.un, pl: rec.pl, notas: notas_(forn), gd: ac.gd, gdPer: ac.gdPer, gdAc: ac.gdAc };
}
/* Notas fiscais conferidas na entrada do Plenus (aba NOTAS, gravada na entrada de NF). */
function notas_(forn) {
  var ids = {};
  forn.forEach(function (f) { ids[f.id] = 1; });
  var s = ss_().getSheetByName('NOTAS');
  if (!s) return [];
  return ler_('NOTAS').filter(function (n) { return ids[txt_(n.fornecedor)]; }).map(function (n) {
    var m = txt_(n.mes); if (/^\d{4}-\d{2}-\d{2}$/.test(m)) m = m.slice(0, 7);
    return { fornecedor: txt_(n.fornecedor), mes: m, nf: txt_(n.nf), data: txt_(n.data).slice(0, 10), valor: num_(n.valor), status: txt_(n.status).toUpperCase(), detalhe: txt_(n.detalhe) };
  });
}
/* Quem vê o fornecedor: coluna "acesso" (nomes separados por vírgula). Vazia = todos do mercado. */
function podeVer_(f, quem) {
  if (quem.tipo !== 'mercado') return true;
  var a = txt_(f.acesso);
  if (!a) return true;
  return a.split(',').some(function (n) { return chave_(n) === chave_(quem.nome); });
}
function fornVisivel_(id, quem) {
  var f = forn_(id);
  if (!f || !sim_(f.ativo) || !podeVer_(f, quem)) throw new Error('Fornecedor não encontrado.');
  return f;
}
/* Recebimentos por peso (KG) e por unidade (UN), agrupados por recebimento. Só dos fornecedores que a pessoa vê. */
function recebimentos_(forn) {
  var tipo = {}, receb = [], un = [], pl = [], g = {};
  forn.forEach(function (f) { if (f.kg && !f.gd) tipo[f.id] = f.pl ? 'PL' : f.un ? 'UN' : 'KG'; });
  if (!Object.keys(tipo).length) return { receb: receb, un: un, pl: pl };
  ler_('RECEBIMENTOS').forEach(function (r) {
    var fid = txt_(r.fornecedor), t = tipo[fid];
    if (!t) return;
    var id = txt_(r.id), x = g[id];
    if (!x) {
      x = g[id] = { id: id, fornecedor: fid, dia: txt_(r.dia).slice(0, 10), em: txt_(r.em), por: txt_(r.por), nf: txt_(r.nf), pago_por: txt_(r.pago_por), pago_em: txt_(r.pago_em) };
      if (t === 'KG') { x.pesagens = txt_(r.pesagens).split(';').map(num_).filter(function (v) { return v > 0; }); x.custo = num_(r.custo); x.custo_ant = num_(r.custo_ant); receb.push(x); }
      else { x.itens = []; (t === 'PL' ? pl : un).push(x); }
    }
    if (t === 'UN') x.itens.push({ codigo: txt_(r.codigo), nome: txt_(r.nome), qtd: num_(r.qtd), troca: num_(r.troca), custo: num_(r.custo), custo_ant: num_(r.custo_ant), val: txt_(r.validade).split(':')[0] || '' });
    if (t === 'PL') x.itens.push({ codigo: txt_(r.codigo), nome: txt_(r.nome), kg: num_(r.qtd), pecas: num_(r.pecas), troca: num_(r.troca), custo: num_(r.custo),
      val: txt_(r.validade) ? txt_(r.validade).split(';').map(function (z) { var q = z.split(':'); return { v: q[0], pc: num_(q[1]) }; }) : [],
      pes: txt_(r.pesagens) ? txt_(r.pesagens).split(';').map(function (z) { var q = z.split('|'); return { kg: num_(q[0]), foto: q[1] || '' }; }) : [],
      frig: txt_(r.tara) === 'FRIG',
      tara: txt_(r.tara) && txt_(r.tara) !== 'FRIG' ? txt_(r.tara).split(';').map(function (z) { var q = z.split('|'); return { h: num_(q[0]), kg: num_(q[1]), n: num_(q[2]), foto: q[3] || '' }; }) : [] });
  });
  return { receb: receb, un: un, pl: pl };
}
/* Produtores com acerto acumulado (tipo AC): entregas e percas em aberto (sem acerto) e os últimos acertos. */
var SUB_AC = { 'ACERTO NA SEXTA': 'acerto na sexta-feira', 'ACERTO SEMANAL': 'acerto semanal (ou acumulado de 2 semanas)' };
var GESTAO_ = ['Celio', 'Ana Paula', 'Amanda'];
function acumulado_(forn) {
  var ids = {}, out = { gd: [], gdPer: [], gdAc: [] };
  forn.forEach(function (f) { if (f.gd) ids[f.id] = 1; });
  if (!Object.keys(ids).length) return out;
  ler_('RECEBIMENTOS').forEach(function (r) {
    var fid = txt_(r.fornecedor);
    if (!ids[fid] || txt_(r.acerto)) return;
    out.gd.push({ id: txt_(r.id), fornecedor: fid, dia: txt_(r.dia).slice(0, 10), em: txt_(r.em), por: txt_(r.por), codigo: txt_(r.codigo), kg: num_(r.qtd), custo: num_(r.custo), custo_ant: num_(r.custo_ant), ac: '' });
  });
  ler_('PERCAS').forEach(function (r) {
    var fid = txt_(r.fornecedor);
    if (!ids[fid] || txt_(r.acerto)) return;
    out.gdPer.push({ id: txt_(r.id), fornecedor: fid, dia: txt_(r.data).slice(0, 10), em: txt_(r.lancado_em), codigo: txt_(r.codigo), kg: num_(r.qtd), custo: num_(r.custo), motivo: txt_(r.motivo), por: txt_(r.lancado_por), ac: '' });
  });
  var cont = {};
  ler_('ACERTOS').slice().reverse().forEach(function (a) {
    var fid = txt_(a.fornecedor);
    if (!ids[fid] || (cont[fid] = (cont[fid] || 0) + 1) > 15) return;
    var d = {};
    try { d = JSON.parse(txt_(a.dados)); } catch (e) {}
    d.id = txt_(a.id); d.fornecedor = fid; d.em = txt_(a.em); d.por = txt_(a.por);
    d.linhas = d.linhas || []; d.percas = d.percas || []; d.dias = d.dias || [];
    out.gdAc.push(d);
  });
  return out;
}
/* Data da entrega (produtor rural): hoje por padrão; retroativa só no mês atual ou no anterior. */
function diaRetro_(req) {
  var dg = hoje_(), rdg = txt_(req.dia).slice(0, 10);
  if (!rdg || rdg === dg) return dg;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rdg) || rdg > dg) throw new Error('Data inválida.');
  var ym = dg.slice(0, 7).split('-').map(Number), minD = ym[1] === 1 ? (ym[0] - 1) + '-12-01' : ym[0] + '-' + ('0' + (ym[1] - 1)).slice(-2) + '-01';
  if (rdg < minD) throw new Error('Só dá para lançar no mês atual ou no mês anterior.');
  return rdg;
}
function r2_(v) { return Math.round(v * 100) / 100; }
function contaAc_(f, desc, comFun) {
  var fid = txt_(f.id), prods = {}, ordem = [];
  ler_('PRODUTOS').filter(function (p) { return txt_(p.fornecedor) === fid; }).sort(function (a, b) { return num_(a.ordem) - num_(b.ordem); })
    .forEach(function (p) { prods[txt_(p.codigo)] = p; ordem.push(txt_(p.codigo)); });
  var abertos = ler_('RECEBIMENTOS').filter(function (r) { return txt_(r.fornecedor) === fid && !txt_(r.acerto); });
  var pa = ler_('PERCAS').filter(function (r) { return txt_(r.fornecedor) === fid && !txt_(r.acerto); });
  var m = {};
  abertos.slice().sort(function (a, b) { return txt_(a.em) < txt_(b.em) ? -1 : 1; }).forEach(function (r) {
    var c = txt_(r.codigo), p = prods[c] || {}, dia = txt_(r.dia).slice(0, 10), q = num_(r.qtd), cu = num_(r.custo);
    var x = m[c] || (m[c] = { codigo: c, nome: txt_(p.nome) || txt_(r.nome), un: txt_(p.unidade).toUpperCase() === 'UN', kg: 0, v: 0, c: cu, dias: {} });
    x.kg += q; x.v += q * cu; x.c = cu; x.dias[dia] = (x.dias[dia] || 0) + q;
  });
  var linhas = ordem.filter(function (c) { return m[c]; }).map(function (c) { return m[c]; });
  Object.keys(m).forEach(function (c) { if (ordem.indexOf(c) < 0) linhas.push(m[c]); });
  var total = r2_(linhas.reduce(function (a, x) { return a + x.v; }, 0)), fun = comFun === false ? 0 : r2_(total * 0.015);
  var per = r2_(pa.reduce(function (a, x) { return a + num_(x.qtd) * num_(x.custo); }, 0)), dsc = desc ? 15 : 0;
  var dias = abertos.map(function (r) { return txt_(r.dia).slice(0, 10); }).filter(function (x, i, a) { return a.indexOf(x) === i; }).sort();
  var percas = pa.map(function (x) { var p = prods[txt_(x.codigo)] || {}; return { dia: txt_(x.data).slice(0, 10), nome: txt_(x.nome), un: txt_(p.unidade).toUpperCase() === 'UN', kg: num_(x.qtd), custo: num_(x.custo), motivo: txt_(x.motivo), por: txt_(x.lancado_por) }; });
  return { conta: { forn: txt_(f.nome).split(' · ')[0], linhas: linhas, total: total, fun: fun, per: per, desc: dsc, final: r2_(total - fun - per - dsc), dias: dias, percas: percas }, abertos: abertos, pa: pa };
}
var SEQ_ = 0;
function novoId_(pre) {
  return pre + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10) + (SEQ_++);
}
/* Dá baixa na troca pendente (PERCAS) do produto, das mais antigas para as mais novas. */
function baixaTroca_(fid, codigo, n, ag) {
  ler_('PERCAS').filter(function (x) { return txt_(x.fornecedor) === fid && txt_(x.troca) === 'PENDENTE' && txt_(x.codigo) === codigo; })
    .sort(function (x, y) { return txt_(x.data) < txt_(y.data) ? -1 : 1; })
    .forEach(function (x) {
      if (n <= 0) return;
      var pend = txt_(x.pend) === '' ? num_(x.qtd) : num_(x.pend), u = Math.min(n, pend);
      n -= u; pend -= u;
      gravar_('PERCAS', x._lin, pend ? { pend: pend } : { pend: 0, troca: 'ENTREGUE', troca_em: ag });
    });
}
function qtds_(lista) {
  var m = {};
  (lista || []).forEach(function (i) {
    var q = Math.floor(Number(i.qtd));
    if (!(q >= 0) || q > 999) throw new Error('Quantidade inválida.');
    m[String(i.codigo)] = q;
  });
  return m;
}
function pedido_(id, quem) {
  var p = ler_('PEDIDOS').filter(function (x) { return txt_(x.id) === String(id); })[0];
  if (!p) throw new Error('Pedido não encontrado.');
  if (quem.tipo === 'fornecedor' && txt_(p.fornecedor) !== quem.fornecedor) throw new Error('Pedido de outro fornecedor.');
  return p;
}
function forn_(id) {
  return ler_('FORNECEDORES').filter(function (x) { return txt_(x.id) === String(id); })[0];
}
/* Fornecedor que entrega por conta própria, sem pedido do mercado (ex.: Iogurte Soares). */
function semPedido_(f) { return f && !sim_(f.tem_pedido); }
function data_(v) { var t = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t : ''; }
function gravarValidades_(id, val) {
  if (!val) return;
  ler_('ITENS').forEach(function (i) {
    if (txt_(i.pedido) !== String(id)) return;
    var d = data_(val[txt_(i.codigo)]);
    if (d) gravar_('ITENS', i._lin, { validade: d });
  });
}
function gravarItens_(id, campo, m) {
  ler_('ITENS').forEach(function (i) {
    if (txt_(i.pedido) !== String(id)) return;
    var c = {};
    c[campo] = m[txt_(i.codigo)] === undefined ? 0 : m[txt_(i.codigo)];
    gravar_('ITENS', i._lin, c);
  });
}

/* ---------- ações ---------- */
function rotear_(req) {
  var quem = entrar_(req);
  if (quem.precisaPin) return { ok: true, precisaPin: true, nome: quem.nome, erro: quem.erro };
  var a = req.acao || 'estado';
  if (a !== 'estado') {
    var trava = LockService.getScriptLock();
    trava.waitLock(20000);
    try { agir_(a, req, quem); } finally { trava.releaseLock(); }
  }
  return { ok: true, estado: estado_(quem) };
}
function soMercado_(quem) {
  if (quem.tipo !== 'mercado') throw new Error('Ação só do mercado.');
}
function agir_(a, req, quem) {
  if (a === 'pedido_salvar') {
    soMercado_(quem);
    var f = ler_('FORNECEDORES').filter(function (x) { return txt_(x.id) === String(req.fornecedor) && sim_(x.ativo); })[0];
    if (!f) throw new Error('Fornecedor não encontrado.');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(req.dia)) || String(req.dia) < hoje_()) throw new Error('Dia do pedido inválido.');
    var m = qtds_(req.itens), id = novoId_('P'), linhas = [];
    ler_('PRODUTOS').forEach(function (p) {
      var q = m[txt_(p.codigo)];
      if (sim_(p.ativo) && txt_(p.fornecedor) === txt_(f.id) && q > 0) linhas.push({ pedido: id, codigo: txt_(p.codigo), nome: txt_(p.nome), custo: num_(p.custo), pedida: q, enviada: '', recebida: '' });
    });
    if (!linhas.length) throw new Error('Informe a quantidade de pelo menos um produto.');
    incluir_('PEDIDOS', [{ id: id, fornecedor: txt_(f.id), dia: String(req.dia), status: 'PEDIDO', criado_em: agora_(), criado_por: quem.nome, coleta: req.coleta === 'FORNECEDOR' ? 'FORNECEDOR' : 'MERCADO' }]);
    incluir_('ITENS', linhas);
  } else if (a === 'entrega_lancar') {
    if (quem.tipo !== 'fornecedor') throw new Error('Só o fornecedor lança a entrega.');
    var fe = forn_(quem.fornecedor);
    if (!semPedido_(fe)) throw new Error('Este fornecedor trabalha com pedido do mercado.');
    var me = qtds_(req.itens), ide = novoId_('E'), le = [], vl = req.validades || {};
    ler_('PRODUTOS').forEach(function (p) {
      var q = me[txt_(p.codigo)];
      if (sim_(p.ativo) && txt_(p.fornecedor) === txt_(fe.id) && q > 0) le.push({ pedido: ide, codigo: txt_(p.codigo), nome: txt_(p.nome), custo: num_(p.custo), pedida: q, enviada: q, recebida: '', validade: data_(vl[txt_(p.codigo)]) });
    });
    if (!le.length) throw new Error('Informe a quantidade de pelo menos um produto.');
    var ag = agora_();
    incluir_('PEDIDOS', [{ id: ide, fornecedor: txt_(fe.id), dia: hoje_(), status: 'ENVIADO', criado_em: ag, criado_por: quem.nome, enviado_em: ag, coleta: 'FORNECEDOR', taxa: 0 }]);
    incluir_('ITENS', le);
    PropertiesService.getScriptProperties().deleteProperty('interesse_' + txt_(fe.id));
  } else if (a === 'interesse_salvar') {
    /* Pedido sem quantidade (quero / não quero) para fornecedor que entrega por conta própria. */
    soMercado_(quem);
    var fi = forn_(req.fornecedor);
    if (!semPedido_(fi) || !sim_(fi.ativo)) throw new Error('Fornecedor não encontrado.');
    var ok = {};
    ler_('PRODUTOS').forEach(function (p) { if (sim_(p.ativo) && txt_(p.fornecedor) === txt_(fi.id)) ok[txt_(p.codigo)] = 1; });
    var cs = (req.codigos || []).map(String).filter(function (c) { return ok[c]; });
    if (!cs.length) throw new Error('Marque pelo menos um produto.');
    PropertiesService.getScriptProperties().setProperty('interesse_' + txt_(fi.id), JSON.stringify({ codigos: cs, por: quem.nome, em: agora_() }));
  } else if (a === 'receb_lancar' || a === 'un_lancar') {
    soMercado_(quem);
    var fr = fornVisivel_(req.fornecedor, quem), tr = txt_(fr.tipo).toUpperCase(), agr = agora_(), idr = novoId_('R'), lr = [];
    var dr = (txt_(fr.grupo).toUpperCase() === 'PRODUTORES RURAIS' || ['hidroponia', 'regina'].indexOf(txt_(fr.id)) > -1) ? diaRetro_(req) : hoje_();
    var prs = ler_('PRODUTOS').filter(function (p) { return sim_(p.ativo) && txt_(p.fornecedor) === txt_(fr.id); });
    var preco_ = function (v) { var n = Math.round(num_(v) * 100) / 100; if (!(n > 0) || n > 100) throw new Error('Preço inválido.'); return n; };
    if (a === 'receb_lancar') {
      if (tr !== 'KG') throw new Error('Este fornecedor não é por peso.');
      var ps = (req.pesagens || []).map(function (v) { return Math.round(num_(v) * 1000) / 1000; }).filter(function (v) { return v > 0 && v < 100; });
      if (!ps.length) throw new Error('Gire a roleta até o peso da balança.');
      var p0 = prs[0], kg = ps.reduce(function (s, v) { return s + v; }, 0);
      lr.push({ id: idr, fornecedor: txt_(fr.id), dia: dr, em: agr, por: quem.nome, codigo: txt_(p0.codigo), nome: txt_(p0.nome), qtd: Math.round(kg * 1000) / 1000, custo: preco_(req.custo), custo_ant: preco_(req.custo_ant || req.custo), pesagens: ps.map(function (v) { return String(v).replace('.', ','); }).join(';') });
    } else {
      if (tr !== 'UN') throw new Error('Este fornecedor não é por unidade.');
      (req.itens || []).forEach(function (i) {
        var p = prs.filter(function (x) { return txt_(x.codigo) === String(i.codigo); })[0], q = Math.floor(num_(i.qtd));
        if (!p || !(q > 0)) return;
        if (q > 999) throw new Error('Quantidade inválida.');
        // troca (Doces Tia Marina, 26/12/2026): parte do que chegou repõe avaria/vencido lançado antes; não entra na nota (qtd = cobrado)
        var tq = Math.max(0, Math.floor(num_(i.troca)));
        if (tq) {
          var pendT = ler_('PERCAS').filter(function (x) { return txt_(x.fornecedor) === txt_(fr.id) && txt_(x.troca) === 'PENDENTE' && txt_(x.codigo) === txt_(p.codigo); })
            .reduce(function (s, x) { return s + (txt_(x.pend) === '' ? num_(x.qtd) : num_(x.pend)); }, 0);
          if (tq > q) throw new Error('A troca não pode ser maior que o recebido.');
          if (tq > pendT) throw new Error('Só há ' + pendT + ' ' + txt_(p.nome) + ' para trocar.');
          baixaTroca_(txt_(fr.id), txt_(p.codigo), tq, agr);
        }
        // validade no recebimento (ovos da Regina): obrigatória, vai para a planilha de validade
        var vu = String(i.val || '').slice(0, 10);
        if (txt_(fr.id) === 'regina') {
          var vlu = (Number(dr.slice(0, 4)) + 2) + dr.slice(4);
          if (!/^\d{4}-\d{2}-\d{2}$/.test(vu) || vu < dr || vu > vlu) throw new Error('Coloque a validade de ' + txt_(p.nome) + '.');
        } else vu = '';
        lr.push({ id: idr, fornecedor: txt_(fr.id), dia: dr, em: agr, por: quem.nome, codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: q - tq, custo: preco_(i.custo), custo_ant: preco_(i.custo_ant || i.custo), validade: vu ? vu + ':' + q : '', troca: tq || '' });
      });
      if (!lr.length) throw new Error('Conte pelo menos um produto.');
    }
    incluir_('RECEBIMENTOS', lr);
  } else if (a === 'pl_lancar') {
    soMercado_(quem);
    var fp = fornVisivel_(req.fornecedor, quem);
    var frp = txt_(fp.tipo).toUpperCase() === 'FR';
    if (txt_(fp.tipo).toUpperCase() !== 'PL' && !frp) throw new Error('Este fornecedor não é por peça e quilo.');
    var dp = diaRetro_(req), agp = agora_(), idp = novoId_('R'), lp = [], prp = {};
    ler_('PRODUTOS').forEach(function (p) { if (sim_(p.ativo) && txt_(p.fornecedor) === txt_(fp.id)) prp[txt_(p.codigo)] = p; });
    (req.itens || []).forEach(function (i) {
      var p = prp[String(i.codigo)], pc = Math.floor(num_(i.pecas)), kg = Math.round(num_(i.kg) * 1000) / 1000, tq = Math.max(0, Math.floor(num_(i.troca)));
      if (frp) { // frigorífico: só peso (várias pesagens, a carcaça com a foto da balança)
        var ps = (i.pes || []).map(function (z) { return { kg: Math.round(num_(z.kg) * 1000) / 1000, foto: /^[a-z0-9_-]+\/\d{4}-\d{2}-\d{2}\/[A-Za-z0-9_-]+\.jpg$/.test(String(z.foto || '')) ? String(z.foto) : '' }; }).filter(function (z) { return z.kg > 0; });
        if (!p || !ps.length) return;
        if (ps.some(function (z) { return z.kg > 999; })) throw new Error('Peso inválido em ' + txt_(p.nome) + '.');
        if (i.frig) { // carcaça sem pesagem local: peso de cada carcaça informado pelo frigorífico, sem foto e sem tara
          if (txt_(p.desenho) !== 'fr_carcaca') throw new Error('Só a carcaça pode ser lançada sem pesagem local.');
          lp.push({ id: idp, fornecedor: txt_(fp.id), dia: dp, em: agp, por: quem.nome, codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: Math.round(ps.reduce(function (a, z) { return a + z.kg; }, 0) * 1000) / 1000, pecas: '', troca: '', custo: num_(p.custo), custo_ant: num_(p.custo),
            pesagens: ps.map(function (z) { return String(z.kg); }).join(';'), tara: 'FRIG' });
          return;
        }
        var kgf = Math.round(ps.reduce(function (a, z) { return a + z.kg; }, 0) * 1000) / 1000;
        // tara dos carregadores (carcaça): cada um com o peso dele e quantas bandas carregou
        var tr = (i.tara || []).map(function (t) { return { h: Math.floor(num_(t.h)), kg: Math.round(num_(t.kg) * 1000) / 1000, n: Math.floor(num_(t.n)), foto: /^[a-z0-9_-]+\/\d{4}-\d{2}-\d{2}\/[A-Za-z0-9_-]+\.jpg$/.test(String(t.foto || '')) ? String(t.foto) : '' }; });
        if (tr.length) {
          if (tr.some(function (t) { return !(t.h >= 1 && t.h <= 4) || !(t.kg >= 20 && t.kg <= 250) || !(t.n >= 1); })) throw new Error('Tara inválida em ' + txt_(p.nome) + '.');
          if (tr.reduce(function (a, t) { return a + t.n; }, 0) !== ps.length) throw new Error('As passagens da tara têm que somar ' + ps.length + ' bandas.');
          kgf = Math.round((kgf - tr.reduce(function (a, t) { return a + t.kg * t.n; }, 0)) * 1000) / 1000;
          if (!(kgf > 0)) throw new Error('A tara ficou maior que o peso das bandas. Confira.');
        }
        lp.push({ id: idp, fornecedor: txt_(fp.id), dia: dp, em: agp, por: quem.nome, codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: kgf, pecas: '', troca: '', custo: num_(p.custo), custo_ant: num_(p.custo), pesagens: ps.map(function (z) { return String(z.kg) + (z.foto ? '|' + z.foto : ''); }).join(';'),
          tara: tr.map(function (t) { return t.h + '|' + t.kg + '|' + t.n + (t.foto ? '|' + t.foto : ''); }).join(';') });
        return;
      }
      if (!p || !(pc > 0)) return;
      if (pc > 999 || !(kg > 0) || kg > 200 || kg / pc > 8) throw new Error('Peso ou quantidade inválida em ' + txt_(p.nome) + '.');
      var vl = (i.val || []).map(function (l) { return { v: String(l.v || '').slice(0, 10), pc: Math.floor(num_(l.pc)) }; });
      if (!vl.length) throw new Error('Coloque a validade de ' + txt_(p.nome) + '.');
      var vlim = (Number(dp.slice(0, 4)) + 3) + dp.slice(4);
      if (vl.some(function (l) { return !/^\d{4}-\d{2}-\d{2}$/.test(l.v) || l.v < dp || l.v > vlim || !(l.pc > 0); })) throw new Error('Validade inválida em ' + txt_(p.nome) + '. Confira a data.');
      if (vl.reduce(function (a, l) { return a + l.pc; }, 0) !== pc) throw new Error('As peças das validades não batem com o total de ' + txt_(p.nome) + '.');
      lp.push({ id: idp, fornecedor: txt_(fp.id), dia: dp, em: agp, por: quem.nome, codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: kg, pecas: pc, troca: tq || '', custo: num_(p.custo), custo_ant: num_(p.custo), validade: vl.map(function (l) { return l.v + ':' + l.pc; }).join(';') });
      if (tq) baixaTroca_(txt_(fp.id), txt_(p.codigo), tq, agp);
    });
    if (!lp.length) throw new Error(frp ? 'Informe pelo menos um produto.' : 'Informe pelo menos um queijo.');
    incluir_('RECEBIMENTOS', lp);
  } else if (a === 'un_pago' || a === 'receb_excluir' || a === 'un_excluir') {
    soMercado_(quem);
    var linhas = ler_('RECEBIMENTOS').filter(function (r) { return txt_(r.id) === String(req.id); });
    if (!linhas.length) throw new Error('Recebimento não encontrado.');
    fornVisivel_(txt_(linhas[0].fornecedor), quem);
    if (a === 'un_pago') {
      if (['Celio', 'Ana Paula', 'Amanda'].map(chave_).indexOf(chave_(quem.nome)) < 0) throw new Error('Só a gestão marca como pago.');
      var ag2 = agora_();
      linhas.forEach(function (r) { if (!txt_(r.pago_por)) gravar_('RECEBIMENTOS', r._lin, { pago_por: quem.nome, pago_em: ag2 }); });
    } else {
      if (txt_(linhas[0].pago_por) || txt_(linhas[0].nf)) throw new Error('Recebimento já pago ou com nota não pode ser excluído.');
      if (linhas.some(function (r) { return num_(r.troca) > 0; })) throw new Error('Este recebimento tem troca lançada; peça para a gestão corrigir.');
      if (txt_(linhas[0].em).slice(0, 10) !== hoje_()) throw new Error('Só dá para excluir o que foi lançado hoje.');
      var sh = aba_('RECEBIMENTOS');
      linhas.map(function (r) { return r._lin; }).sort(function (x, y) { return y - x; }).forEach(function (l) { sh.deleteRow(l); });
      sujo_('RECEBIMENTOS');
    }
  } else if (a === 'gd_lancar' || a === 'gd_perca') {
    soMercado_(quem);
    var fg = fornVisivel_(req.fornecedor, quem);
    if (txt_(fg.tipo).toUpperCase() !== 'AC') throw new Error('Este fornecedor não é de acerto acumulado.');
    var pg = ler_('PRODUTOS').filter(function (p) { return sim_(p.ativo) && txt_(p.fornecedor) === txt_(fg.id) && txt_(p.codigo) === String(req.codigo); })[0];
    if (!pg) throw new Error('Produto não encontrado.');
    var ung = txt_(pg.unidade).toUpperCase() === 'UN', ps2 = [], qg;
    if (ung) { qg = Math.floor(num_(req.kg)); if (!(qg > 0) || qg > 999) throw new Error('Quantidade inválida.'); }
    else {
      ps2 = (req.pesagens || []).map(function (v) { return Math.round(num_(v) * 1000) / 1000; }).filter(function (v) { return v > 0 && v < 100; });
      if (!ps2.length && num_(req.kg) > 0 && num_(req.kg) < 100) ps2 = [Math.round(num_(req.kg) * 1000) / 1000];
      if (!ps2.length) throw new Error('Gire a roleta até o peso da balança.');
      qg = Math.round(ps2.reduce(function (x, y) { return x + y; }, 0) * 1000) / 1000;
    }
    var cg = Math.round(num_(req.custo) * 100) / 100;
    if (!(cg > 0) || cg > 200) throw new Error('Preço inválido.');
    var dg = diaRetro_(req);
    if (a === 'gd_lancar') {
      var cag = Math.round(num_(req.custo_ant || req.custo) * 100) / 100;
      incluir_('RECEBIMENTOS', [{ id: novoId_('G'), fornecedor: txt_(fg.id), dia: dg, em: agora_(), por: quem.nome, codigo: txt_(pg.codigo), nome: txt_(pg.nome), qtd: qg, custo: cg, custo_ant: cag > 0 ? cag : cg, pesagens: ps2.map(function (v) { return String(v).replace('.', ','); }).join(';') }]);
    } else {
      incluir_('PERCAS', [{ id: novoId_('X'), data: dg, fornecedor: txt_(fg.id), codigo: txt_(pg.codigo), nome: txt_(pg.nome), qtd: qg, custo: cg, motivo: String(req.motivo || 'Estragou').slice(0, 30), lancado_por: quem.nome, lancado_em: agora_(), troca: '' }]);
    }
  } else if (a === 'gd_excluir') {
    soMercado_(quem);
    var aba = 'RECEBIMENTOS', xg = ler_('RECEBIMENTOS').filter(function (r) { return txt_(r.id) === String(req.id); })[0];
    if (!xg) { aba = 'PERCAS'; xg = ler_('PERCAS').filter(function (r) { return txt_(r.id) === String(req.id); })[0]; }
    if (!xg) throw new Error('Lançamento não encontrado.');
    var fx = fornVisivel_(txt_(xg.fornecedor), quem);
    if (txt_(fx.tipo).toUpperCase() !== 'AC') throw new Error('Lançamento de outro tipo de fornecedor.');
    if (txt_(xg.acerto)) throw new Error('Já entrou num acerto, não dá para excluir.');
    if (txt_(aba === 'PERCAS' ? xg.lancado_em : xg.em).slice(0, 10) !== hoje_()) throw new Error('Só dá para excluir o que foi lançado hoje.');
    aba_(aba).deleteRow(xg._lin);
    sujo_(aba);
  } else if (a === 'gd_acerto') {
    soMercado_(quem);
    if (GESTAO_.map(chave_).indexOf(chave_(quem.nome)) < 0) throw new Error('Só a gestão faz o acerto.');
    var fa = fornVisivel_(req.fornecedor, quem);
    if (txt_(fa.tipo).toUpperCase() !== 'AC') throw new Error('Este fornecedor não é de acerto acumulado.');
    var ca = contaAc_(fa, !!req.desc, req.fun !== false);
    if (!ca.abertos.length) throw new Error('Nenhuma entrega em aberto.');
    if (req.ids != null) { // a conta que a pessoa conferiu na tela tem que ser a mesma do banco
      var idsBanco = ca.abertos.map(function (r) { return txt_(r.id); }).concat(ca.pa.map(function (r) { return txt_(r.id); })).sort().join(',');
      if (idsBanco !== String(req.ids)) throw new Error('A CONTA MUDOU: entrou entrega ou perca nova desde que a tela abriu. Já atualizei — confira os valores e toque de novo.');
    }
    var ida = novoId_('A'), aga = agora_();
    incluir_('ACERTOS', [{ id: ida, fornecedor: txt_(fa.id), em: aga, por: quem.nome, de: ca.conta.dias[0], ate: ca.conta.dias[ca.conta.dias.length - 1], total: ca.conta.total, funrural: ca.conta.fun, percas: ca.conta.per, desc_nf: ca.conta.desc, final: ca.conta.final, dados: JSON.stringify(ca.conta) }]);
    ca.abertos.forEach(function (r) { gravar_('RECEBIMENTOS', r._lin, { acerto: ida, pago_por: quem.nome, pago_em: aga }); });
    ca.pa.forEach(function (r) { gravar_('PERCAS', r._lin, { acerto: ida }); });
  } else if (a === 'pedido_cancelar') {
    soMercado_(quem);
    var p1 = pedido_(req.id, quem);
    if (txt_(p1.status) === 'RECEBIDO') throw new Error('Pedido já recebido não pode ser cancelado.');
    gravar_('PEDIDOS', p1._lin, { status: 'CANCELADO' });
  } else if (a === 'pedido_enviar') {
    var p2 = pedido_(req.id, quem);
    if (txt_(p2.status) === 'RECEBIDO' || txt_(p2.status) === 'CANCELADO') throw new Error('Este pedido já foi encerrado.');
    var m2 = qtds_(req.itens);
    gravarItens_(req.id, 'enviada', m2);
    if (semPedido_(forn_(txt_(p2.fornecedor)))) { gravarItens_(req.id, 'pedida', m2); gravarValidades_(req.id, req.validades); }
    gravar_('PEDIDOS', p2._lin, { status: 'ENVIADO', enviado_em: agora_() });
  } else if (a === 'pedido_receber') {
    soMercado_(quem);
    var p3 = pedido_(req.id, quem);
    if (txt_(p3.status) === 'RECEBIDO' || txt_(p3.status) === 'CANCELADO') throw new Error('Este pedido já foi encerrado.');
    var f3 = ler_('FORNECEDORES').filter(function (x) { return txt_(x.id) === txt_(p3.fornecedor); })[0];
    var buscou = req.coleta === 'MERCADO' && !semPedido_(f3);
    gravarItens_(req.id, 'recebida', qtds_(req.itens));
    if (semPedido_(f3)) {
      gravarValidades_(req.id, req.validades);
      var tq = req.trocas || {}, ag3 = agora_();
      Object.keys(tq).forEach(function (c) {
        var n = Math.max(0, Math.min(999, Math.floor(Number(tq[c]) || 0)));
        ler_('PERCAS').filter(function (x) { return txt_(x.fornecedor) === txt_(f3.id) && txt_(x.troca) === 'PENDENTE' && txt_(x.codigo) === String(c); })
          .sort(function (x, y) { return txt_(x.data) < txt_(y.data) ? -1 : 1; })
          .forEach(function (x) {
            if (n <= 0) return;
            var pend = txt_(x.pend) === '' ? num_(x.qtd) : num_(x.pend), u = Math.min(n, pend);
            n -= u; pend -= u;
            gravar_('PERCAS', x._lin, pend ? { pend: pend } : { pend: 0, troca: 'ENTREGUE', troca_em: ag3 });
          });
      });
    }
    gravar_('PEDIDOS', p3._lin, { status: 'RECEBIDO', recebido_em: agora_(), recebido_por: quem.nome, coleta: buscou ? 'MERCADO' : 'FORNECEDOR', taxa: buscou && f3 ? num_(f3.taxa_coleta) : 0 });
  } else if (a === 'perca_lancar') {
    soMercado_(quem);
    var m4 = qtds_(req.itens), motivo = String(req.motivo || '').slice(0, 30), novas = [], troca4 = semPedido_(forn_(req.fornecedor));
    ler_('PRODUTOS').forEach(function (p) {
      var q = m4[txt_(p.codigo)];
      if (txt_(p.fornecedor) === String(req.fornecedor) && q > 0) novas.push({ id: novoId_('X'), data: hoje_(), fornecedor: txt_(p.fornecedor), codigo: txt_(p.codigo), nome: txt_(p.nome), qtd: q, custo: num_(p.custo), motivo: motivo, lancado_por: quem.nome, lancado_em: agora_(), troca: troca4 ? 'PENDENTE' : '', pend: troca4 ? q : '' });
    });
    if (!novas.length) throw new Error('Informe a quantidade da perca.');
    incluir_('PERCAS', novas);
  } else if (a === 'pl_perca') { // Puro Leite: perca por peso, descontada na próxima NF (coluna acerto = nº da NF que descontou)
    soMercado_(quem);
    var fpp = forn_(req.fornecedor), kgp = Math.round(num_(req.kg) * 1000) / 1000;
    if (!fpp) throw new Error('Fornecedor não encontrado.');
    var pp = ler_('PRODUTOS').filter(function (p) { return txt_(p.fornecedor) === txt_(fpp.id) && txt_(p.codigo) === String(req.codigo); })[0];
    if (!pp) throw new Error('Produto não encontrado.');
    if (!(kgp > 0) || kgp > 50) throw new Error('Informe o peso da perca.');
    incluir_('PERCAS', [{ id: novoId_('X'), data: hoje_(), fornecedor: txt_(fpp.id), codigo: txt_(pp.codigo), nome: txt_(pp.nome), qtd: kgp, custo: num_(pp.custo), motivo: String(req.motivo || 'Vencido').slice(0, 30), lancado_por: quem.nome, lancado_em: agora_(), troca: 'DESCONTO', pend: '', acerto: '' }]);
  } else if (a === 'perca_excluir') {
    soMercado_(quem);
    var x = ler_('PERCAS').filter(function (p) { return txt_(p.id) === String(req.id); })[0];
    if (!x) throw new Error('Perca não encontrada.');
    if (txt_(x.data) !== hoje_() && quem.perfil !== 'GESTAO') throw new Error('Só a gestão exclui perca de outro dia.');
    if (txt_(x.acerto)) throw new Error('Esta perca já foi descontada na NF ' + txt_(x.acerto) + '.');
    aba_('PERCAS').deleteRow(x._lin);
    sujo_('PERCAS');
  } else {
    throw new Error('Ação desconhecida.');
  }
}

/* Teste: confere se o servidor consegue falar com o App Pauvan (nao usa PIN de verdade). */
function testePin() {
  var r = UrlFetchApp.fetch(PIN_URL, { method: 'post', contentType: 'text/plain', payload: JSON.stringify({ acao: 'conectaPin', pin: 'ab', aparelho: 'teste-conecta' }), muteHttpExceptions: true });
  Logger.log(r.getResponseCode() + ' ' + r.getContentText().slice(0, 300));
}

/* ===== CONECTA NO SUPABASE (v13, 02/12/2026) =====
 * Os dados passam a ficar no Supabase (projeto Pauvan). A função "conecta" de lá roda este mesmo Code.gs sobre o banco.
 * Esta planilha vira ESPELHO: supaEspelhar copia do banco o que mudou (a cada 5 min e logo depois de cada gravação pelo app).
 * Editar um valor à mão na planilha vai para o banco (gatilho supaEditou). Inserir ou apagar linha à mão NÃO vai.
 * Passos (no editor): 1) supaImportar  2) supaLigar.  Voltar atrás: supaDesligar (e voltar o endereço API no index.html).
 */
var SUPA_URL = 'https://femgccunajvbadimfrmo.supabase.co';
var SUPA_PUB = 'sb_publishable_LTPCeZ-Kj1BpI2KdssCGMQ_gH3AMEdX';
var SUPA_ABAS = ['FORNECEDORES', 'PRODUTOS', 'PESSOAS', 'PEDIDOS', 'ITENS', 'PERCAS', 'RECEBIMENTOS', 'NOTAS', 'ACERTOS'];
function supaAtivo_() { return PropertiesService.getScriptProperties().getProperty('SUPA_ATIVO') === '1'; }
function supaRpc_(fn, body) {
  var r = UrlFetchApp.fetch(SUPA_URL + '/rest/v1/rpc/' + fn, { method: 'post', contentType: 'application/json', headers: { apikey: SUPA_PUB, Authorization: 'Bearer ' + SUPA_PUB }, payload: JSON.stringify(body), muteHttpExceptions: true });
  var t = r.getContentText();
  if (r.getResponseCode() >= 300) throw new Error(fn + ' ' + r.getResponseCode() + ': ' + t.slice(0, 300));
  return t ? JSON.parse(t) : null;
}
function supaChave_() {
  var p = PropertiesService.getScriptProperties(), k = p.getProperty('SUPA_CHAVE');
  if (!k) {
    k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    if (!supaRpc_('conecta_registrar_chave', { chave: k })) throw new Error('O banco já tem outra chave registrada.');
    p.setProperty('SUPA_CHAVE', k);
  }
  return k;
}
function supaVal_(v) { return v instanceof Date ? txt_(v) : v; }
/* 1) copia as 9 abas e as propriedades interesse_ para o banco */
function supaImportar() {
  var k = supaChave_(), ver = 0;
  SUPA_ABAS.forEach(function (n) {
    var v = aba_(n).getDataRange().getValues().map(function (l) { return l.map(supaVal_); });
    while (v.length && !v[v.length - 1].some(function (x) { return x !== '' && x !== null; })) v.pop();
    if (!v.length) ver = supaRpc_('conecta_importar', { chave: k, aba: n, linhas: [], inicio: 1, limpar: true });
    for (var i = 0; i < v.length; i += 700) ver = supaRpc_('conecta_importar', { chave: k, aba: n, linhas: v.slice(i, i + 700), inicio: i + 1, limpar: i === 0 });
    Logger.log(n + ': ' + v.length + ' linhas');
  });
  var pr = PropertiesService.getScriptProperties().getProperties(), o = {};
  Object.keys(pr).forEach(function (x) { if (/^interesse_/.test(x)) o[x] = pr[x]; });
  supaRpc_('conecta_importar_props', { chave: k, props: o });
  PropertiesService.getScriptProperties().setProperty('SUPA_VER_ESPELHO', String(ver));
  Logger.log('Importado. Versão ' + ver);
}
/* 2) liga: a partir daqui o app grava no banco e a planilha é espelho */
function supaLigar() {
  supaChave_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (/^supa/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('supaEspelhar').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('supaEditou').forSpreadsheet(SS_ID).onEdit().create();
  PropertiesService.getScriptProperties().setProperty('SUPA_ATIVO', '1');
  Logger.log('Ligado.');
}
/* voltar atrás: a planilha volta a ser a base do app (antes, rodar supaEspelhar para trazer o último estado) */
function supaDesligar() {
  try { supaEspelhar(); } catch (e) { Logger.log(e); }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (/^supa/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
  PropertiesService.getScriptProperties().deleteProperty('SUPA_ATIVO');
  Logger.log('Desligado. Volte o endereço API do index.html para o Apps Script.');
}
function supaEspelharWeb_(req) {
  if (!req.chave || req.chave !== PropertiesService.getScriptProperties().getProperty('SUPA_CHAVE')) return { ok: false, erro: 'chave' };
  supaEspelhar();
  return { ok: true };
}
/* copia do banco para a planilha as abas que mudaram */
function supaEspelhar() {
  var trava = LockService.getScriptLock();
  if (!trava.tryLock(25000)) return;
  try {
    var p = PropertiesService.getScriptProperties(), desde = Number(p.getProperty('SUPA_VER_ESPELHO') || 0);
    var r = supaRpc_('conecta_espelho', { chave: supaChave_(), desde: desde });
    Object.keys(r.abas || {}).forEach(function (n) {
      var s = aba_(n), ls = r.abas[n], larg = 1, alt = 0;
      ls.forEach(function (x) { if (x[1].length > larg) larg = x[1].length; if (x[0] > alt) alt = x[0]; });
      larg = Math.max(larg, s.getLastColumn());
      var m = [];
      for (var i = 0; i < alt; i++) m.push(new Array(larg).fill(''));
      ls.forEach(function (x) { for (var j = 0; j < x[1].length; j++) m[x[0] - 1][j] = x[1][j] === null ? '' : x[1][j]; });
      while (m.length && !m[m.length - 1].some(function (x) { return x !== ''; })) m.pop();
      var ult = s.getLastRow();
      if (ult > m.length) s.getRange(m.length + 1, 1, ult - m.length, Math.max(s.getLastColumn(), 1)).clearContent();
      if (m.length) {
        if (s.getMaxColumns() < larg) s.insertColumnsAfter(s.getMaxColumns(), larg - s.getMaxColumns());
        s.getRange(1, 1, m.length, larg).setValues(m);
      }
    });
    var atual = p.getProperties();
    Object.keys(atual).forEach(function (x) { if (/^interesse_/.test(x) && !(r.props && r.props[x])) p.deleteProperty(x); });
    Object.keys(r.props || {}).forEach(function (x) { if (/^interesse_/.test(x) && r.props[x]) p.setProperty(x, r.props[x]); });
    p.setProperty('SUPA_VER_ESPELHO', String(r.versao));
  } finally { trava.releaseLock(); }
}
/* edição à mão na planilha: manda o valor novo para o banco */
function supaEditou(e) {
  if (!e || !e.range || !supaAtivo_()) return;
  var s = e.range.getSheet(), n = s.getName();
  if (SUPA_ABAS.indexOf(n) < 0) return;
  var v = e.range.getValues().map(function (l) { return l.map(supaVal_); });
  supaRpc_('conecta_editar', { chave: supaChave_(), aba: n, r: e.range.getRow(), c: e.range.getColumn(), v: v });
}
