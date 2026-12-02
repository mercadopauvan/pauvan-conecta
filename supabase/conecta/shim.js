// Camada que imita os serviços do Google Apps Script sobre os dados do Supabase (Conecta v13, 02/12/2026).
// O Code.gs do Pauvan Conecta roda sem mudanças em cima disto. Os valores das células ficam com o tipo (número, texto, booleano);
// datas ficam como texto no mesmo formato que o txt_() do Code.gs devolve (yyyy-MM-dd ou yyyy-MM-dd HH:mm).
const OFF = 4 * 3600e3; // Cuiabá = UTC-4 (sem horário de verão)

export class PDate extends Date {
  constructor(...a) {
    if (a.length >= 2) { const [y, m, d = 1, h = 0, mi = 0, s = 0, ms = 0] = a; super(Date.UTC(y, m, d, h, mi, s, ms) + OFF); }
    else if (a.length === 1) super(a[0] instanceof Date ? a[0].getTime() : a[0]);
    else super();
  }
  _l() { return new Date(this.getTime() - OFF); }
  getFullYear() { return this._l().getUTCFullYear(); }
  getMonth() { return this._l().getUTCMonth(); }
  getDate() { return this._l().getUTCDate(); }
  getDay() { return this._l().getUTCDay(); }
  getHours() { return this._l().getUTCHours(); }
  getMinutes() { return this._l().getUTCMinutes(); }
  getSeconds() { return this._l().getUTCSeconds(); }
}

const z2 = (n) => (n < 10 ? '0' : '') + n;
export function formatDate(d, tz, fmt) {
  const l = new Date((d instanceof Date ? d.getTime() : +d) - OFF);
  const P = { yyyy: String(l.getUTCFullYear()), yy: String(l.getUTCFullYear()).slice(-2), MM: z2(l.getUTCMonth() + 1), dd: z2(l.getUTCDate()),
    HH: z2(l.getUTCHours()), mm: z2(l.getUTCMinutes()), ss: z2(l.getUTCSeconds()), u: String(l.getUTCDay() || 7) };
  return String(fmt).replace(/'([^']*)'|yyyy|yy|MM|dd|HH|mm|ss|u/g, (m, lit) => (lit !== undefined ? lit : P[m]));
}

// o que a planilha faria com o valor gravado (texto de número inteiro vira número; TRUE/FALSE vira booleano; data vira texto)
function celula(x) {
  if (x == null) return '';
  if (x instanceof Date) { const comHora = x.getHours() || x.getMinutes(); return formatDate(x, '', comHora ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd'); }
  if (typeof x === 'number') return isFinite(x) ? x : '';
  if (typeof x === 'boolean') return x;
  const s = String(x);
  if (/^-?\d{1,15}$/.test(s.trim())) return Number(s.trim());
  if (/^(TRUE|FALSE)$/i.test(s.trim())) return s.trim().toUpperCase() === 'TRUE';
  return s;
}
function mostra(x) {
  if (x == null) return '';
  if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
  return String(x);
}
const vazio = (r) => !r || !r.some((c) => c != null && c !== '');

// cache em memória (só para o contador de tentativas erradas); as abas nunca ficam em cache aqui
const MEM = new Map();
const cache = {
  get: (k) => { if (/^aba_/.test(k)) return null; const m = MEM.get(k); if (!m || m.ate < Date.now()) return null; return m.v; },
  put: (k, v, s) => { if (/^aba_/.test(k)) return; MEM.set(k, { v: String(v), ate: Date.now() + (s || 600) * 1000 }); },
  remove: (k) => MEM.delete(k),
};

// snap = { versao, abas: { nome: [[...linha1], ...] }, props: {k:v} }
export function criarEnv(snap, extras) {
  const ops = [], propsMud = {}, folhas = {};
  function folha(nome) {
    if (folhas[nome]) return folhas[nome];
    if (!snap.abas[nome]) return null;
    return (folhas[nome] = new Folha(nome, snap.abas[nome].map((r) => (r ? r.slice() : []))));
  }
  class Folha {
    constructor(nome, rows) { this.nome = nome; this.rows = rows; }
    getName() { return this.nome; }
    getLastRow() { let i = this.rows.length; while (i > 0 && vazio(this.rows[i - 1])) i--; return i; }
    getLastColumn() { let w = 0; for (const r of this.rows) { if (!r) continue; for (let j = r.length - 1; j >= w; j--) if (r[j] != null && r[j] !== '') { w = j + 1; break; } } return w; }
    getMaxRows() { return Math.max(this.rows.length, 1000); }
    getDataRange() { return new Faixa(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
    getRange(r, c, nr, nc) { if (typeof r === 'string') throw new Error('getRange(A1) não suportado'); return new Faixa(this, r, c || 1, nr || 1, nc || 1); }
    deleteRow(r) { this.rows.splice(r - 1, 1); ops.push({ t: 'd', a: this.nome, r }); return this; }
    deleteRows(r, n) { for (let i = 0; i < n; i++) this.deleteRow(r); return this; }
    appendRow(v) { this.getRange(this.getLastRow() + 1, 1, 1, v.length).setValues([v]); return this; }
    setFrozenRows() { return this; }
    _grava(r, c, v) {
      const vals = v.map((l) => l.map(celula));
      for (let i = 0; i < vals.length; i++) {
        while (this.rows.length < r + i) this.rows.push([]);
        const row = this.rows[r + i - 1] || (this.rows[r + i - 1] = []);
        while (row.length < c - 1 + vals[i].length) row.push('');
        for (let j = 0; j < vals[i].length; j++) row[c - 1 + j] = vals[i][j];
      }
      ops.push({ t: 'w', a: this.nome, r, c, v: vals });
    }
  }
  class Faixa {
    constructor(f, r, c, nr, nc) { this.f = f; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
    getValues() {
      const out = [];
      for (let i = 0; i < this.nr; i++) { const row = this.f.rows[this.r - 1 + i] || [], l = []; for (let j = 0; j < this.nc; j++) { const x = row[this.c - 1 + j]; l.push(x == null ? '' : x); } out.push(l); }
      return out;
    }
    getDisplayValues() { return this.getValues().map((l) => l.map(mostra)); }
    getDisplayValue() { return this.getDisplayValues()[0][0]; }
    getValue() { return this.getValues()[0][0]; }
    setValues(v) {
      if (v.length !== this.nr || v.some((l) => l.length !== this.nc)) throw new Error('setValues: tamanho não bate com a faixa (' + this.nr + 'x' + this.nc + ')');
      this.f._grava(this.r, this.c, v); return this;
    }
    setValue(x) { const v = []; for (let i = 0; i < this.nr; i++) { const l = []; for (let j = 0; j < this.nc; j++) l.push(x); v.push(l); } this.f._grava(this.r, this.c, v); return this; }
    setNumberFormat() { return this; }
    setFontWeight() { return this; }
    setBackground() { return this; }
    clearContent() { const v = []; for (let i = 0; i < this.nr; i++) v.push(new Array(this.nc).fill('')); this.f._grava(this.r, this.c, v); return this; }
    getRow() { return this.r; }
    getColumn() { return this.c; }
    getNumRows() { return this.nr; }
    getNumColumns() { return this.nc; }
    getSheet() { return this.f; }
  }
  const planilha = {
    getSheetByName: (n) => folha(n),
    getName: () => 'PAUVAN CONECTA',
    getSheets: () => Object.keys(snap.abas).map(folha),
  };
  const props = {
    getProperty: (k) => (k in propsMud ? propsMud[k] : (snap.props[k] ?? null)),
    setProperty: (k, v) => { propsMud[k] = String(v); return props; },
    deleteProperty: (k) => { propsMud[k] = null; return props; },
    getProperties: () => { const o = { ...snap.props }; for (const k in propsMud) { if (propsMud[k] == null) delete o[k]; else o[k] = propsMud[k]; } return o; },
  };
  const nao = (o) => () => { throw new Error(o + ' não disponível no Supabase'); };
  const env = {
    SpreadsheetApp: { openById: () => planilha, getActive: () => planilha },
    PropertiesService: { getScriptProperties: () => props },
    CacheService: { getScriptCache: () => cache },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {}, hasLock: () => true }) },
    Utilities: { formatDate, getUuid: () => crypto.randomUUID(), sleep() {}, base64EncodeWebSafe: nao('base64'), computeDigest: nao('digest'), DigestAlgorithm: {} },
    UrlFetchApp: { fetch: nao('UrlFetchApp') },
    ContentService: { createTextOutput: nao('ContentService'), MimeType: {} },
    Logger: { log: (...a) => console.log(...a) },
    Date: PDate,
    pinNome: (extras && extras.pinNome) || nao('PIN'),
  };
  return { env, ops, propsMud, folhas, temProps: () => Object.keys(propsMud).length > 0 };
}

// corpo da função que monta o Code.gs com os serviços acima (roda como no Apps Script)
export function embrulhar(fonte) {
  const nomes = ['SpreadsheetApp', 'PropertiesService', 'CacheService', 'LockService', 'Utilities', 'UrlFetchApp', 'ContentService', 'Logger', 'Date'];
  return nomes.map((n) => 'var ' + n + ' = env.' + n + ';').join('\n') + '\n' + fonte +
    '\n;nomeDoPin_ = function (pin, aparelho) { return env.pinNome(pin, aparelho); };\n' +
    'function __rodar(req) { var r; SS_ = null; ABAS_ = {}; LIDO_ = {}; CAB_ = {};\n' +
    '  try { r = rotear_(req); } catch (err) { r = { ok: false, erro: String((err && err.message) || err) }; } return r; }\n' +
    'function __estado(quem) { SS_ = null; ABAS_ = {}; LIDO_ = {}; CAB_ = {}; return { ok: true, estado: estado_(quem) }; }\n' +
    'return { rodar: __rodar, estadoDe: __estado };';
}
