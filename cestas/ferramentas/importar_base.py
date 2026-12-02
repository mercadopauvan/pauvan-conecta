"""Renova a base de produtos das Cestas Natalinas (Supabase) a partir do relatório "cadastros ativos.xlsx" do Plenus.
Uso: python3 -I importar_base.py "<caminho do xlsx>" <mtime_ms do arquivo>   (a chave vai na variável CESTAS_CHAVE)
Colunas usadas: Código (SKU), Descrição (SKU), Não Vender, Código Barras, Preço Venda, Código GTIN.
Fica fora: produto marcado Não Vender e produto sem preço."""
import sys, os, json, time, urllib.request, urllib.error, warnings
warnings.filterwarnings('ignore')
import openpyxl
URL = 'https://femgccunajvbadimfrmo.supabase.co/rest/v1/rpc/cestas_importar_base'
PUB = 'sb_publishable_LTPCeZ-Kj1BpI2KdssCGMQ_gH3AMEdX'
def cod(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = str(v).strip()
    return s if s not in ('0', 'None') else ''
def main(caminho, mtime_ms):
    chave = os.environ.get('CESTAS_CHAVE', '')
    if len(chave) < 30: sys.exit('falta a CESTAS_CHAVE')
    ws = openpyxl.load_workbook(caminho, read_only=True).active
    linhas, cab = [], None
    for r in ws.iter_rows(values_only=True):
        if cab is None:
            cab = [str(c or '').replace('_x000D_', '').replace('\n', ' ').split() for c in r]
            cab = [' '.join(c) for c in cab]
            ix = lambda nome: cab.index(nome)
            iS, iD, iN, iB, iP, iG = ix('Código (SKU)'), ix('Descrição (SKU)'), ix('Não Vender'), ix('Código Barras'), ix('Preço Venda'), ix('Código GTIN')
            continue
        sku = cod(r[iS])
        if not sku: continue
        if str(r[iN] or '').strip().upper() in ('T', 'TRUE'): continue
        try: preco = round(float(r[iP] or 0), 2)
        except Exception: continue
        if preco <= 0: continue
        cods = sorted({c for c in (cod(r[iB]), cod(r[iG])) if c and c != sku})
        linhas.append([sku, str(r[iD] or '').strip(), preco, cods])
    if len(linhas) < 1000: sys.exit('relatório parece incompleto: %d produtos' % len(linhas))
    lote = int(time.time())
    em = time.strftime('%Y-%m-%dT%H:%M:%S+00:00', time.gmtime(int(mtime_ms) / 1000)) if mtime_ms else None
    for i in range(0, len(linhas), 1500):
        corpo = json.dumps({'chave': chave, 'linhas': linhas[i:i + 1500], 'lote': lote, 'arquivo_em': em, 'fim': i + 1500 >= len(linhas)}).encode()
        req = urllib.request.Request(URL, data=corpo, headers={'apikey': PUB, 'Authorization': 'Bearer ' + PUB, 'Content-Type': 'application/json'})
        try:
            with urllib.request.urlopen(req, timeout=120) as resp: resp.read()
        except urllib.error.HTTPError as e:
            sys.exit('erro ao gravar a base: %s %s' % (e.code, e.read()[:300].decode('utf-8', 'replace')))
    print('Base das cestas renovada: %d produtos (arquivo de %s).' % (len(linhas), em))
if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
