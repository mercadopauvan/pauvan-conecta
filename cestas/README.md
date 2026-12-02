# Cestas Natalinas (módulo da gestão) — 02/12/2026

Página: https://mercadopauvan.github.io/pauvan-conecta/cestas/ (botão no Conecta só para Celio, Ana Paula e Amanda).
Prévia com dados de exemplo: `cestas/?demo`.

- Função Supabase `cestas` (`supabase/cestas/index.ts`), esquema `cestas` no projeto Pauvan:
  `produtos`, `codigos` (código de barras/GTIN/SKU → SKU), `base` (data do relatório), `cestas` (itens em jsonb, status montada → cadastrada → etiqueta, sku_plenus), `config` (gestao, CHAVE), `sessoes`.
- PIN: o mesmo do App Pauvan (ação conectaPin). Quem já entrou no Conecta entra direto.
- Preço de cada item = preço de venda da base na hora de FINALIZAR; total = soma exata.
- Base de produtos: `cestas/ferramentas/importar_base.py` lê o "cadastros ativos.xlsx" (BD do Drive) e grava no Supabase (variável CESTAS_CHAVE). Roda junto com a rotina que atualiza os cadastros ativos.
- Etiquetas: `cestas/ferramentas/etiqueta.py` (1/8 de A4, 8 por folha, Code128 do SKU).
- Para mudar quem acessa: tabela `cestas.config`, chave `gestao` (e a lista CESTAS_GESTAO no index.html do Conecta).
