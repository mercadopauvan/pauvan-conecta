# Pauvan Conecta no Supabase (v13, 02/12/2026)

- Projeto Supabase **Pauvan** (`femgccunajvbadimfrmo`, São Paulo).
- Função `conecta` (`supabase/conecta/index.ts` + `shim.js`): roda o **servidor/Code.gs** sem mudanças nas regras, sobre o banco.
  O Code.gs fica na tabela `conecta.codigo` (nome `Code.gs`) — atualizar lá quando o Code.gs mudar.
- Dados: `conecta.linhas` (uma linha por linha de cada aba da planilha PAUVAN CONECTA, com os tipos), `conecta.props`, `conecta.estado` (versão).
- O PIN continua sendo conferido no App Pauvan (`conectaPin`); a resposta certa fica guardada 6 h em `conecta.pins` (sem guardar o PIN).
- A planilha PAUVAN CONECTA vira espelho (gatilho `supaEspelhar` a cada 5 min + logo depois de cada gravação pelo app).
  Edição de valor à mão na planilha vai para o banco (gatilho `supaEditou`); inserir/apagar linha à mão não vai.
- Voltar para o Apps Script: rodar `supaDesligar()` no editor e trocar o `API` do index.html de volta.
