# Changelog

## [1.1.0] - 2026-05-14

### Adicionado
- Aba "Montar Pedido" com cadastro persistente de produtos e fornecedores
- Coluna "Venda (R$)" no relatório comparativo
- Coluna "% Lucro" com destaque vermelho (< 20%) e verde (≥ 20%)

### Corrigido
- Fornecedor na última coluna da planilha era ignorado no resultado

---

## [1.0.0] - 2026-04-23

### Adicionado
- Versão inicial do comparador de menor preço
- Leitura de planilha RELAÇÃO DE COMPRA.xlsx
- Detecção automática de fornecedores pelas colunas
- Cálculo do menor preço por produto
- Geração de Excel formatado com destaque visual para menor preço
- Ranking de fornecedores no log de execução
- Barra de progresso durante o processamento
- Botão para abrir o arquivo gerado diretamente

## [1.1.0] - 2026-05-14
### Adicionado
- Aba "Montar Pedido" com cadastro persistente de produtos e fornecedores
- Coluna "Venda (R$)" no relatório comparativo
- Coluna "% Lucro" com destaque vermelho/verde por margem

### Corrigido
- Fornecedor na última coluna da planilha era ignorado no resultado

## [1.2.0] - 2026-05-23
### Alterado
- Refatoração completa: app.py dividido em módulos separados
  - `core/comparador.py` — lógica de leitura e cálculo
  - `core/exportador.py` — geração dos arquivos Excel
  - `database/db.py` — banco de dados SQLite
  - `ui/aba_pedido.py` — interface da aba de pedidos
  - `ui/aba_comparacao.py` — interface da aba de comparação
  - `ui/app_window.py` — janela principal
  - `constants.py` — cores e constantes compartilhadas
