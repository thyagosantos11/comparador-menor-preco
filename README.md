# Comparador de Menor Preço

Aplicativo desktop em português para montar pedidos, receber cotações de fornecedores e comparar preços de compra. O projeto usa Python, CustomTkinter e SQLite.

## Funcionalidades

- Catálogo de produtos com busca sem distinção de maiúsculas ou acentos, categorias e preços de venda.
- Pedido com rascunho salvo localmente e modelos de listas recorrentes.
- Importação de cotações preenchidas por fornecedores, mantendo histórico de preços.
- Comparação dos fornecedores participantes, com menor preço, vencedor, margem e economia potencial.
- Geração de planilhas de cotação e pedidos separados por fornecedor.
- Histórico visual de preços e resumo/ranking dos fornecedores.
- Edição de dados na grade interna, configuração da margem mínima e backup/restauração do banco.
- Preparação de mensagem para WhatsApp. O arquivo Excel precisa ser anexado manualmente na conversa.

## Requisitos

- Windows 10 ou posterior para a interface desktop.
- Python 3.10 ou posterior para executar o código-fonte.
- Inno Setup para compilar o instalador do Windows.

## Executar o código-fonte

```powershell
git clone https://github.com/thyagosantos11/comparador-menor-preco.git
cd comparador-menor-preco
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python app.py
```

Se a ativação do ambiente virtual for bloqueada pelo PowerShell:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

## Gerar o executável e o instalador

```powershell
python -m pip install -r requirements-build.txt
python -m PyInstaller --clean --noconfirm --onefile --windowed --name ComparadorEditavel app.py
```

O executável será criado em `dist/ComparadorEditavel.exe`. Para gerar o instalador, abra `ComparadorInstalador.iss` no Inno Setup. Veja [COMO_EMPACOTAR.md](COMO_EMPACOTAR.md) para detalhes de instalação e atualização.

## Estrutura do projeto

```text
app.py                     Ponto de entrada
constants.py               Tema e constantes compartilhadas
core/
  comparador.py            Leitura e comparação de preços
  exportador.py            Geração de planilhas Excel
database/
  db.py                    SQLite, migrações e backups
ui/
  app_window.py            Janela principal e composição das abas
  aba_pedido.py             Pedido e catálogo
  aba_comparacao.py        Importação e comparação de cotações
  aba_planilhas.py         Planilha interna e edição de células
  aba_historico.py         Histórico de preços
  aba_fornecedores.py      Cadastro e ranking de fornecedores
  aba_ferramentas.py       Configurações e backups
  aba_relatorio.py         Fluxo legado de relatório
```

As classes de interface por aba são mixins compostos por `AppWindow`, para compartilhar o estado do pedido e manter cada fluxo em seu próprio módulo.

## Dados locais

O banco SQLite é salvo no perfil do usuário como `%USERPROFILE%\.comparador_precos.db`, fora da pasta do aplicativo. As cópias automáticas ficam em `%USERPROFILE%\comparador_precos_backups`. O `.gitignore` exclui bancos locais, planilhas comerciais e resultados gerados.

## Licença

O repositório é público para consulta. O código permanece todos os direitos reservados; não há uma licença aberta de reutilização definida.
