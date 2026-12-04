# Instalar, atualizar e proteger os dados

## Onde ficam os dados

O banco fica em `%USERPROFILE%\.comparador_precos.db`, fora da pasta de instalação. Instalar uma nova versão do executável não apaga produtos, fornecedores, cotações ou configurações.

O app cria uma cópia de segurança ao abrir e ao fechar. As 14 cópias automáticas mais recentes ficam em `%USERPROFILE%\comparador_precos_backups`. Antes de uma atualização importante, também é recomendável usar **Ferramentas → Exportar backup** e guardar o arquivo em outro local.

## Gerar o executável

Abra PowerShell ou Git Bash na pasta que contém `app.py` e rode:

```bash
python -m pip install --upgrade customtkinter pandas openpyxl pillow pyinstaller
python -m PyInstaller --clean --noconfirm --onefile --windowed --name ComparadorEditavel app.py
```

O executável será criado em `dist/ComparadorEditavel.exe`.

## Criar o instalador do Windows

1. Instale o **Inno Setup** no computador usado para empacotar.
2. Gere o executável pelo passo anterior.
3. Antes de uma nova versão, atualize `MyAppVersion` no início de `ComparadorInstalador.iss`.
4. Abra `ComparadorInstalador.iss` no Inno Setup e escolha **Build → Compile**.
5. O instalador será salvo em `dist_instalador/Instalador_ComparadorEditavel.exe`.

O instalador cria atalhos no Menu Iniciar e, se selecionado, na Área de Trabalho. Para atualizar, feche o app e execute o novo instalador. Mantenha o mesmo `AppId` e a pasta de instalação sugerida; os dados ficam no perfil do usuário e permanecem separados do executável.

## Atualizar sem instalador

1. Feche o Comparador.
2. Em **Ferramentas**, clique em **Exportar backup** e salve uma cópia fora da pasta `dist`.
3. Substitua o executável antigo pelo novo `dist/ComparadorEditavel.exe`.
4. Abra o app e confira os dados.

## Restaurar dados

Abra **Ferramentas → Restaurar backup** e selecione um arquivo `.db` válido. O app guarda uma cópia do banco atual antes de restaurar e será fechado para carregar os dados restaurados ao abrir novamente.

## Instalar dependências de empacotamento

Na pasta do projeto, crie um ambiente virtual, ative-o e instale os pacotes declarados:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements-build.txt
```

As dependências normais do aplicativo estão em `requirements.txt`; o arquivo de build acrescenta o PyInstaller.
