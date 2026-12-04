#define MyAppName "Comparador de Preços"
#define MyAppVersion "1.0.0"
#define MyAppExeName "ComparadorEditavel.exe"

[Setup]
AppId={{B9A1476F-AD7D-4D64-9E63-9B3A2F65C9E8}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=Comparador de Preços
DefaultDirName={localappdata}\Programs\Comparador de Preços
DefaultGroupName={#MyAppName}
OutputDir=dist_instalador
OutputBaseFilename=Instalador_ComparadorEditavel
PrivilegesRequired=lowest
WizardStyle=modern
CloseApplications=yes
RestartApplications=no
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2
SolidCompression=yes

[Tasks]
Name: "desktopicon"; Description: "Criar atalho na Área de Trabalho"; GroupDescription: "Atalhos:"; Flags: unchecked

[Files]
Source: "dist\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Abrir {#MyAppName}"; Flags: postinstall nowait skipifsilent
