; Excel提出前点検工房 (無料版) Inno Setup スクリプト
; 先に build.ps1 で publish\ を作ってから、このファイルをコンパイルする。
; 動作には .NET 10 Desktop Runtime (x64) が必要。

#define MyAppName "Excel提出前点検工房 (無料版)"
#define MyAppVersion "1.0.0"
#define MyAppExeName "ExcelTeishutsuTenkenKoubou.exe"
#define MyAppPublisher "oogamiyuta"

[Setup]
AppId={{4A1625B2-8BDF-4BA1-AF6B-337263093176}}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\ExcelTeishutsuTenkenKoubou
DefaultGroupName={#MyAppName}
OutputBaseFilename=ExcelTeishutsuTenkenKoubou-Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "japanese"; MessagesFile: "compiler:Languages\Japanese.isl"

[Tasks]
Name: "desktopicon"; Description: "デスクトップにアイコンを作成する"; GroupDescription: "追加タスク:"

[Files]
Source: "..\publish\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\THIRD_PARTY_NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{#MyAppName} を起動する"; Flags: nowait postinstall skipifsilent
