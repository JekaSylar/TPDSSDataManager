; Інсталятор TPDSSDataManager (Inno Setup 7, сумісний з 6).
; Зазвичай збирається скриптом tools\publish-update.ps1, який передає версію з TPDSSDataManager.csproj:
;   ISCC.exe /DMyAppVersion=2.0.0 installer\TPDSSDataManagerSetup.iss

#define MyAppName "TPDSSDataManager"
#ifndef MyAppVersion
  #define MyAppVersion "2.0.0"
#endif
#define MyAppPublisher "ГУС у Донецькій області"
#define MyAppExeName "TPDSSDataManager.exe"

[Setup]
; AppId не змінювати — за ним інсталятор знаходить попередню версію для оновлення
AppId={{F125362B-3D12-4686-98CB-EFD1C7597968}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
VersionInfoVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
UninstallDisplayIcon={app}\{#MyAppExeName}
SetupIconFile=..\assets\img\logo.ico
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableProgramGroupPage=yes
CloseApplications=yes
RestartApplications=no
OutputDir=Output
OutputBaseFilename=TPDSSDataManagerSetup_{#MyAppVersion}
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "ukrainian"; MessagesFile: "compiler:Languages\Ukrainian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\bin\Release\net10.0-windows\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
; Звичайне встановлення: галочка «Запустити програму» в кінці
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
; Оновлення з програми (тихий режим): одразу запускаємо нову версію
Filename: "{app}\{#MyAppExeName}"; Flags: nowait; Check: WizardSilent
