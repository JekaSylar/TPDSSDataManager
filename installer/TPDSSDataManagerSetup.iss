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
; Після встановлення Провідник оновлює кеш значків — інакше ярлики можуть показувати старий значок
ChangesAssociations=yes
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
; Ярлик на робочому столі створюємо за замовчуванням: ярлик першої версії вказував на старий exe зі старим значком
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\bin\Release\net10.0-windows\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
; Окремий файл значка для ярликів: новий шлях, тож Windows не підставить старий значок зі свого кешу
Source: "..\assets\img\logo.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\logo.ico"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\logo.ico"; Tasks: desktopicon

[Run]
; Оновлюємо кеш значків Windows — інакше ярлики, створені вручну чи закріплені на панелі завдань, показують старий значок
Filename: "{sys}\ie4uinit.exe"; Parameters: "-show"; Flags: runhidden waituntilterminated skipifdoesntexist
; Звичайне встановлення: галочка «Запустити програму» в кінці
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
; Оновлення з програми (тихий режим): одразу запускаємо нову версію.
; runasoriginaluser — від імені звичайного користувача, а не адміністратора: інакше в програму
; не вдасться перетягнути файли з Провідника
Filename: "{app}\{#MyAppExeName}"; Flags: nowait runasoriginaluser; Check: WizardSilent
