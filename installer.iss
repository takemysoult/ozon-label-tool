#define MyAppVersion "1.1"

[Setup]
AppName=Ozon Label Tool
AppVersion={#MyAppVersion}
DefaultDirName={pf}\Ozon Label Tool
DefaultGroupName=Ozon Label Tool
OutputDir=dist
OutputBaseFilename=OzonLabelToolSetup-{#MyAppVersion}
Compression=lzma
SolidCompression=yes
WizardStyle=modern
DisableStartupPrompt=yes
DisableProgramGroupPage=no
UninstallDisplayIcon={app}\app.exe
CreateUninstallRegKey=yes
UninstallDisplayName=Ozon Label Tool

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\\Russian.isl"

[Tasks]
Name: "desktopicon"; Description: "Создать значок на рабочем столе"; GroupDescription: "Дополнительные значки:"; Flags: unchecked

[Files]
Source: "dist\\app.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Ozon Label Tool"; Filename: "{app}\app.exe"
Name: "{commondesktop}\Ozon Label Tool"; Filename: "{app}\app.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\app.exe"; Description: "Запустить Ozon Label Tool"; Flags: nowait postinstall skipifsilent
