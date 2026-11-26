; Inno Setup 6 script — parallel installer for ITGC SAP HANA APP
; Builds Setup that installs the PyInstaller onedir package to Local AppData
; (writable data/ next to the EXE; no admin required).
;
; Compile from project root via scripts\build_installer.ps1
; or: ISCC.exe scripts\ITGC_SAP_APP.iss

#define MyAppName "ITGC SAP HANA APP"
#define MyAppVersion "1.1.0"
#define MyAppPublisher "Ayalon"
#define MyAppExeName "ITGC_SAP_APP.exe"
; Fixed AppId for upgrades (do not change between releases)
#define MyAppId "{{E7B4C9A2-5F1D-4A8E-9C3B-7D2E6F8A1B0C}}"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL=https://github.com/HaimMeiriEZ/ITGC_SAP_HANA_APP
DefaultDirName={localappdata}\ITGC_SAP_APP
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename=ITGC_SAP_APP_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExeName}
CloseApplications=yes
UsePreviousAppDir=yes
; Source paths are relative to this .iss file (scripts\)
SourceDir=.

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional icons:"; Flags: unchecked

[Files]
; Application binaries (overwrite on upgrade)
Source: "..\dist\ITGC_SAP_APP\ITGC_SAP_APP.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\dist\ITGC_SAP_APP\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs

; Seed knowledge_base — do not overwrite client edits on upgrade
Source: "..\dist\ITGC_SAP_APP\data\knowledge_base\*"; DestDir: "{app}\data\knowledge_base"; Flags: onlyifdoesntexist recursesubdirs createallsubdirs

; Client audit settings seed — only on first install
Source: "..\dist\ITGC_SAP_APP\data\output\system_settings.json"; DestDir: "{app}\data\output"; Flags: onlyifdoesntexist skipifsourcedoesntexist

[Dirs]
Name: "{app}\data\input"
Name: "{app}\data\output"
Name: "{app}\data\evidence"
Name: "{app}\data\compensating_controls"
Name: "{app}\data\knowledge_base"
Name: "{app}\data\logs"
Name: "{app}\data\job_history"
Name: "{app}\data\config"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Uninstall {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch {#MyAppName}"; Flags: nowait postinstall skipifsilent
