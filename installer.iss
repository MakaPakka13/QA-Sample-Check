; Inno Setup Script – QA Sample Check
; Aby zbudować instalator: otwórz ten plik w Inno Setup Compiler i kliknij Build → Compile (F9)
; Inno Setup pobierz bezpłatnie ze strony: https://jrsoftware.org/isinfo.php

#define AppName      "QA Sample Check"
#define AppVersion   "1.0"
#define AppPublisher "QA Team"
#define AppExeName   "QASampleCheck.exe"
#define SourceDir    "dist\QASampleCheck"

[Setup]
AppId={{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
AppPublisherURL=
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
AllowNoIcons=yes
; Plik wyjściowy – gotowy instalator Setup.exe
OutputDir=installer_output
OutputBaseFilename=QASampleCheck_Setup
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
; Wymagania – Windows 10 lub nowszy (64-bit)
MinVersion=10.0.17763
ArchitecturesInstallIn64BitMode=x64compatible
; Ikona instalatora (odkomentuj jeśli masz plik .ico)
SetupIconFile=assets\icons\app.ico
UninstallDisplayName={#AppName}
UninstallDisplayIcon={app}\{#AppExeName}

[Languages]
Name: "polish"; MessagesFile: "compiler:Languages\Polish.isl"

[Tasks]
Name: "desktopicon"; Description: "Utwórz skrót na pulpicie"; GroupDescription: "Dodatkowe opcje:"; Flags: unchecked

[Files]
; Główny folder z plikami zbudowanymi przez PyInstaller
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
; Skrót w Menu Start
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExeName}"
; Skrót do deinstalacji w Menu Start
Name: "{group}\Odinstaluj {#AppName}"; Filename: "{uninstallexe}"
; Skrót na pulpicie (opcjonalny, zależny od Tasks)
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Run]
; Opcjonalne uruchomienie aplikacji po instalacji
Filename: "{app}\{#AppExeName}"; Description: "Uruchom {#AppName}"; Flags: nowait postinstall skipifsilent
