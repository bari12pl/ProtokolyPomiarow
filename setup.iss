#ifndef Wersja
  #define Wersja "1.0"
#endif

[Setup]
AppId={{3DFF8A1E-5978-4D55-9A28-7131951658DF}
AppName=Protokoły Pomiarów
AppVersion={#Wersja}
AppPublisher=Grzegorz Warecki
DefaultDirName={localappdata}\Programs\ProtokolyPomiarow
DefaultGroupName=Protokoły Pomiarów
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=Protokoly_Pomiarow_Instalator
SetupIconFile=ikona.ico
UninstallDisplayIcon={app}\Protokoly_Pomiarow.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=force
RestartApplications=no

[Languages]
Name: "polish"; MessagesFile: "compiler:Languages\Polish.isl"

[Tasks]
Name: "desktopicon"; Description: "Utwórz skrót na pulpicie"; GroupDescription: "Skróty:"

[Files]
Source: "dist\Protokoly_Pomiarow\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Protokoły Pomiarów"; Filename: "{app}\Protokoly_Pomiarow.exe"
Name: "{autodesktop}\Protokoły Pomiarów"; Filename: "{app}\Protokoly_Pomiarow.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Protokoly_Pomiarow.exe"; Description: "Uruchom program"; Flags: nowait postinstall skipifsilent
Filename: "{app}\Protokoly_Pomiarow.exe"; Flags: nowait; Check: WizardSilent
