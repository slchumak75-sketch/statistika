; Не менять AppId и папку профиля между версиями: Setup обновляет установленную программу.
#ifndef AppVersion
  #error "Pass /DAppVersion=x.y.z to ISCC."
#endif
#ifndef AppBinary
  #define AppBinary "..\dist\Statistika.exe"
#endif

[Setup]
AppId=Statistika.slchumak75-sketch
AppName=Statistika
AppVersion={#AppVersion}
AppVerName=Statistika {#AppVersion}
AppPublisher=Statistika
AppPublisherURL=https://github.com/slchumak75-sketch/statistika
AppUpdatesURL=https://github.com/slchumak75-sketch/statistika/releases/latest
VersionInfoVersion={#AppVersion}
DefaultDirName={localappdata}\Programs\Statistika
DefaultGroupName=Statistika
DisableProgramGroupPage=yes
DisableDirPage=auto
UsePreviousAppDir=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64os
ArchitecturesInstallIn64BitMode=x64os
MinVersion=10.0
CloseApplications=yes
RestartApplications=no
UninstallDisplayIcon={app}\Statistika.exe
OutputDir=..\dist
OutputBaseFilename=Statistika-Setup-x64
WizardStyle=modern
Compression=lzma2
SolidCompression=yes

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; Программа и пользовательские данные находятся в разных папках. Профиль Setup не трогает.
Source: "{#AppBinary}"; DestDir: "{app}"; DestName: "Statistika.exe"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\Statistika\Statistika"; Filename: "{app}\Statistika.exe"; WorkingDir: "{app}"
Name: "{userdesktop}\Statistika"; Filename: "{app}\Statistika.exe"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\Statistika.exe"; Description: "{cm:LaunchProgram,Statistika}"; Flags: nowait postinstall skipifsilent
