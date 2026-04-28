[Setup]
AppId={{8DCA2F21-0EC6-4690-BA9E-4CBE5DD2D890}}
AppName=본그릿톡
AppVersion=1.0.6
AppPublisher=주식회사 본웨이브
AppPublisherURL=https://vongreet.com
DefaultDirName={autopf}\vongreetalk
DefaultGroupName=본그릿톡
AllowNoIcons=yes
LicenseFile=
OutputDir=installer_output
OutputBaseFilename=vongreetalk_setup_1.0.6
SetupIconFile=assets\app.ico
Compression=lzma
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\vongreetalk.exe
CloseApplications=yes
RestartApplications=no
SetupMutex=vongreetalkSetupMutex

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면 바로가기 만들기"; GroupDescription: "추가 작업:"; Flags: unchecked

[Files]
Source: "dist\vongreetalk\vongreetalk.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\vongreetalk\config.json"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "dist\vongreetalk\sample_contacts.xlsx"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "dist\vongreetalk\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\본그릿톡"; Filename: "{app}\vongreetalk.exe"; IconFilename: "{app}\vongreetalk.exe"
Name: "{autodesktop}\본그릿톡"; Filename: "{app}\vongreetalk.exe"; Tasks: desktopicon; IconFilename: "{app}\vongreetalk.exe"

[Run]
Filename: "{app}\vongreetalk.exe"; Description: "본그릿톡 실행"; Flags: nowait postinstall skipifsilent






