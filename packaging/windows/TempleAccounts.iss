; Inno Setup script: wraps the PyInstaller onedir folder into one TempleAccounts-Setup.exe.
; Build: ISCC /DAppVersion=1.0.0 /DSourceDir=dist\TempleAccounts /DOutName=TempleAccounts-Setup packaging\windows\TempleAccounts.iss
; Same AppId as every earlier build, so running this over an installed copy upgrades it in place (no second copy).
; Installs to Program Files (read-only), so the app keeps its data in Documents\Temple Accounts, same as the Store build.
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
#ifndef SourceDir
  #define SourceDir "..\..\dist\TempleAccounts"
#endif
#ifndef OutName
  #define OutName "TempleAccounts-Setup"
#endif

[Setup]
AppId={{6E1B5B7A-3C41-4C8E-9F0A-7A2D5E4B1C90}
AppName=Temple Accounts
AppVersion={#AppVersion}
AppPublisher=Vishnu Balachandran
AppPublisherURL=https://www.vishnubalachandran.com/software/temple-accounts-billing
DefaultDirName={autopf}\Temple Accounts
DefaultGroupName=Temple Accounts
DisableProgramGroupPage=yes
UninstallDisplayIcon={app}\TempleAccounts.exe
OutputDir=..\..\dist
OutputBaseFilename={#OutName}
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=admin
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
CloseApplications=yes
CloseApplicationsFilter=TempleAccounts.exe
RestartApplications=no
UsePreviousAppDir=yes
UsePreviousTasks=yes

[InstallDelete]
; Installing over an older version replaces it: clear the old runtime first so no stale files remain.
; The user's books live in Documents\Temple Accounts, never here, so they are untouched.
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{group}\Temple Accounts"; Filename: "{app}\TempleAccounts.exe"
Name: "{autodesktop}\Temple Accounts"; Filename: "{app}\TempleAccounts.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; Flags: unchecked

[Run]
Filename: "{app}\TempleAccounts.exe"; Description: "Open Temple Accounts"; Flags: nowait postinstall skipifsilent
