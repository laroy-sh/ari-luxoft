; Inno Setup script of the "ARI Luxoft" installer for Windows.
; It is compiled by tools/New-ARIWindowsApp.ps1, which passes the four values below on the command line.
;
; The installer copies the module and the guided run into one folder and adds a Start menu entry. By default it
; installs for the current user without administrator rights; the first page offers an installation for all
; users instead. It does not install PowerShell 7 or the Az modules, and it does not change PATH.

#ifndef AppVersion
  #error AppVersion is not defined. Build the installer with tools/New-ARIWindowsApp.ps1.
#endif
#ifndef NumericVersion
  #error NumericVersion is not defined.
#endif
#ifndef SourceDir
  #error SourceDir is not defined.
#endif
#ifndef OutputDir
  #error OutputDir is not defined.
#endif

[Setup]
AppId={{4ED9B7D9-1445-4252-98A2-260337F8F42F}
AppName=ARI Luxoft
AppVersion={#AppVersion}
AppVerName=ARI Luxoft {#AppVersion}
AppPublisher=Laroy Shtotland
AppPublisherURL=https://github.com/laroy-sh/ari-luxoft
VersionInfoVersion={#NumericVersion}
VersionInfoDescription=ARI Luxoft setup
DefaultDirName={autopf}\ARI Luxoft
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesInstallIn64BitMode=x64compatible
LicenseFile={#SourceDir}\LICENSE
OutputDir={#OutputDir}
OutputBaseFilename=ARI-Luxoft-{#AppVersion}-setup
SetupIconFile={#SourceDir}\app\windows\AppIcon.ico
UninstallDisplayIcon={app}\app\windows\AppIcon.ico
UninstallDisplayName=ARI Luxoft {#AppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\ARI Luxoft"; Filename: "{app}\app\windows\ari-luxoft-window.cmd"; IconFilename: "{app}\app\windows\AppIcon.ico"; Comment: "Guided run of Azure Resource Inventory, Luxoft fork"
Name: "{autodesktop}\ARI Luxoft"; Filename: "{app}\app\windows\ari-luxoft-window.cmd"; IconFilename: "{app}\app\windows\AppIcon.ico"; Tasks: desktopicon
