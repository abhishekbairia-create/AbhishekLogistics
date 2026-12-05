
; Abhishek Logistics Windows Installer
#define MyAppName "Abhishek Logistics"
#define MyAppVersion "1.1.0"
#define MyAppExeName "AbhishekLogistics.exe"

[Setup]
AppId={{A91F5C39-7C1E-4F0D-9E91-AB1234567890}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=Abhishek Logistics
DefaultDirName={autopf}\Abhishek Logistics
DefaultGroupName=Abhishek Logistics
UninstallDisplayIcon={app}\{#MyAppExeName}
OutputDir=Output
OutputBaseFilename=AbhishekLogistics-Setup
ArchitecturesInstallIn64BitMode=x64
ArchitecturesAllowed=x64
PrivilegesRequired=admin
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional icons:"

[Files]
Source: "bin\Release\net8.0-windows\win-x64\publish\AbhishekLogistics.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\net8.0-windows\win-x64\publish\Assets\*"; DestDir: "{app}\Assets"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Abhishek Logistics"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\Abhishek Logistics"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch Abhishek Logistics"; Flags: postinstall nowait skipifsilent
