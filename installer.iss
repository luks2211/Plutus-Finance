; Inno Setup script - creates SmartAccountingSetup.exe (a proper Windows installer)
[Setup]
AppName=Smart Accounting
AppVersion=1.0
AppPublisher=IT215 Project Group
DefaultDirName={autopf}\Smart Accounting
DefaultGroupName=Smart Accounting
OutputDir=installer
OutputBaseFilename=SmartAccountingSetup
SetupIconFile=SmartAccounting.ico
UninstallDisplayIcon={app}\SmartAccounting.exe
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"

[Files]
Source: "dist\SmartAccounting.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Smart Accounting"; Filename: "{app}\SmartAccounting.exe"
Name: "{autodesktop}\Smart Accounting"; Filename: "{app}\SmartAccounting.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\SmartAccounting.exe"; Description: "Launch Smart Accounting"; Flags: nowait postinstall skipifsilent
