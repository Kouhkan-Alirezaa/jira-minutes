[Setup]
AppId=JiraMinutes-Offline-1
AppName=Jira Minutes
AppVersion=1.0.0
DefaultDirName={localappdata}\Programs\JiraMinutes
DefaultGroupName=Jira Minutes
PrivilegesRequired=lowest
OutputDir=output
OutputBaseFilename=JiraMinutes-Setup-1.0.0
Compression=lzma2
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\JiraMinutes.exe
[Files]
Source: "..\dist\JiraMinutes\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
[Icons]
Name: "{group}\Jira Minutes"; Filename: "{app}\JiraMinutes.exe"
Name: "{autodesktop}\Jira Minutes"; Filename: "{app}\JiraMinutes.exe"; Tasks: desktopicon
[Tasks]
Name: desktopicon; Description: "Create desktop shortcut"; Flags: unchecked
[Run]
Filename: "{app}\JiraMinutes.exe"; Description: "Launch Jira Minutes"; Flags: nowait postinstall skipifsilent
