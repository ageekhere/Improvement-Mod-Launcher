#define AppName "Improvement Mod Launcher"
#define Exe AppName + ".exe"
#define Binary "target\release\improvement-mod-launcher.exe"
#define Version GetStringFileInfo(Binary, "ProductVersion")
[Setup]
AppId=ImprovementModLauncher
AppName={#AppName}
AppVersion={#Version}
AppPublisher=ageekhere
AppPublisherURL=https://github.com/ageekhere/Improvement-Mod-Launcher
DefaultDirName={localappdata}\Programs\{#AppName}
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
OutputDir=.
OutputBaseFilename=Improvement.Mod.Launcher.Setup
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\{#Exe}
Uninstallable=not IsPortable
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
DisableProgramGroupPage=yes
CloseApplicationsFilter={#Exe}
RestartApplications=no
VersionInfoVersion={#GetFileVersion(Binary)}
VersionInfoProductTextVersion={#Version}

[Tasks]
Name: desktopicon; Description: "Create a desktop shortcut"; Flags: unchecked

[Files]
Source: "{#Binary}"; DestName: "{#Exe}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\{#AppName}"; Filename: "{app}\{#Exe}"; WorkingDir: "{app}"; Check: not IsPortable
Name: "{userdesktop}\{#AppName}"; Filename: "{app}\{#Exe}"; WorkingDir: "{app}"; Tasks: desktopicon; Check: not IsPortable

[Run]
Filename: "{app}\{#Exe}"; WorkingDir: "{app}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent

[Code]
function IsPortable: Boolean;
begin
  Result := ExpandConstant('{param:IMLPORTABLE|0}') = '1';
end;

