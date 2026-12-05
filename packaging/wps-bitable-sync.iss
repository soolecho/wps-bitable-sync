; 多维表格同步助手 Inno Setup 脚本
; 由 packaging/build.ps1 传入 MyAppVersion / DistDir / MyIcon

#ifndef MyAppVersion
  #define MyAppVersion "1.0.0"
#endif
#ifndef DistDir
  #define DistDir "..\build\gui.dist"
#endif
#ifndef MyIcon
  #define MyIcon "..\build\app.ico"
#endif

[Setup]
AppId={{A3F5D9C2-7B41-4E8A-9C6D-2F1E8B7A5D30}
AppName=多维表格同步助手
AppVersion={#MyAppVersion}
AppPublisher=soolecho
AppPublisherURL=https://github.com/soolecho/wps-bitable-sync
AppSupportURL=https://github.com/soolecho/wps-bitable-sync
AppUpdatesURL=https://github.com/soolecho/wps-bitable-sync/releases
DefaultDirName={autopf}\WpsBitableSync
DefaultGroupName=多维表格同步助手
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\released
OutputBaseFilename=WpsBitableSync-Setup-{#MyAppVersion}
SetupIconFile={#MyIcon}
UninstallDisplayIcon={app}\WpsBitableSync.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "chs"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："
Name: "autostart"; Description: "开机自动启动（登录后最小化到托盘）"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
Source: "{#DistDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\多维表格同步助手"; Filename: "{app}\WpsBitableSync.exe"
Name: "{autodesktop}\多维表格同步助手"; Filename: "{app}\WpsBitableSync.exe"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "WpsBitableSync"; ValueData: """{app}\WpsBitableSync.exe"" --tray"; Flags: uninsdeletevalue; Tasks: autostart

[Run]
Filename: "{app}\WpsBitableSync.exe"; Description: "启动多维表格同步助手"; Flags: nowait postinstall skipifsilent
