; ============================================================================
;  终端流程查询 by春风予Lu — Inno Setup 打包脚本
;
;  用法：ISCC.exe orbit\installer\orbit.iss
;  产物：orbit\installer\output\terminal-orbit-setup-<版本>.exe
;
;  默认装到 {localappdata}\Programs\TerminalOrbit，**不需要管理员权限** ——
;  程序把 orbit.db / orbit_settings.json 写在 exe 旁边，装到 Program Files
;  普通用户没写权限。
;  卸载不动 orbit.db（用户的流程记录）和 orbit_settings.json。
;  登录会话与主软件「自动推送」共用（%LOCALAPPDATA%\Programs\AutoSend\site_sessions.json），
;  找不到主软件时用自己目录的 site_sessions.json。
; ============================================================================

#define MyAppName "终端流程查询 by春风予Lu"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "综调支撑"
#define MyAppExeName "终端流程查询.exe"
#define MyAppId "{{B7C2E4A1-9F3D-4C56-8E71-2A5D9C0F3B84}"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
VersionInfoVersion={#MyAppVersion}
VersionInfoDescription={#MyAppName} 安装程序
VersionInfoProductName={#MyAppName}
DefaultDirName={localappdata}\Programs\TerminalOrbit
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=output
OutputBaseFilename=terminal-orbit-setup-{#MyAppVersion}
SetupIconFile=..\assets\orbit.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes
RestartApplications=no
AllowNoIcons=yes
ShowLanguageDialog=no
MinVersion=10.0

[Languages]
Name: "chinesesimplified"; MessagesFile: "ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务:"

[Files]
Source: "..\dist\main.dist\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Excludes: "orbit.db,orbit.db-*,orbit_settings.json,site_sessions.json,环境自检.txt,logs\*,__pycache__\*"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\环境自检"; Filename: "{app}\{#MyAppExeName}"; Parameters: "--check-env"
Name: "{group}\打开安装目录"; Filename: "{app}"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "立即启动 {#MyAppName}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; 只清垃圾，不动 orbit.db（用户的流程记录）和 orbit_settings.json
Type: filesandordirs; Name: "{app}\__pycache__"
Type: files; Name: "{app}\环境自检.txt"
