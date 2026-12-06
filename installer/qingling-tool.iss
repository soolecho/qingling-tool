; ============================================================================
;  装机清零通报工具 — Inno Setup 打包脚本
;
;  用法：
;    "C:\Users\<你>\AppData\Local\Programs\Inno Setup 6\ISCC.exe" installer\qingling-tool.iss
;    或者直接双击 installer\make_installer.bat
;
;  产物：installer\output\qingling-tool-setup-<版本>.exe
;
;  关键点：
;    1. 默认装到 {localappdata}\Programs\AutoSend，**不需要管理员权限**。
;       因为程序把 tasks\、logs\、app_settings.json 写在 exe 旁边，
;       装到 Program Files 下普通用户没有写权限，定时任务会失败。
;    2. 卸载不会删 tasks\ 和 app_settings.json（用户的配置和密钥），
;       只清 logs\ 和 __pycache__ 这类垃圾。
; ============================================================================

#define MyAppName "自动推送 by春风予Lu"
#define MyAppVersion "1.0.14"
#define MyAppPublisher "综调支撑"
#define MyAppExeName "自动推送.exe"
#define MyAppId "{{9E4A7C31-5B2D-4F86-9C3A-7D1E8B25A604}"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
VersionInfoVersion={#MyAppVersion}
VersionInfoDescription={#MyAppName} 安装程序
VersionInfoProductName={#MyAppName}
DefaultDirName={localappdata}\Programs\AutoSend
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
; 不需要管理员：装到用户目录，程序能往自己目录里写任务和日志
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=output
OutputBaseFilename=auto-push-setup-{#MyAppVersion}
SetupIconFile=..\assets\qingling.ico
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
; 安装包本身也带版本信息，属性里能看
MinVersion=10.0

[Languages]
Name: "chinesesimplified"; MessagesFile: "ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务:"
Name: "autostart"; Description: "开机自动启动(定时任务靠它在后台跑)"; GroupDescription: "附加任务:"

[InstallDelete]
; 老版本的主程序叫 qingling-tool.exe，改名成「自动推送.exe」后要把它清掉，
; 否则升级安装后安装目录里会并排躺着两个程序，用户不知道该点哪个
Type: files; Name: "{app}\qingling-tool.exe"
; 任务的双击启动器（tasks\*.cmd）里写死了上一版 exe 的完整路径，改名后会失效。
; 删掉即可：程序一启动 task_store.ensure_launchers() 会按当前 exe 重建，
; 任务配置本身（*.task.json）不动
Type: files; Name: "{app}\tasks\*.cmd"

[Files]
; Nuitka 的 standalone 产物：exe + 依赖库 + assets\qingling-icon.png
; Excludes: 本地 --check-env / 试跑会在 .dist 里留下运行产物，这些属于"用户数据"，
; 绝不能打进安装包（否则装完自带别人的空任务和日志）
Source: "..\dist\main.dist\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Excludes: "tasks\*,logs\*,__pycache__\*,环境自检.txt,app_settings.json"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\选择任务…"; Filename: "{app}\{#MyAppExeName}"; Parameters: "--pick"
Name: "{group}\环境自检"; Filename: "{app}\{#MyAppExeName}"; Parameters: "--check-env"
Name: "{group}\打开安装目录"; Filename: "{app}"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon
Name: "{userstartup}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: autostart

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "立即启动 {#MyAppName}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; 只清运行产物，不动用户的 tasks\ 和 app_settings.json
Type: filesandordirs; Name: "{app}\logs"
Type: filesandordirs; Name: "{app}\__pycache__"
Type: files; Name: "{app}\环境自检.txt"

[Code]
{ ─────────────────────────────────────────────────────────────────────────
  覆盖安装前先把后台那个关掉。

  为什么需要：「✕ 关窗」默认是「收进托盘」，定时任务继续跑；用户以为退出了，
  进程其实还在，还占着 自动推送.exe，Restart Manager 就弹「程序正在运行，
  请关闭后重试」。用户去托盘找也不一定找得到，只能干瞪眼。

  这里两步：
    1) 调 `自动推送.exe --quit`，走单实例管道让它自己退（会正常保存配置）；
    2) 还在的话说明是老版本（不认 --quit）或者卡在对话框里 —— 问一句再强杀。
  静默安装（/SILENT）时确认框自动选「是」。
  ───────────────────────────────────────────────────────────────────────── }

const
  APP_EXE = '{#MyAppExeName}';

function AppRunning(): Boolean;
var
  RC: Integer;
begin
  { find 命中 → 退出码 0。检测本身失败时按「没在跑」处理，后面还有
    Restart Manager 兜底，不会更糟。 }
  RC := 1;
  Exec(ExpandConstant('{cmd}'),
       '/C tasklist /NH /FI "IMAGENAME eq ' + APP_EXE + '" | find /I "' +
       APP_EXE + '" >NUL',
       '', SW_HIDE, ewWaitUntilTerminated, RC);
  Result := (RC = 0);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  RC: Integer;
  ExePath: String;
begin
  Result := '';
  NeedsRestart := False;
  ExePath := ExpandConstant('{app}\' + APP_EXE);
  if not AppRunning() then
    Exit;

  { 1) 温和：通知它退出（新版支持 --quit，会保存配置再走） }
  if FileExists(ExePath) then
  begin
    Exec(ExePath, '--quit', '', SW_HIDE, ewWaitUntilTerminated, RC);
    Sleep(2500);
  end;
  if not AppRunning() then
    Exit;

  { 2) 还在：多半是老版本，或者卡在某个对话框里 }
  if SuppressibleMsgBox(
       '程序还在后台运行（可能收在右下角的托盘里）。' + #13#10 + #13#10 +
       '继续安装会强制关掉它：正在跑的生成 / 上传会被中断，' + #13#10 +
       '界面上还没保存的改动会丢失。' + #13#10 + #13#10 +
       '现在强制关闭并继续安装吗？',
       mbConfirmation, MB_YESNO, IDYES) <> IDYES then
  begin
    Result := '安装已取消。请先右键右下角托盘图标 → 「退出」，再重新运行安装程序。';
    Exit;
  end;

  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /T /IM ' + APP_EXE,
       '', SW_HIDE, ewWaitUntilTerminated, RC);
  Sleep(1200);
  if AppRunning() then
    Result := '无法关闭后台程序（任务管理器里结束「' + APP_EXE +
              '」后再试）。';
end;
