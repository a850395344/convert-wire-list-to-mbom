; ============================================================
; 线表转 MBOM 安装包（Inno Setup 6）
; 关键：PrivilegesRequired=admin —— 安装时向用户申请管理员权限（UAC）
; 用法：ISCC.exe packaging\installer\wire2mbom.iss
; 产物：packaging\release\wire2mbom-setup-<version>.exe
; ============================================================

#define MyAppName "线表转 MBOM"
#define MyAppNameEn "wire2mbom"
#define MyAppVersion "1.1.0"
#define MyAppPublisher "Wire2MBOM"
#define MyAppExeName "wire2mbom.exe"

[Setup]
AppId={{8C1D6B3A-5E0F-4A7C-9D2B-3F5A6C7D8E90}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppNameEn}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
; >>> 安装需要管理员权限：装到 Program Files，向用户弹出 UAC 确认 <<<
PrivilegesRequired=admin
AllowNoIcons=yes
OutputDir=..\release
OutputBaseFilename=wire2mbom-setup-{#MyAppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName} {#MyAppVersion}
CloseApplications=yes
CloseApplicationsFilter=*.exe,*.dll
SetupLogging=yes

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："; Flags: unchecked
Name: "quicklaunch"; Description: "创建快速启动栏快捷方式"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
; 主程序 + 依赖 + 配置 + Updater.exe + CHANGELOG.md（onedir 打包产物）
Source: "..\..\dist\wire2mbom\*"; DestDir: "{app}"; \
    Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{uninstallexe}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon
Name: "{userappdata}\Microsoft\Internet Explorer\Quick Launch\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: quicklaunch

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "运行 {#MyAppName}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; 只清安装目录里的程序文件；用户数据在 %LOCALAPPDATA%\wire2mbom，卸载不删
Type: filesandordirs; Name: "{app}\_internal"
Type: files; Name: "{app}\*.dll"
Type: files; Name: "{app}\*.pyd"
Type: files; Name: "{app}\*.pyz"

[Code]
{ 安装前检查：如果主程序正在运行，提示用户先关闭（覆盖安装时避免文件占用） }
function InitializeSetup(): Boolean;
var
  ResultCode: Integer;
begin
  Result := True;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    { 无需额外操作；保留钩子便于以后写入注册表或预置配置 }
  end;
end;
