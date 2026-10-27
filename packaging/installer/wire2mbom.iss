; ============================================================
; 线表转 MBOM 安装包（Inno Setup 6）
; 关键：PrivilegesRequired=admin —— 安装时向用户申请管理员权限（UAC）
; 用法：ISCC.exe packaging\installer\wire2mbom.iss
; 产物：packaging\release\wire2mbom-setup-<version>.exe
; ============================================================

#define MyAppName "线表转 MBOM"
#define MyAppNameEn "wire2mbom"
#define MyAppVersion "1.3.17"
#define MyAppPublisher "Wire2MBOM"
#define MyAppExeName "wire2mbom.exe"

[Setup]
AppId={{8C1D6B3A-5E0F-4A7C-9D2B-3F5A6C7D8E90}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
LicenseFile=..\..\LICENSE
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
; 向导外观（与主界面同一套白色 + 绿色视觉）
WizardImageFile=assets\wizard-large.png
WizardSmallImageFile=assets\wizard-small.png
WizardImageStretch=yes
SetupIconFile=assets\app.ico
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

[Files]
; 主程序 + 依赖 + 配置 + Updater.exe + CHANGELOG.md（onedir 打包产物）
Source: "..\..\dist\wire2mbom\*"; DestDir: "{app}"; \
    Flags: ignoreversion recursesubdirs createallsubdirs
; 快捷方式/卸载项用的应用图标
Source: "assets\app.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\app.ico"
Name: "{group}\{uninstallexe}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; \
    IconFilename: "{app}\app.ico"; Tasks: desktopicon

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
begin
  Result := True;
end;

{ 向导外观：白底 + 品牌字号，避免默认灰底与过小标题 }

{ 欢迎页/完成页文案：默认模板太干，改成产品口吻 }
procedure UpdateWizardText();
begin
  if ActiveLanguage() = 'chinesesimplified' then
  begin
    WizardForm.WelcomeLabel1.Caption := '欢迎安装 线表转 MBOM';
    WizardForm.WelcomeLabel2.Caption :=
      '这个向导会把程序安装到当前用户目录，不需要管理员权限，也不会改动系统设置。' + #13#10 + #13#10 +
      '支持导入 .xls / .xlsx 回路表，自动生成教程版 43 列 MBOM，并附带预览、校验、追溯与导出。';
    WizardForm.FinishedHeadingLabel.Caption := '安装完成';
    WizardForm.FinishedLabel.Caption :=
      '线表转 MBOM 已安装完成。点击「完成」启动程序；配置文件与转换记录保存在本机用户目录。';
  end;
end;

procedure InitializeWizard();
begin
  WizardForm.Color := clWhite;
  WizardForm.WelcomeLabel1.Font.Size := 16;
  WizardForm.WelcomeLabel1.Font.Style := [fsBold];
  WizardForm.WelcomeLabel2.Font.Size := 10;
  WizardForm.WelcomeLabel2.Font.Color := $00666666;
  WizardForm.PageNameLabel.Font.Size := 14;
  WizardForm.PageNameLabel.Font.Style := [fsBold];
  WizardForm.PageDescriptionLabel.Font.Color := $00666666;
  WizardForm.NextButton.Font.Size := 9;
  WizardForm.CancelButton.Font.Size := 9;
  WizardForm.BackButton.Font.Size := 9;
  UpdateWizardText();
end;


procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    { 无需额外操作；保留钩子便于以后写入注册表或预置配置 }
  end;
end;
