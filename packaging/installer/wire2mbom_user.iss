#define MyAppName "线表转 MBOM"
#define MyAppNameEn "wire2mbom"
#define MyAppVersion "1.3.16"
#define MyAppPublisher "Wire2MBOM"
#define MyAppExeName "wire2mbom.exe"

[Setup]
AppId={{A7F3C2D1-9B4E-4C8A-8F61-2D5E7B9A0C34}
AppName=线表转 MBOM
AppVersion={#MyAppVersion}
LicenseFile=..\..\LICENSE
AppVerName={#MyAppName} {#MyAppVersion}（当前用户）
AppPublisher=Wire2MBOM
DefaultDirName={localappdata}\Programs\wire2mbom
DisableDirPage=no
DefaultGroupName=线表转 MBOM
DisableProgramGroupPage=yes
; 仅当前用户安装：不弹 UAC、不写 Program Files
PrivilegesRequired=lowest
AllowNoIcons=yes
OutputDir=..\release
OutputBaseFilename=wire2mbom-setup-{#MyAppVersion}-user
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
WizardImageFile=assets\wizard-large.png
WizardSmallImageFile=assets\wizard-small.png
WizardImageStretch=yes
SetupIconFile=assets\app.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName} {#MyAppVersion}（当前用户）
CloseApplications=yes
CloseApplicationsFilter=*.exe,*.dll
SetupLogging=yes
AppMutex=Wire2mbomMutex

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
Source: "..\..\dist\wire2mbom\*"; DestDir: "{app}"; \
    Flags: ignoreversion recursesubdirs createallsubdirs
Source: "assets\app.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\线表转 MBOM"; Filename: "{app}\wire2mbom.exe"; IconFilename: "{app}\app.ico"
Name: "{group}\{uninstallexe}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\线表转 MBOM"; Filename: "{app}\wire2mbom.exe"; \
    IconFilename: "{app}\app.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\wire2mbom.exe"; Description: "运行 线表转 MBOM"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}\_internal"
Type: files; Name: "{app}\*.dll"
Type: files; Name: "{app}\*.pyd"
Type: files; Name: "{app}\*.pyz"

[Code]
function InitializeSetup(): Boolean;
begin
  Result := True;
end;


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

