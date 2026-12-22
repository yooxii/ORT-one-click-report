; ORT实验室管理系统 安装程序（Inno Setup 6/7）
; 程序文件来自 bin\installer_payload（由 tools\make-installer.ps1 暂存，已排除 Data、logs）。
; 数据目录与数据库目录在安装向导里配置；升级时自动读取上次的 local_settings.json / 安装记录。

#ifndef MyAppVersion
#define MyAppVersion "0.6.22.2"
#endif
#define MyAppName "ORT实验室管理系统"
#define MyAppExeName "ORT实验室管理系统.exe"
#define MyAppPublisher "AcBel ORT"
#define MyAppId "{{7111041D-C9E9-4D2C-8373-3BC31FD1802C}"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
VersionInfoVersion={#MyAppVersion}
VersionInfoDescription={#MyAppName} 安装程序
VersionInfoProductName={#MyAppName}
DefaultDirName={localappdata}\Programs\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
DisableDirPage=no
AllowNoIcons=yes
PrivilegesRequired=lowest
OutputDir=..\bin
OutputBaseFilename=ORT实验室管理系统_安装包_{#MyAppVersion}
SetupIconFile=..\Resources\ORTicon256_2.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
MinVersion=10.0
UsePreviousAppDir=yes
UsePreviousTasks=no
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "在桌面创建快捷方式(&D)"; GroupDescription: "附加任务："

[Files]
Source: "..\bin\installer_payload\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "ort-installer-config.ps1"; DestDir: "{tmp}"; Flags: dontcopy

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{userdesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "启动 {#MyAppName}"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent

[Code]
const
  InstallerRegKey = 'Software\ORT实验室管理系统\Installer';
  DefaultSharedDataFolder = '\\bnt56\品保部\ORT實驗資料\20. ORT Plan\Datas';

var
  DataDirPage: TInputDirWizardPage;
  InstallerHelperPath: String;
  PrevInstallDir: String;
  PrevSettingsPath: String;
  PrevDataFolder: String;
  PrevDatabaseFolder: String;
  PrevDesktopShortcut: String;
  DesktopTaskInitialized: Boolean;

function CleanFolderText(const Value: String): String;
begin
  Result := Trim(Value);
  if (Length(Result) >= 2) and (Result[1] = '"') and (Result[Length(Result)] = '"') then
    Result := Trim(Copy(Result, 2, Length(Result) - 2));
  if (Length(Result) > 3) and (Result[Length(Result)] = '\') then
    Result := Copy(Result, 1, Length(Result) - 1);
end;

function ReadPreviousSettings: Boolean;
var
  Value: String;
begin
  Result := False;
  PrevInstallDir := '';
  PrevSettingsPath := '';
  PrevDataFolder := '';
  PrevDatabaseFolder := '';
  PrevDesktopShortcut := '1';
  if RegQueryStringValue(HKCU, InstallerRegKey, 'DesktopShortcut', Value) then
  begin
    if Value = '0' then PrevDesktopShortcut := '0' else PrevDesktopShortcut := '1';
  end;
  if RegQueryStringValue(HKCU, InstallerRegKey, 'InstallDir', PrevInstallDir) and (PrevInstallDir <> '') and DirExists(PrevInstallDir) then
  begin
    Result := True;
    PrevSettingsPath := AddBackslash(PrevInstallDir) + 'Data\local_settings.json';
  end;
  if PrevDataFolder = '' then
  begin
    if not (RegQueryStringValue(HKCU, InstallerRegKey, 'DataFolder', Value) and (Value <> '')) then
      Value := '';
    PrevDataFolder := CleanFolderText(Value);
  end;
  if PrevDatabaseFolder = '' then
  begin
    if not (RegQueryStringValue(HKCU, InstallerRegKey, 'DatabaseFolder', Value) and (Value <> '')) then
      Value := '';
    PrevDatabaseFolder := CleanFolderText(Value);
  end;
  if PrevDataFolder = '' then PrevDataFolder := DefaultSharedDataFolder;
  if PrevDatabaseFolder = '' then PrevDatabaseFolder := PrevDataFolder;
end;

function PowerShellPath: String;
begin
  Result := ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe');
end;

procedure InitializeWizard;
var
  Params: String;
  Code: Integer;
begin
  ExtractTemporaryFile('ort-installer-config.ps1');
  InstallerHelperPath := ExpandConstant('{tmp}\ort-installer-config.ps1');
  ReadPreviousSettings;
  if (PrevSettingsPath <> '') and FileExists(PrevSettingsPath) then
  begin
    Params := '-NoProfile -ExecutionPolicy Bypass -File ' + AddQuotes(InstallerHelperPath) +
      ' -PrefillOnly -PrefillFromSettings ' + AddQuotes(PrevSettingsPath);
    if Exec(PowerShellPath, Params, '', SW_HIDE, ewWaitUntilTerminated, Code) and (Code = 0) then
      ReadPreviousSettings;
  end;

  DataDirPage := CreateInputDirPage(wpSelectDir,
    '数据目录与数据库目录',
    '请选择数据目录和数据库目录',
    '数据目录保存附件、配图等文件；数据库目录保存 ort_plans.db。两者可以填同一个目录。' + #13#10 +
    '共享目录可直接填写 \\服务器\共享\目录；升级时会自动读取上次安装的配置，只需确认或修改。',
    False, '选择文件夹');
  DataDirPage.Add('数据目录（附件、配图等）：');
  DataDirPage.Add('数据库目录（ort_plans.db）：');
  DataDirPage.Values[0] := PrevDataFolder;
  DataDirPage.Values[1] := PrevDatabaseFolder;

  DesktopTaskInitialized := False;
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  if (CurPageID = wpSelectTasks) and (not DesktopTaskInitialized) then
  begin
    DesktopTaskInitialized := True;
    if WizardForm.TasksList.Items.Count > 0 then
      WizardForm.TasksList.Checked[0] := (PrevDesktopShortcut <> '0');
  end;
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  DataFolder: String;
  DatabaseFolder: String;
  Params: String;
  Code: Integer;
begin
  Result := True;
  if CurPageID <> DataDirPage.ID then Exit;
  DataFolder := CleanFolderText(DataDirPage.Values[0]);
  DatabaseFolder := CleanFolderText(DataDirPage.Values[1]);
  if DataFolder = '' then
  begin
    MsgBox('请填写数据目录。', mbError, MB_OK);
    Result := False;
    Exit;
  end;
  if DatabaseFolder = '' then
  begin
    MsgBox('请填写数据库目录。', mbError, MB_OK);
    Result := False;
    Exit;
  end;
  Params := '-NoProfile -ExecutionPolicy Bypass -File ' + AddQuotes(InstallerHelperPath) +
    ' -ValidateOnly -DataFolder ' + AddQuotes(DataFolder) +
    ' -DatabaseFolder ' + AddQuotes(DatabaseFolder);
  if not Exec(PowerShellPath, Params, '', SW_HIDE, ewWaitUntilTerminated, Code) then
  begin
    MsgBox('无法启动 Windows PowerShell 检查目录，请确认系统组件完整。', mbError, MB_OK);
    Result := False;
    Exit;
  end;
  if Code <> 0 then
  begin
    MsgBox('数据目录或数据库目录不可用，请检查路径是否正确以及是否有读写权限。' + #13#10 +
      '数据目录：' + DataFolder + #13#10 + '数据库目录：' + DatabaseFolder, mbError, MB_OK);
    Result := False;
    Exit;
  end;
  DataDirPage.Values[0] := DataFolder;
  DataDirPage.Values[1] := DatabaseFolder;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  DataFolder: String;
  DatabaseFolder: String;
  Params: String;
  DeskValue: String;
  Code: Integer;
begin
  if CurStep <> ssPostInstall then Exit;
  if not IsTaskSelected('desktopicon') then
    DeleteFile(ExpandConstant('{userdesktop}\{#MyAppName}.lnk'));
  DataFolder := CleanFolderText(DataDirPage.Values[0]);
  DatabaseFolder := CleanFolderText(DataDirPage.Values[1]);
  if IsTaskSelected('desktopicon') then DeskValue := '1' else DeskValue := '0';
  Params := '-NoProfile -ExecutionPolicy Bypass -File ' + AddQuotes(InstallerHelperPath) +
    ' -SettingsPath ' + AddQuotes(ExpandConstant('{app}\Data\local_settings.json')) +
    ' -InstallDir ' + AddQuotes(ExpandConstant('{app}')) +
    ' -Version ' + AddQuotes('{#MyAppVersion}') +
    ' -DesktopShortcut ' + AddQuotes(DeskValue) +
    ' -DataFolder ' + AddQuotes(DataFolder) +
    ' -DatabaseFolder ' + AddQuotes(DatabaseFolder) +
    ' -ErrorLog ' + AddQuotes(ExpandConstant('{app}\Data\install-config-error.log'));
  if PrevSettingsPath <> '' then
    Params := Params + ' -SourceSettingsPath ' + AddQuotes(PrevSettingsPath);
  Log('ORT config helper: ' + Params);
  ForceDirectories(ExpandConstant('{app}\Data'));
  if not Exec(PowerShellPath, Params, '', SW_HIDE, ewWaitUntilTerminated, Code) then
    RaiseException('无法启动 Windows PowerShell 保存数据目录配置，安装未完成。');
  if Code <> 0 then
    RaiseException('保存数据目录配置失败（退出码 ' + IntToStr(Code) + '）。请确认数据目录和数据库目录可写后重试。');
  if not FileExists(ExpandConstant('{app}\Data\local_settings.json')) then
    RaiseException('安装后没有找到 Data\local_settings.json，无法保存数据目录配置。');
end;
