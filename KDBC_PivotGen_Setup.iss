[Setup]
AppName=KDBC PivotGen
AppVersion=1.0.0
AppPublisher=KDBC
DefaultDirName={localappdata}\KDBC PivotGen
DisableDirPage=yes
DefaultGroupName=KDBC PivotGen
OutputDir=D:\Anirban\Projects\KDBC PivotGen\installer_output
OutputBaseFilename=KDBC_PivotGen_Setup
Compression=lzma2
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest

[Files]
Source: "D:\Anirban\Projects\KDBC PivotGen\release_pkg\KdbcExcelAddin-AddIn64-packed.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "D:\Anirban\Projects\KDBC PivotGen\release_pkg\KDBC_Bridge.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "D:\Anirban\Projects\KDBC PivotGen\release_pkg\logo.png"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Open KDBC PivotGen Add-In"; Filename: "{app}\KdbcExcelAddin-AddIn64-packed.xll"

[Code]
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  ResultCode: Integer;
begin
  Exec('taskkill.exe', '/F /IM KDBC_Bridge.exe', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Result := '';
end;

procedure RegisterExcelAddIn(AddInPath: String);
var
  RegPath: String;
  I: Integer;
  ValName, ExistingVal: String;
begin
  RegPath := 'Software\Microsoft\Office\16.0\Excel\Options';
  for I := 0 to 20 do
  begin
    if I = 0 then
      ValName := 'OPEN'
    else
      ValName := 'OPEN' + IntToStr(I);

    if RegQueryStringValue(HKCU, RegPath, ValName, ExistingVal) then
    begin
      if Pos('KdbcExcelAddin-AddIn64-packed.xll', ExistingVal) > 0 then
      begin
        RegWriteStringValue(HKCU, RegPath, ValName, '"' + AddInPath + '"');
        Exit;
      end;
    end
    else
    begin
      RegWriteStringValue(HKCU, RegPath, ValName, '"' + AddInPath + '"');
      Exit;
    end;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    RegisterExcelAddIn(ExpandConstant('{app}\KdbcExcelAddin-AddIn64-packed.xll'));
  end;
end;