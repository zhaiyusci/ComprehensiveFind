#ifndef MyAppVersion
  #define MyAppVersion "0.1.0"
#endif
#ifndef SourceDir
  #error SourceDir must point to the ClickOnce publish directory
#endif
#ifndef CertPath
  #error CertPath must point to the public publisher certificate
#endif
#ifndef OutputDir
  #define OutputDir "."
#endif

[Setup]
AppId={{B78530EA-7A4B-4E50-A1E7-A3DD77F75679}
AppName=Comprehensive Find
AppVersion={#MyAppVersion}
AppPublisher=Y. Zhai
AppPublisherURL=https://github.com/zhaiyusci/ComprehensiveFind
AppSupportURL=https://github.com/zhaiyusci/ComprehensiveFind/issues
DefaultDirName={localappdata}\Programs\Comprehensive Find
DisableDirPage=auto
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir={#OutputDir}
OutputBaseFilename=ComprehensiveFind-Setup-{#MyAppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
Uninstallable=yes
CloseApplications=yes
CloseApplicationsFilter=WINWORD.EXE
VersionInfoVersion={#MyAppVersion}.0
VersionInfoCompany=Y. Zhai
VersionInfoDescription=Comprehensive Find for Microsoft Word
VersionInfoProductName=Comprehensive Find
VersionInfoProductVersion={#MyAppVersion}

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#CertPath}"; DestDir: "{tmp}"; DestName: "ComprehensiveFind-publisher.cer"; Flags: ignoreversion deleteafterinstall

[Run]
Filename: "{sys}\certutil.exe"; Parameters: "-user -f -addstore Root ""{tmp}\ComprehensiveFind-publisher.cer"""; StatusMsg: "Trusting the Comprehensive Find development publisher..."; Flags: runhidden waituntilterminated
Filename: "{sys}\certutil.exe"; Parameters: "-user -f -addstore TrustedPublisher ""{tmp}\ComprehensiveFind-publisher.cer"""; StatusMsg: "Registering the Comprehensive Find publisher..."; Flags: runhidden waituntilterminated
Filename: "{app}\setup.exe"; Parameters: "/q /norestart"; WorkingDir: "{app}"; StatusMsg: "Installing required Microsoft components..."; Check: NeedsBootstrapper; Flags: waituntilterminated
Filename: "{code:GetVstoInstallerPath}"; Parameters: "/Uninstall ""{code:GetManifestUri}"" /Silent"; StatusMsg: "Removing an earlier Comprehensive Find registration..."; Flags: runhidden waituntilterminated
Filename: "{code:GetVstoInstallerPath}"; Parameters: "/Install ""{code:GetManifestUri}"" /Silent"; StatusMsg: "Registering Comprehensive Find with Microsoft Word..."; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{code:GetVstoInstallerPath}"; Parameters: "/Uninstall ""{code:GetManifestUri}"" /Silent"; RunOnceId: "UninstallVstoSolution"; Flags: runhidden waituntilterminated skipifdoesntexist

[Code]
function GetManifestUri(Param: String): String;
var
  ManifestPath: String;
begin
  ManifestPath := ExpandConstant('{app}\ComprehensiveFind.Word.AddIn.vsto');
  StringChangeEx(ManifestPath, '\', '/', True);
  StringChangeEx(ManifestPath, ' ', '%20', True);
  Result := 'file:///' + ManifestPath;
end;

function GetVstoInstallerPath(Param: String): String;
var
  Candidate: String;
begin
  if IsWin64 then begin
    Candidate := ExpandConstant('{commoncf64}\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe');
    if FileExists(Candidate) then begin
      Result := Candidate;
      exit;
    end;
  end;
  Result := ExpandConstant('{commoncf32}\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe');
end;

function NeedsBootstrapper: Boolean;
var
  DotNetRelease: Cardinal;
  HasDotNet48: Boolean;
  HasVstoRuntime: Boolean;
begin
  if IsWin64 then
    HasDotNet48 := RegQueryDWordValue(HKLM64, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', DotNetRelease)
  else
    HasDotNet48 := RegQueryDWordValue(HKLM32, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', DotNetRelease);
  HasDotNet48 := HasDotNet48 and (DotNetRelease >= 528040);
  HasVstoRuntime := FileExists(GetVstoInstallerPath(''));
  Result := (not HasDotNet48) or (not HasVstoRuntime);
end;
