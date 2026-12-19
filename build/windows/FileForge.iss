; FileForge - Inno Setup 6 script
; Build:  "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" build\windows\FileForge.iss
; Needs:  dist\FileForge.exe (from PyInstaller, see build\windows\build.bat)
; Output: build\windows\Output\FileForge-Setup.exe
;
; Per-user install: no admin rights, no UAC prompt. Installs to
; %LOCALAPPDATA%\Programs\FileForge and uninstalls from Settings > Apps.

#define AppName "FileForge"
#define AppVersion "1.0.0"
#define AppPublisher "FileForge"
#define AppExeName "FileForge.exe"

[Setup]
AppId={{B1C4D2E7-5A31-4B7E-9C2A-6F0D8E3A71C5}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={localappdata}\Programs\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=Output
OutputBaseFilename=FileForge-Setup
SetupIconFile=..\..\app\assets\fileforge.ico
UninstallDisplayIcon={app}\{#AppExeName}
UninstallDisplayName={#AppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
ArchitecturesAllowed=x64
MinVersion=10.0
CloseApplications=yes
RestartApplications=no
AllowNoIcons=yes
DisableWelcomePage=no

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
Source: "..\..\dist\FileForge.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\..\README.md"; DestDir: "{app}"; Flags: ignoreversion isreadme

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExeName}"; IconFilename: "{app}\{#AppExeName}"
Name: "{group}\Uninstall {#AppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; IconFilename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExeName}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent

[Code]
const
  LO_DOWNLOAD_URL = 'https://www.libreoffice.org/download/download-libreoffice/';

{ ---- engine detection ------------------------------------------------- }

function LibreOfficePath(): String;
var
  P: String;
begin
  Result := '';
  P := '';
  if RegQueryStringValue(HKLM, 'SOFTWARE\LibreOffice\UNO\InstallPath', '', P) then
    if FileExists(AddBackslash(P) + 'soffice.exe') then
    begin
      Result := P;
      Exit;
    end;
  P := '';
  if RegQueryStringValue(HKCU, 'SOFTWARE\LibreOffice\UNO\InstallPath', '', P) then
    if FileExists(AddBackslash(P) + 'soffice.exe') then
    begin
      Result := P;
      Exit;
    end;
  P := ExpandConstant('{pf}\LibreOffice\program\soffice.exe');
  if FileExists(P) then begin Result := ExtractFileDir(P); Exit; end;
  P := ExpandConstant('{pf32}\LibreOffice\program\soffice.exe');
  if FileExists(P) then begin Result := ExtractFileDir(P); Exit; end;
  P := ExpandConstant('{localappdata}\Programs\LibreOffice\program\soffice.exe');
  if FileExists(P) then begin Result := ExtractFileDir(P); Exit; end;
end;

function FFmpegPath(): String;
var
  P: String;
begin
  Result := '';
  P := ExpandConstant('{userprofile}\.fileforge\bin\ffmpeg.exe');
  if FileExists(P) then begin Result := P; Exit; end;
  P := ExpandConstant('{localappdata}\ffmpeg\bin\ffmpeg.exe');
  if FileExists(P) then begin Result := P; Exit; end;
  P := FileSearch('ffmpeg.exe', GetEnv('PATH'));
  if P <> '' then Result := P;
end;

{ ---- offer the optional engines instead of failing later --------------- }

procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
begin
  if CurStep <> ssPostInstall then
    Exit;
  { Silent installs must stay silent - the app itself offers the engines later. }
  if WizardSilent then
    Exit;

  if LibreOfficePath() = '' then
  begin
    if MsgBox('LibreOffice was not found on this PC.' + #13#10 + #13#10 +
              'FileForge works without it, but Word/Excel/PowerPoint to PDF ' +
              'and Office-to-Office conversions need it for full formatting.' + #13#10 + #13#10 +
              'Open the LibreOffice download page now? (free, about 350 MB)',
              mbConfirmation, MB_YESNO) = IDYES then
      ShellExec('open', LO_DOWNLOAD_URL, '', '', SW_SHOWNORMAL, ewNoWait, ResultCode);
  end;

  if FFmpegPath() = '' then
  begin
    if MsgBox('FFmpeg was not found on this PC.' + #13#10 + #13#10 +
              'Audio and video conversions need it. Everything else works without it.' + #13#10 + #13#10 +
              'Download and install FFmpeg now? (about 80 MB, needs internet)',
              mbConfirmation, MB_YESNO) = IDYES then
    begin
      if not Exec(ExpandConstant('{app}\{#AppExeName}'), '--install-ffmpeg', '',
                  SW_HIDE, ewWaitUntilTerminated, ResultCode) then
        MsgBox('Could not start the FFmpeg downloader. You can install FFmpeg later ' +
               'from the Engines section inside FileForge.', mbInformation, MB_OK);
    end;
  end;
end;
