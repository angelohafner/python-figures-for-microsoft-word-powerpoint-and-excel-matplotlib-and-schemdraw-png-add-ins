#ifdef Sandbox
#define RootPath "Software\OfficeScienceSetupTest\"
#define Suffix "Test"
#else
#define RootPath ""
#define Suffix ""
#endif
[Setup]
AppId=OfficeScienceSuite{#Suffix}
AppName=Iguana LaTeX and Python Figures{#Suffix}
AppVersion=1.5.2
AppPublisher=Angelo Hafner
DefaultDirName={localappdata}\OfficeScienceSuite{#Suffix}
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
UsePreviousAppDir=no
WizardStyle=modern
Compression=lzma2
SolidCompression=yes
ArchiveExtraction=full
OutputDir=dist
OutputBaseFilename=Office-Addins-Setup{#Suffix}
UninstallDisplayName=Iguana LaTeX and Python Figures{#Suffix}
MinVersion=10.0
CloseApplications=no
RestartApplications=no
SetupLogging=yes
ChangesAssociations=no
[Messages]
WelcomeLabel1=Iguana LaTeX and Python Figures
WelcomeLabel2=Install both add-ins for your Windows account.%n%nIguana LaTeX 2.5 centers equation numbers vertically in Word and keeps existing cross-references. Python Figures 1.5.1 adds four number sequences and cross-references in Word, PowerPoint and Excel.%n%nClose all three Office apps before continuing. Setup downloads about 108 MB and requires 64-bit desktop Office. It replaces the COM registrations for earlier editions.%n%nRun only code you trust. Python scripts run with your account permissions.
FinishedLabel=Open a blank document in Word to see both tabs. In Word, PowerPoint or Excel, select a Python picture and choose Python Figures > Edit Figure to reopen its code.%n%nQuick mode works offline. Full LaTeX may download packages when you first render a formula or circuit.
[Files]
#include "dependencies.iss"
Source: "python313._pth"; DestDir: "{app}\Python"; Flags: ignoreversion
Source: "payload\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion; 
Source: "Guide.txt"; DestDir: "{app}"; Flags: ignoreversion; AfterInstall: CheckSuite
[Registry]
#include "registration.iss"
[Icons]
#ifndef Sandbox
Name: "{userprograms}\Iguana LaTeX and Python Figures\Tutorial examples"; Filename: "{app}\Examples"
Name: "{userprograms}\Iguana LaTeX and Python Figures\Python Figures Help"; Filename: "{app}\Figures\Help.html"
Name: "{userprograms}\Iguana LaTeX and Python Figures\Getting started"; Filename: "{app}\Guide.txt"
#endif
[Run]
Filename: "{app}\Examples"; Description: "Open the tutorial examples folder"; Flags: postinstall shellexec skipifsilent nowait unchecked
[Code]
function UrlCreateFromPath(Path: string; URL: string; var Size: Cardinal; Flags: Cardinal): Integer;
  external 'UrlCreateFromPathW@shlwapi.dll stdcall';
function FileUri(Relative: string): string;
var Size: Cardinal; S: string;
begin
  Size := 4096;
  SetLength(S, Size);
  if UrlCreateFromPath(ExpandConstant('{app}\') + Relative, S, Size, 0) <> 0 then
    RaiseException('Could not register the add-in path.');
  Result := Copy(S,1,Size);
end;
function PrepareToInstall(var NeedsRestart: Boolean): string;
var WMI, Tasks: Variant; Platform: string;
begin
  Result := '';
  if not IsDotNetInstalled(net48, 0) then begin
    Result := 'Install Microsoft .NET Framework 4.8 and try again.';
    exit;
  end;
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration','Platform',Platform) and (Platform='x86') then begin
    Result := 'This installer requires 64-bit Office. This PC has 32-bit Office.';
    exit;
  end;
  WMI := CreateOleObject('WbemScripting.SWbemLocator');
  Tasks := WMI.ConnectServer('.', 'root\CIMV2').ExecQuery('SELECT Name FROM Win32_Process WHERE Name="WINWORD.EXE" OR Name="EXCEL.EXE" OR Name="POWERPNT.EXE" OR Name="FigureStudio.exe"');
  if Tasks.Count > 0 then
    Result := 'Save your work, close Word, Excel, PowerPoint and Python Figures, then retry.';
end;
procedure ValidateProgram(ProgramPath, Arguments: string);
var Status: Integer;
begin
  if not Exec(ExpandConstant('{app}\')+ProgramPath,Arguments,ExpandConstant('{app}'),SW_HIDE,ewWaitUntilTerminated,Status) or (Status <> 0) then
    RaiseException('Could not start '+ProgramPath+'. Check the system requirements and retry.');
end;
procedure CheckSuite;
var T: TArrayOfString;
begin
  WizardForm.StatusLabel.Caption := 'Checking Python and LaTeX tools...';
  SetArrayLength(T,3);
  T[0]:=ExpandConstant('{app}\TeX\tectonic.exe');
  T[1]:=ExpandConstant('{app}\PDF\poppler-26.09.0\Library\bin\pdfinfo.exe');
  T[2]:=ExpandConstant('{app}\PDF\poppler-26.09.0\Library\bin\pdftoppm.exe');
  if not SaveStringsToUTF8File(ExpandConstant('{app}\Iguana\tools.txt'), T, False) then
    RaiseException('Could not configure the LaTeX tools.');
  ValidateProgram('TeX\tectonic.exe','--version');
  ValidateProgram('PDF\poppler-26.09.0\Library\bin\pdfinfo.exe','-v');
  ValidateProgram('PDF\poppler-26.09.0\Library\bin\pdftoppm.exe','-v');
  ValidateProgram('Python\python.exe','-I -B -c "import numpy, matplotlib.pyplot, schemdraw, PIL"');
end;
[UninstallDelete]
Type: files; Name: "{app}\Iguana\tools.txt"
Type: dirifempty; Name: "{app}\Iguana"


