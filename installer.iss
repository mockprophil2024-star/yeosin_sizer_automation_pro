; YEOSIN Sizer Automation Pro - Inno Setup 6 script (compiled by build_installer.bat)
; Formerly "QOW Sizing Automation Pro" - same AppId, so installing this upgrades/replaces that install in place.
; build_installer.bat passes /DX64 for 64-bit Python builds and /DWIN7 or /DWIN10 to match the Python version.
#define AppName "YEOSIN Sizer Automation Pro v1 2026"
#define AppExe  "YEOSINSizerAutomationPro.exe"
#define AppVer  "1.0"

[Setup]
AppId={{6E2B9C14-7A55-4D3E-9F08-5A1C0B7D2E41}
AppName={#AppName}
AppVersion={#AppVer}
AppPublisher=YEOSIN
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename=YEOSINSizerAutomationPro_Setup
UninstallDisplayIcon={app}\{#AppExe}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; no admin rights needed - installs for the current user unless the user picks "all users"
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
#if defined(WIN7)
MinVersion=6.1sp1
#elif defined(WIN10)
MinVersion=10.0
#else
MinVersion=6.3
#endif
#ifdef X64
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
#endif

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Shortcuts:"

[Files]
Source: "dist\YEOSINSizerAutomationPro\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent
