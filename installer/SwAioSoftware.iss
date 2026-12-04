; Inno Setup Script for SW-AIO-SOFTWARE (SolidWorks 2023-2026)
#define MyAppName "SW-AIO-SOFTWARE"
#define MyAppVersion "1.2.0"
#define MyAppPublisher "Kocukcun"

[Setup]
AppId={{8F3A1D2B-4C5E-4A9B-9E12-1A2B3C4D5E6F}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\SW-AIO-SOFTWARE
DefaultGroupName={#MyAppName}
OutputDir=Output
OutputBaseFilename=SW-AIO-SOFTWARE_Setup_v{#MyAppVersion}
Compression=lzma
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=admin

[Files]
; Compiled Add-in binaries (Release x64)
Source: "..\src\SwAioSoftware.Addin\bin\x64\Release\net48\*"; DestDir: "{app}\bin"; Flags: ignoreversion recursesubdirs createallsubdirs
; Antetler (NÖ_A3, NÖ_A4, NÖ_Logo.png)
Source: "..\assets\antetler\*"; DestDir: "{app}\assets\antetler"; Flags: ignoreversion recursesubdirs createallsubdirs

[Run]
; Register COM Add-in for SolidWorks 2023-2026 (64-bit RegAsm)
Filename: "{win}\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"; Parameters: "/codebase ""{app}\bin\SwAioSoftware.Addin.dll"""; Flags: runhidden waituntilterminated

[UninstallRun]
Filename: "{win}\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"; Parameters: "/unregister ""{app}\bin\SwAioSoftware.Addin.dll"""; Flags: runhidden waituntilterminated
