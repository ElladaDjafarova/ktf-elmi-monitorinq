; KTF Elmi Monitorinq — Windows quraşdırma faylı (Inno Setup 6)
#ifndef AppName
  #define AppName "KTF Elmi Monitorinq"
#endif
#ifndef AppId
  #define AppId "6F1B6C2E-4A57-4E0B-9C1D-3F2A1B0C9D8E"
#endif
#ifndef SetupName
  #define SetupName "KTF_Elmi_Monitorinq_Setup"
#endif
#ifndef Publisher
  #define Publisher "Kimya texnologiyaları fakültəsi"
#endif
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{{#AppId}}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#Publisher}
DefaultDirName={localappdata}\Programs\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=dist
OutputBaseFilename={#SetupName}
SetupIconFile=logo.ico
UninstallDisplayIcon={app}\ElmiMonitorinq.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ShowLanguageDialog=no

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "ru"; MessagesFile: "compiler:Languages\Russian.isl"

[Tasks]
Name: "desktopicon"; Description: "Masaüstündə ikon yarat / Create a desktop icon"; Flags: checkedonce

[Files]
Source: "dist\ElmiMonitorinq\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\ElmiMonitorinq.exe"
Name: "{group}\Müəllim siyahısı (Excel)"; Filename: "{userdocs}\{#AppName}\muellimler.xlsx"
Name: "{group}\Proqramı sil"; Filename: "{uninstallexe}"
Name: "{userdesktop}\{#AppName}"; Filename: "{app}\ElmiMonitorinq.exe"; Tasks: desktopicon

#if AppId == "6F1B6C2E-4A57-4E0B-9C1D-3F2A1B0C9D8E"
[InstallDelete]
Type: files; Name: "{userdesktop}\Elmi Monitorinq.lnk"
Type: files; Name: "{group}\Elmi Monitorinq.lnk"
#endif

[Run]
Filename: "{app}\ElmiMonitorinq.exe"; Description: "{#AppName} — indi aç / Launch now"; Flags: nowait postinstall skipifsilent
