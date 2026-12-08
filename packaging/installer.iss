; Inno Setup 6 安装包脚本（由 build_windows.ps1 自动调用）
#ifndef MyVer
  #define MyVer "1.0.0"
#endif
[Setup]
AppId={{6C1A9E2B-7F3D-4B8E-9C21-PDF2EXCEL0001}
AppName=PDF 表格转 Excel
AppVersion={#MyVer}
AppPublisher=pdf2excel
DefaultDirName={autopf}\PDF2Excel
DefaultGroupName=PDF 表格转 Excel
OutputDir=..\dist
OutputBaseFilename=PDF2Excel-{#MyVer}-setup
SetupIconFile=..\assets\icon.ico
UninstallDisplayIcon={app}\PDF2Excel.exe
Compression=lzma2
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequiredOverridesAllowed=dialog
WizardStyle=modern

[Languages]
Name: "chs"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"; Flags: skipifnotexists
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; Flags: unchecked

[Files]
Source: "..\dist\PDF2Excel\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{group}\PDF 表格转 Excel"; Filename: "{app}\PDF2Excel.exe"
Name: "{group}\卸载"; Filename: "{uninstallexe}"
Name: "{autodesktop}\PDF 表格转 Excel"; Filename: "{app}\PDF2Excel.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\PDF2Excel.exe"; Description: "立即运行"; Flags: nowait postinstall skipifsilent
