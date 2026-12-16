; Inno Setup Script cho Phien ban Windows Native (.NET 8 + WPF)
#define MyAppName "Quản Lý In Ấn THPT"
#define MyAppVersion "3.0.0"
#define MyAppPublisher "Phạm Công Vinh - Trường THPT Bắc Đông Quan"
#define MyAppExeName "QuanLyInAn.exe"

[Setup]
AppId={{8F9C3E2A-4B1D-4E7A-9C35-2B4A6D8E1F02}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\QuanLyInAnTHPT
DefaultGroupName={#MyAppName}
AllowNoIcons=yes
OutputDir=publish
OutputBaseFilename=QuanLyInAn_Setup_v{#MyAppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
SetupIconFile=..\app\resources\icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng ngoài Desktop"; GroupDescription: "Biểu tượng:"

[Files]
Source: "publish\win-x64\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Khởi chạy {#MyAppName}"; Flags: nowait postinstall skipifsilent
