; Inno Setup Script cho Phien ban Windows Native (.NET 8 + WPF)
#define MyAppName "Quản Lý In Ấn THPT"
#define MyAppVersion "3.1.0"
#define MyAppPublisher "Phạm Công Vinh - Trường THPT Bắc Đông Quan"
#define MyAppExeName "QuanLyInAn.exe"

[Setup]
AppId={{8F9C3E2A-4B1D-4E7A-9C35-2B4A6D8E1F02}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL=https://github.com/bunreal210/QuanLyInAnTHPT
AppSupportURL=https://github.com/bunreal210/QuanLyInAnTHPT/issues
AppUpdatesURL=https://github.com/bunreal210/QuanLyInAnTHPT/releases
DefaultDirName={autopf}\QuanLyInAnTHPT
DefaultGroupName={#MyAppName}
AllowNoIcons=yes
OutputDir=publish
OutputBaseFilename=QuanLyInAn_Setup_v{#MyAppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=force
RestartApplications=no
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
