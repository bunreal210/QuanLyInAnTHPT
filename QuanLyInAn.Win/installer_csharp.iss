; Inno Setup Script for Windows 10 & Windows 11 Native Edition (.NET 8 + WPF)
#define MyAppName "Quản Lý In Ấn THPT"
#define MyAppVersion "3.1.1"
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
MinVersion=10.0.17763
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=force
RestartApplications=no
SetupIconFile=..\app\resources\icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
english.CreateDesktopIcon=Tạo biểu tượng trên màn hình nền (Desktop)
english.AdditionalIcons=Biểu tượng bổ sung:
english.LaunchProgram=Khởi chạy %1 ngay bây giờ

[Messages]
WelcomeLabel1=Chào mừng bạn đến với trình cài đặt %1
WelcomeLabel2=Trình cài đặt sẽ hướng dẫn bạn cài đặt phần mềm Quản Lý In Ấn THPT (tối ưu cho Windows 10 & Windows 11).%n%n• Tác giả: Phạm Công Vinh%n• Đơn vị: Trường THPT Bắc Đông Quan%n%nKhuyến nghị đóng ứng dụng cũ trước khi tiếp tục.
SelectDirBrowseLabel=Để tiếp tục, nhấn 'Next'. Để chọn thư mục khác, nhấn 'Browse'.
FinishedHeadingLabel=Hoàn tất cài đặt %1
FinishedLabel=Ứng dụng %1 đã được cài đặt thành công vào máy tính của bạn.%n%nNhấn 'Finish' để đóng trình cài đặt.

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "publish\win-x64\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Dirs]
Name: "{app}\data"; Permissions: users-modify
Name: "{app}\DeDaIn"; Permissions: users-modify
Name: "{app}\backups"; Permissions: users-modify

[Icons]
Name: "{autoprograms}\{#MyAppName}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{autoprograms}\{#MyAppName}\Gỡ cài đặt {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#MyAppName}}"; Flags: nowait postinstall skipifsilent
