[Setup]
AppName=公文格式修正工具
AppVersion=1.0.0
AppPublisher=公文格式修正工具
AppPublisherURL=https://github.com/yourusername/gongwengeshi
DefaultDirName={autopf}\公文格式修正工具
DefaultGroupName=公文格式修正工具
UninstallDisplayIcon={app}\公文格式修正工具.exe
OutputDir=installer_output
OutputBaseFilename=公文格式修正工具_Setup_1.0.0
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
SetupIconFile=
VersionInfoVersion=1.0.0

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加图标:"; Flags: unchecked
Name: "startmenuicon"; Description: "创建开始菜单快捷方式"; GroupDescription: "附加图标:"; Flags: unchecked

[Files]
Source: "dist\公文格式修正工具\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\公文格式修正工具"; Filename: "{app}\公文格式修正工具.exe"
Name: "{group}\卸载公文格式修正工具"; Filename: "{uninstallexe}"
Name: "{autodesktop}\公文格式修正工具"; Filename: "{app}\公文格式修正工具.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\公文格式修正工具.exe"; Description: "启动公文格式修正工具"; Flags: nowait postinstall skipifsilent
