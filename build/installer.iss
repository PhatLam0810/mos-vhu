; Bo cai MOS VHU (Inno Setup 6). Build: iscc /DMyAppVersion=15.4.0 build\installer.iss
#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif
#define MyAppName "MOS - Trung tam Tin hoc VHU"
#define MyAppExe "MOS_TTTH_VHU.exe"

[Setup]
; AppId co dinh: ban moi cai de len ban cu, giu thu muc da chon.
AppId={{6B1F3C52-7A0E-4C2B-9E41-5D8A2F0C7B19}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=Trung tam Tin hoc VHU
DefaultDirName={autopf}\MOS VHU
DefaultGroupName=MOS VHU
; Mac dinh cai cho rieng nguoi dung (khong can quyen admin, cap nhat khong hoi UAC);
; van cho chon "cai cho moi nguoi dung" neu can.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=MOS_VHU_Setup
SetupIconFile=..\assets\mos_vhu.ico
UninstallDisplayIcon={app}\{#MyAppExe}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tao bieu tuong ngoai Desktop"; Flags: checkedonce

[InstallDelete]
; Ban build dang thu muc: xoa thu vien cu de khong sot file cua phien ban truoc.
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\dist\MOS_TTTH_VHU\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\MOS VHU"; Filename: "{app}\{#MyAppExe}"
Name: "{autodesktop}\MOS VHU"; Filename: "{app}\{#MyAppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExe}"; Description: "Mo MOS VHU"; Flags: nowait postinstall skipifsilent
; Cap nhat tu dong (cai im lang) xong thi tu mo lai app.
Filename: "{app}\{#MyAppExe}"; Flags: nowait; Check: WizardSilent
