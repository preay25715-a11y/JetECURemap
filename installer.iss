; Inno Setup script - Jet ECU Remap
; Installs per-user (no admin needed) so the program can write Library/settings next to the exe.
#ifndef MyVersion
  #define MyVersion "1.0.0"
#endif

[Setup]
AppId={{6B1E3A52-4C7D-4F0A-9D2B-0A1B2C3D4E5F}
AppName=Jet ECU Remap
AppVersion={#MyVersion}
VersionInfoVersion={#MyVersion}
AppPublisher=Priao Tuner
DefaultDirName={autopf}\JetECURemap
DefaultGroupName=Jet ECU Remap
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=installer
OutputBaseFilename=JetECURemap_Setup
SetupIconFile=app.ico
UninstallDisplayIcon={app}\JetECURemap.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; ให้ Windows รีเฟรชไอคอนหลังติดตั้ง (กันไอคอนทางลัด/แถบงานค้างเป็นรูปเดิม) — ห้ามเขียนคอมเมนต์ต่อท้ายค่าในบรรทัดเดียวกัน Inno ไม่รองรับ
ChangesAssociations=yes
ArchitecturesInstallIn64BitMode=

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Shortcuts:"

[Files]
Source: "publish_out\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Jet ECU Remap"; Filename: "{app}\JetECURemap.exe"
Name: "{autodesktop}\Jet ECU Remap"; Filename: "{app}\JetECURemap.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\JetECURemap.exe"; Description: "Launch Jet ECU Remap"; Flags: nowait postinstall skipifsilent
; อัปเดตจากในโปรแกรม (ติดตั้งแบบเงียบ) -> เปิดโปรแกรมให้ใหม่เอง
Filename: "{app}\JetECURemap.exe"; Flags: nowait; Check: WizardSilent
