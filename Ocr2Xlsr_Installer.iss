; Inno Setup Script untuk Ocr2Lejer v3.4.0
; Repo Tempatan: D:\GitHub\Ocr2Lejer

[Setup]
AppId={{8E2E4C9A-5B3F-4D7E-9A12-3F4E5D6C7B8A}
AppName=Sistem Automasi Dokumen PDF Ke Lejer (v3.4.0)
AppVersion=3.4.0
AppPublisher=Unit Kutipan Balik, Bahagian Biasiswa, KPT
DefaultDirName=D:\GitHub\Ocr2Lejer
DefaultGroupName=Sistem Automasi Dokumen PDF Ke Lejer
DisableProgramGroupPage=yes
OutputDir=D:\GitHub\Ocr2Lejer\installer_output
OutputBaseFilename=Ocr2Lejer_Setup_v3.4.0
Compression=lzma2/ultra64
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\Ocr2Lejer_v3.4.0.exe

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Dirs]
Name: "{app}"; Permissions: users-modify
Name: "C:\Ocr2Lejer"; Permissions: users-modify

[Files]
Source: "D:\GitHub\Ocr2Lejer\Ocr2Lejer_v3.4.0.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "D:\GitHub\Ocr2Lejer\CatRunning.gif"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "D:\GitHub\Ocr2Lejer\BlueBearRunning.gif"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "D:\GitHub\Ocr2Lejer\README.md"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; Jika mahu sertakan folder Tesseract-OCR sekali dalam installer, nyahkomen baris di bawah:
; Source: "C:\Program Files\Tesseract-OCR\*"; DestDir: "{app}\Tesseract-OCR"; Flags: ignoreversion recursesubdirs createallsubdirs skipifsourcedoesntexist

[Icons]
Name: "{group}\Sistem Automasi Dokumen PDF Ke Lejer v3.4.0"; Filename: "{app}\Ocr2Lejer_v3.4.0.exe"
Name: "{autodesktop}\Sistem Automasi Dokumen PDF Ke Lejer v3.4.0"; Filename: "{app}\Ocr2Lejer_v3.4.0.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Ocr2Lejer_v3.4.0.exe"; Description: "Jalankan Sistem Automasi Dokumen PDF Ke Lejer v3.4.0 sekarang"; Flags: nowait postinstall skipifsilent