; Instalador de Compresor MP4 (Inno Setup 6).
; Lo compila automáticamente .github/workflows/compresor-windows.yml.
; Instala sin pedir permisos de administrador, solo para el usuario actual.

#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{8C1E2B9A-5F3D-4E7A-9B21-6A0C4D3E2F11}
AppName=Compresor MP4
AppVersion={#AppVersion}
AppVerName=Compresor MP4 {#AppVersion}
AppPublisher=Compresor MP4
DefaultDirName={localappdata}\Programs\Compresor MP4
DefaultGroupName=Compresor MP4
DisableProgramGroupPage=yes
DisableDirPage=yes
PrivilegesRequired=lowest
OutputDir=..\salida_instalador
OutputBaseFilename=Instalar-CompresorMP4
SetupIconFile=icono.ico
UninstallDisplayIcon={app}\CompresorMP4.exe
UninstallDisplayName=Compresor MP4
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes

[Languages]
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "escritorio"; Description: "Crear un acceso directo en el escritorio"; GroupDescription: "Accesos directos:"
Name: "enviara"; Description: "Añadir «Compresor MP4» al menú «Enviar a» (clic derecho sobre tus vídeos)"; GroupDescription: "Accesos directos:"

[Files]
Source: "..\dist\CompresorMP4\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\FFmpeg-LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\Compresor MP4"; Filename: "{app}\CompresorMP4.exe"
Name: "{autodesktop}\Compresor MP4"; Filename: "{app}\CompresorMP4.exe"; Tasks: escritorio
Name: "{usersendto}\Compresor MP4"; Filename: "{app}\CompresorMP4.exe"; Tasks: enviara

[Run]
Filename: "{app}\CompresorMP4.exe"; Description: "Abrir Compresor MP4 ahora"; Flags: nowait postinstall skipifsilent
