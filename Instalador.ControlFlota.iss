; ============================================================
;  Instalador de Control Flota Automotriz (Inno Setup 6)
;  Genera dist/Instalador.ControlFlota.exe a partir de dist/ControlFlota
; ============================================================

#define MyAppName "Control Flota Automotriz"
; La versión se puede sobrescribir desde el workflow con:  /DMyAppVersion=x.y.z
#ifndef MyAppVersion
  #define MyAppVersion "1.0.0"
#endif
#define MyAppExeName "ControlFlota.exe"

[Setup]
AppId={{C0D1E2F3-4A5B-6C7D-8E9F-0A1B2C3D4E5F}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=Collie Software
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=dist
OutputBaseFilename=Instalador.ControlFlota
SetupIconFile=Ico_Collie_Software.ico
; 🖼️ Icono que muestra Windows en "Aplicaciones y características" (el del desinstalador)
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=admin

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear acceso directo en el escritorio"; GroupDescription: "Accesos directos:"

[Files]
Source: "dist\ControlFlota\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[InstallDelete]
; Al actualizar, borrar credenciales que versiones anteriores copiaban dentro
; de la instalación. La versión nueva las obtiene en memoria desde la API.
Type: files; Name: "{app}\config_db.json"
Type: files; Name: "{app}\config_licencia.json"
Type: files; Name: "{app}\config_local.json"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Desinstalar {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Ejecutar {#MyAppName}"; Flags: nowait postinstall skipifsilent
