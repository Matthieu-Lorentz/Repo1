[Setup]
AppId=OudinOpcExcel
AppName=Oudin OPC pour Excel
AppVersion=1.4
DefaultDirName={localappdata}\OudinOpcExcel
DisableDirPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
OutputDir=dist
OutputBaseFilename=Setup-OPC-Excel
CloseApplications=yes
RestartApplications=no
Compression=lzma2

[Languages]
Name: "fr"; MessagesFile: "compiler:Languages\French.isl"

[Files]
Source: "payload\Reader\*"; DestDir: "{app}\Reader"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "payload\OudinOpcRtd.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "payload\Oudin OPC.xlam"; DestDir: "{userappdata}\Microsoft\Excel\XLSTART"; Flags: ignoreversion
Source: "Formules-Excel.tsv"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
Root: HKCU32; Subkey: "Software\Classes\Oudin.OPC.RTD\CLSID"; ValueType: string; ValueName: ""; ValueData: "{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}"; Flags: uninsdeletekey
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\ProgId"; ValueType: string; ValueName: ""; ValueData: "Oudin.OPC.RTD"; Flags: uninsdeletekey
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: ""; ValueData: "mscoree.dll"; Flags: uninsdeletekey
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "OudinOpcRtd.Server"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "{#AssemblyIdentity}"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"
Root: HKCU64; Subkey: "Software\Classes\Oudin.OPC.RTD\CLSID"; ValueType: string; ValueName: ""; ValueData: "{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}"; Flags: uninsdeletekey
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\ProgId"; ValueType: string; ValueName: ""; ValueData: "Oudin.OPC.RTD"; Flags: uninsdeletekey
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: ""; ValueData: "mscoree.dll"; Flags: uninsdeletekey
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "OudinOpcRtd.Server"
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "{#AssemblyIdentity}"
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{17A54C08-83BA-4E0C-B26C-9C9C875FB15A}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"

[Code]
function CodeBase(Param: String): String;
var
  Path: String;
begin
  Path := ExpandConstant('{app}\OudinOpcRtd.dll');
  StringChangeEx(Path, '\', '/', True);
  StringChangeEx(Path, '%', '%25', True);
  StringChangeEx(Path, '#', '%23', True);
  StringChangeEx(Path, ' ', '%20', True);
  Result := 'file:///' + Path;
end;
