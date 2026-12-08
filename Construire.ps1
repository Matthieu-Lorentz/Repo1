param([string]$Empreinte, [string]$Iscc, [Parameter(Mandatory=$true)][uri]$OpcUrl)
$ErrorActionPreference = 'Stop'
if (-not $OpcUrl.IsAbsoluteUri -or $OpcUrl.Scheme -ne 'opc.tcp' -or $OpcUrl.UserInfo) {
    throw 'Fournir une URL opc.tcp absolue, sans identifiants.'
}
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Lancer depuis Windows PowerShell 5.1 sur le poste de preparation.'
}
if (-not $Empreinte) {
    $ancienne = Join-Path $env:LOCALAPPDATA 'OudinOpcRtd\server-thumbprint.txt'
    if (Test-Path $ancienne) { $Empreinte = Get-Content $ancienne -Raw }
}
$Empreinte = ($Empreinte -replace '[\s:\u200e\u200f]', '').ToUpperInvariant()
if ($Empreinte -notmatch '\A[0-9A-F]{40}\z') {
    throw 'Fournir -Empreinte ou utiliser le poste ou le POC a deja memorise le certificat.'
}
if (-not $Iscc) {
    $racines = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, "$env:LOCALAPPDATA\Programs") |
        Where-Object { $_ }
    $candidats = foreach ($racine in $racines) {
        foreach ($version in 7, 6) { Join-Path $racine "Inno Setup $version\ISCC.exe" }
    }
    $Iscc = $candidats | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $Iscc -or -not (Test-Path $Iscc)) { throw 'Inno Setup 6 ou 7 introuvable. Utiliser -Iscc avec le chemin de ISCC.exe.' }

$dotnet = (Get-Command dotnet -ErrorAction Stop).Source
$payload = Join-Path $PSScriptRoot 'payload'
$sortie = Join-Path $PSScriptRoot 'dist'
New-Item -ItemType Directory -Path $payload, $sortie -Force | Out-Null
$reader = Join-Path $payload 'Reader'
& $dotnet publish (Join-Path $PSScriptRoot 'Reader\Reader.csproj') -c Release -r win-x64 --self-contained true -o $reader
if ($LASTEXITCODE -ne 0) { throw 'Compilation du lecteur OPC impossible.' }
Set-Content (Join-Path $reader 'server-url.txt') -Value $OpcUrl.AbsoluteUri -Encoding Ascii
Set-Content (Join-Path $reader 'server-thumbprint.txt') -Value $Empreinte -Encoding Ascii

$dll = Join-Path $payload 'OudinOpcRtd.dll'
if (Test-Path $dll) { Remove-Item $dll }
Add-Type -Path (Join-Path $PSScriptRoot 'Rtd.cs') -ReferencedAssemblies 'System.Windows.Forms.dll' -OutputAssembly $dll -OutputType Library
$identity = [Reflection.AssemblyName]::GetAssemblyName($dll).FullName

$xlam = Join-Path $payload 'Oudin OPC.xlam'
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    try {
        $null = $book.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'Interface.bas'))
        $null = $book.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'Ecriture.bas'))
    } catch {
        throw 'Excel doit autoriser l acces au modele objet du projet VBA sur le poste de preparation.'
    }
    $book.IsAddin = $true
    $book.SaveAs($xlam, 55)
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
}

# Add the RibbonX part and package relationship to the Excel-generated add-in.
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($xlam, [IO.Compression.ZipArchiveMode]::Update)
try {
    $entry = $zip.GetEntry('_rels/.rels')
    $stream = [IO.StreamReader]::new($entry.Open())
    try { [xml]$rels = $stream.ReadToEnd() } finally { $stream.Dispose() }
    $rel = $rels.CreateElement('Relationship', $rels.DocumentElement.NamespaceURI)
    $rel.SetAttribute('Id', 'rIdOudinRibbon')
    $rel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility')
    $rel.SetAttribute('Target', 'customUI/customUI.xml')
    $null = $rels.DocumentElement.AppendChild($rel)
    $entry.Delete()
    $stream = $zip.CreateEntry('_rels/.rels').Open()
    try { $rels.Save($stream) } finally { $stream.Dispose() }
    $part = $zip.CreateEntry('customUI/customUI.xml').Open()
    try {
        $bytes = [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'Ruban.xml'))
        $part.Write($bytes, 0, $bytes.Length)
    } finally { $part.Dispose() }
} finally { $zip.Dispose() }

& $Iscc "/DAssemblyIdentity=$identity" (Join-Path $PSScriptRoot 'Setup.iss')
if ($LASTEXITCODE -ne 0) { throw 'Compilation de l installateur impossible.' }
Write-Host "Installateur : $(Join-Path $sortie 'Setup-OPC-Excel.exe')"
