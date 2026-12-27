param([string]$Selbsttest, [switch]$Minimiert)
# Akku-Tool - Start: Doppelklick auf "Akku-Tool.lnk"
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$quelle = Join-Path $dir 'AkkuTool.cs'
$refs = 'System.Windows.Forms', 'System.Drawing', 'System.Management', 'System.Xml', 'System.Core'

# Schnellstart: kompiliertes Programm zwischenspeichern; neu kompiliert wird nur, wenn sich AkkuTool.cs geaendert hat
$geladen = $false
try {
    $cache = Join-Path $env:LOCALAPPDATA 'AkkuTool\cache'
    if (-not (Test-Path $cache)) { New-Item -ItemType Directory -Path $cache | Out-Null }
    $hash = (Get-FileHash -Path $quelle -Algorithm SHA256).Hash.Substring(0, 16)
    $dll = Join-Path $cache ("AkkuTool_" + $hash + ".dll")
    if (-not (Test-Path $dll)) {
        Add-Type -Path $quelle -ReferencedAssemblies $refs -OutputAssembly $dll -OutputType Library
        # alte Versionen aufraeumen (eine laufende Instanz kann ihre DLL noch sperren)
        Get-ChildItem $cache -Filter 'AkkuTool_*.dll' | Where-Object { $_.FullName -ne $dll } |
            ForEach-Object { try { Remove-Item $_.FullName -ErrorAction Stop } catch {} }
    }
    Add-Type -Path $dll
    $geladen = $true
} catch { }
if (-not $geladen) { Add-Type -Path $quelle -ReferencedAssemblies $refs }

if ($Selbsttest) {
    [AkkuTool.Hauptfenster]::SelfTest($Selbsttest)
} else {
    [AkkuTool.Hauptfenster]::Run($MyInvocation.MyCommand.Path, [bool]$Minimiert)
}
