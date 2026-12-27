param([string]$Selbsttest, [switch]$Minimiert)
# Akku-Tool - Start: Doppelklick auf "Akku-Tool.lnk"
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
Add-Type -Path (Join-Path $dir 'AkkuTool.cs') -ReferencedAssemblies System.Windows.Forms, System.Drawing, System.Management, System.Xml, System.Core
if ($Selbsttest) {
    [AkkuTool.Hauptfenster]::SelfTest($Selbsttest)
} else {
    [AkkuTool.Hauptfenster]::Run($MyInvocation.MyCommand.Path, [bool]$Minimiert)
}
