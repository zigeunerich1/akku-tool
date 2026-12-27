param(
    [Parameter(Mandatory = $true)][string]$Ausgabe,
    [string]$Modus,
    [int]$Start = 0,
    [int]$Stop = 0
)
# Liest bzw. setzt die Akku-Ladekonfiguration im Dell-BIOS (WMI, braucht Adminrechte).
# Wird vom Akku-Tool mit "Als Administrator ausfuehren" gestartet.
$ns = 'root/dcim/sysman/biosattributes'
$out = New-Object System.Collections.Generic.List[string]
try {
    if ($Modus) {
        $ok = @('Standard', 'Express', 'PrimAcUse', 'Adaptive', 'Custom')
        if ($ok -notcontains $Modus) { throw "Ungueltiger Modus $Modus" }
        $if = Get-CimInstance -Namespace $ns -ClassName BIOSAttributeInterface -ErrorAction Stop
        function Set-DellAttr([string]$n, [string]$v) {
            $r = Invoke-CimMethod -InputObject $if -MethodName SetAttribute -Arguments @{
                SecType = [uint32]0; SecHndCount = [uint32]0; SecHandle = [byte[]]@(); AttributeName = $n; AttributeValue = $v }
            $out.Add("SET;$n;$v;$($r.Status)")
            return [int]$r.Status
        }
        $fehler = 0
        if ($Modus -eq 'Custom') {
            if ($Start -lt 50 -or $Start -gt 95 -or $Stop -lt 55 -or $Stop -gt 100 -or ($Stop - $Start) -lt 5) { throw "Ungueltige Grenzen $Start/$Stop" }
            # Reihenfolge so waehlen, dass Start < Stop immer gilt
            $fehler += Set-DellAttr 'PrimaryBattChargeCfg' 'Custom'
            $akt = Get-CimInstance -Namespace $ns -ClassName IntegerAttribute | Where-Object AttributeName -eq 'CustomChargeStop'
            if ($akt -and [int]$akt.CurrentValue -le $Start) {
                $fehler += Set-DellAttr 'CustomChargeStop' "$Stop"; $fehler += Set-DellAttr 'CustomChargeStart' "$Start"
            } else {
                $fehler += Set-DellAttr 'CustomChargeStart' "$Start"; $fehler += Set-DellAttr 'CustomChargeStop' "$Stop"
            }
        } else {
            $fehler += Set-DellAttr 'PrimaryBattChargeCfg' $Modus
        }
        $out.Add("ERGEBNIS;$fehler")
    }
    foreach ($a in Get-CimInstance -Namespace $ns -ClassName EnumerationAttribute -ErrorAction Stop) {
        if ($a.AttributeName -match 'Batt|Charge') { $out.Add("ENUM;$($a.AttributeName);$($a.CurrentValue);$(($a.PossibleValue) -join ',')") }
    }
    foreach ($a in Get-CimInstance -Namespace $ns -ClassName IntegerAttribute -ErrorAction Stop) {
        if ($a.AttributeName -match 'Batt|Charge') { $out.Add("INT;$($a.AttributeName);$($a.CurrentValue);$($a.LowerBound);$($a.UpperBound)") }
    }
    $out.Add('OK')
} catch {
    $out.Add("FEHLER;$($_.Exception.Message)")
}
[IO.File]::WriteAllLines($Ausgabe, $out, (New-Object Text.UTF8Encoding $false))
