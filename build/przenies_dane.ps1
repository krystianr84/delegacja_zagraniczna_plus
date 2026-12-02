param([Parameter(Mandatory)][string]$Z,
      [string]$File = (Join-Path $PSScriptRoot "..\Kalkulator_delegacji_zagranicznej.xlsx"),
      [string]$ZLayout = "")
# Kopiuje dane wpisane przez użytkownika z pliku -Z do świeżo zbudowanego pliku -File (uruchamiaj po build + apply.ps1).
# Pola wejściowe są opisane nazwami w sekcji POLA pliku layout.json / layout_krajowa.json (z ostatniego build.py / build_krajowa.py).
# Plik -Z ze starszego układu: podaj -ZLayout z opisem tamtego układu, np. layout_2.8.json / layout_krajowa_1.2.json
# (pliki sprzed rozszerzenia do 8 etapów). Zakresy o różnych rozmiarach kopiuje się od lewego górnego rogu.
# Docelowe pola są najpierw czyszczone (znikają przykładowe dane z builda); formuły i komórki zablokowane są pomijane.
# Kalkulator krajowy (plik bez arkusza „Kursy NBP”) rozpoznawany jest automatycznie.
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
function Read-Layout([string]$f) {
    if (-not [IO.Path]::IsPathRooted($f)) { $f = Join-Path $PSScriptRoot $f }
    Get-Content $f -Raw -Encoding utf8 | ConvertFrom-Json
}
function Get-Zakres($wb, [string]$adr) {
    # przecinek: bez niego PowerShell rozwija zwracany Range do tablicy komórek
    if ($adr -match "^(.+)!(.+)$") { , $wb.Worksheets.Item($Matches[1]).Range($Matches[2]) } else { , $wb.Worksheets.Item("Kalkulator").Range($adr) }
}
function Get-Adres([int]$r, [int]$c) {
    $l = ""; while ($c -gt 0) { $m = ($c - 1) % 26; $l = [char](65 + $m) + $l; $c = [int][Math]::Floor(($c - 1) / 26) }
    "$l$r"
}
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
    $src = $x.Workbooks.Open((Resolve-Path $Z).Path, 0, $true)
    $dst = $x.Workbooks.Open((Resolve-Path $File).Path)
    $x.Calculation = -4135   # ręczne przeliczanie w trakcie kopiowania (inaczej każdy zapis odpytuje NBP)
    $krajowa = -not ($dst.Worksheets | Where-Object Name -eq "Kursy NBP")
    $L = Read-Layout $(if ($krajowa) { "layout_krajowa.json" } else { "layout.json" })
    $LZ = if ($ZLayout) { Read-Layout $ZLayout } else { $L }
    $n = 0
    foreach ($p in $L.POLA.PSObject.Properties) {
        $rd = Get-Zakres $dst $p.Value
        foreach ($c in $rd.Cells) { if (-not $c.HasFormula -and -not $c.Locked) { $c.Formula = "" } }
        $zs = $LZ.POLA.($p.Name)
        if (-not $zs) { continue }
        try { $rs = Get-Zakres $src $zs } catch { continue }   # starszy plik bez danego arkusza (np. Ryczałty przed 2.7)
        # komórki źródła według położenia względem lewego górnego rogu; adresy tekstowe (Range.Item(r,c) przez COM w pwsh zawodzi)
        foreach ($sc in $rs.Cells) {
            $i = $sc.Row - $rs.Row; $j = $sc.Column - $rs.Column
            if ($i -ge $rd.Rows.Count -or $j -ge $rd.Columns.Count) { continue }
            $dc = $rd.Worksheet.Range((Get-Adres ($rd.Row + $i) ($rd.Column + $j)))
            # przez Formula (tekst), bo przypisanie Value2 z innego skoroszytu potrafi rzucić błąd rzutowania
            if (-not $sc.HasFormula -and -not $dc.HasFormula -and -not $dc.Locked -and [string]$sc.Formula -ne "") { $dc.Formula = [string]$sc.Formula; $n++ }
        }
    }
    $x.Calculation = -4105   # automatyczne
    $x.CalculateFull()
    $dst.Save()
    $d = $dst.Worksheets.Item("Kalkulator")
    "Przeniesiono dane z: $Z ($n komórek)"
    "Kontrola: " + $d.Range("E1").Text + " | Ogółem do rozliczenia: " + $d.Range("$(if ($krajowa) { 'C' } else { 'F' })$($L.KT)").Text
} finally { $x.Workbooks.Close(); $x.Quit() }
