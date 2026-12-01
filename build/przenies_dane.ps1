param([Parameter(Mandatory)][string]$Z,
      [string]$File = (Join-Path $PSScriptRoot "..\Kalkulator_delegacji_zagranicznej.xlsx"))
# Kopiuje dane wpisane przez użytkownika (pola wejściowe Kalkulatora i kurs ręczny z Kursów NBP) z pliku -Z do świeżo zbudowanego pliku.
# Oba pliki muszą mieć ten sam układ (layout.json / layout_krajowa.json z ostatniego build.py / build_krajowa.py). Uruchamiaj po build + apply.ps1.
# Kalkulator krajowy (plik bez arkusza „Kursy NBP”) rozpoznawany jest automatycznie.
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
    $src = $x.Workbooks.Open((Resolve-Path $Z).Path, 0, $true)
    $dst = $x.Workbooks.Open((Resolve-Path $File).Path)
    $krajowa = -not ($dst.Worksheets | Where-Object Name -eq "Kursy NBP")
    $L = Get-Content (Join-Path $PSScriptRoot $(if ($krajowa) { "layout_krajowa.json" } else { "layout.json" })) -Raw -Encoding utf8 | ConvertFrom-Json
    if ($krajowa) { $pola = $L.POLA } else {
        $E1 = $L.RET - 1
        $pola = @($L.PRAC, $L.STAN, $L.CEL, $L.NR, $L.DPOL, $L.MIEJ, $L.SROD, $L.WYJ, $L.POW, $L.DKURS, $L.TRYB, $L.ZAL, $L.TERM, $L.DOW,
                  "C$($L.E0):M$E1", "D$($L.RET)", "K$($L.RET):M$($L.RET)", "C$($L.KO0):D$($L.KT - 1)")
    }
    $s = $src.Worksheets.Item("Kalkulator"); $d = $dst.Worksheets.Item("Kalkulator")
    foreach ($a in $pola) {
        # przez Formula (tekst), bo przypisanie Value2 z innego skoroszytu potrafi rzucić błąd rzutowania
        # zablokowane pola docelowe (np. ryczałty liczone od wersji 2.7) się pomija
        foreach ($c in $s.Range($a).Cells) { if (-not $c.HasFormula -and -not $d.Range($c.Address()).Locked) { $d.Range($c.Address()).Formula = [string]$c.Formula } }
    }
    # pola wejściowe arkusza Ryczałty (od wersji 2.7 / krajowej 1.1; starsze pliki go nie mają)
    if ($L.RYCZ -and ($src.Worksheets | Where-Object Name -eq "Ryczałty")) {
        $rs = $src.Worksheets.Item("Ryczałty"); $rd = $dst.Worksheets.Item("Ryczałty")
        foreach ($a in $L.RYCZ) { foreach ($c in $rs.Range($a).Cells) { if (-not $c.HasFormula -and -not $rd.Range($c.Address()).Locked) { $rd.Range($c.Address()).Formula = [string]$c.Formula } } }
    }
    if (-not $krajowa) {
        # kurs ręczny (arkusz Kursy NBP, kolumny F:H) – tylko wiersze z wpisanym kursem
        $ks = $src.Worksheets.Item("Kursy NBP"); $kd = $dst.Worksheets.Item("Kursy NBP")
        foreach ($r in $L.KRS0..$L.KRS1) {
            if ($ks.Range("F$r").Value2 -is [double]) { foreach ($c in "F", "G", "H") { $kd.Range("$c$r").Formula = [string]$ks.Range("$c$r").Formula } }
        }
    }
    $x.CalculateFull()
    $dst.Save()
    "Przeniesiono dane z: $Z"
    "Kontrola: " + $d.Range("E1").Text + " | Ogółem do rozliczenia: " + $d.Range("$(if ($krajowa) { 'C' } else { 'F' })$($L.KT)").Text
} finally { $x.Workbooks.Close(); $x.Quit() }
