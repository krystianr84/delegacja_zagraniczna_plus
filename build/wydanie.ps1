param([string]$Katalog = (Join-Path $PSScriptRoot "..\wydanie"))
# Buduje publiczne pliki do repozytorium bez ruszania roboczych plików z prawdziwymi danymi – dla obu kalkulatorów:
#  - Kalkulator_delegacji_zagranicznej.xlsx (build.py) i Kalkulator_delegacji_krajowej.xlsx (build_krajowa.py) –
#    z przykładowymi danymi, sprawdzane testami (test.ps1 / test_krajowa.ps1),
#  - <nazwa>_pusty.xlsx – puste szablony (--pusty), sprawdzane przez verify.ps1 (brak błędów #...).
# Ze wszystkich usuwa z metadanych nazwę użytkownika, którą Excel wpisuje przy zapisie (lastModifiedBy).
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"
$Katalog = [IO.Path]::GetFullPath($Katalog)
New-Item -ItemType Directory -Force $Katalog | Out-Null

function Zbuduj([string]$Skrypt, [string]$Formuly, [string]$Plik, [string[]]$Opcje) {
    python (Join-Path $PSScriptRoot $Skrypt) $Plik @Opcje
    if ($LASTEXITCODE) { throw "$Skrypt zakończył się błędem" }
    & (Join-Path $PSScriptRoot "apply.ps1") -File $Plik -Formuly $Formuly
    if ($LASTEXITCODE) { throw "apply.ps1: nie wszystkie formuły udało się wpisać ($Plik)" }
}

function UsunAutora([string]$Plik) {
    Add-Type -AssemblyName System.IO.Compression
    $zip = [IO.Compression.ZipFile]::Open($Plik, "Update")
    try {
        $e = $zip.GetEntry("docProps/core.xml")
        $r = New-Object IO.StreamReader($e.Open()); $xml = $r.ReadToEnd(); $r.Close()
        $xml = $xml -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', ''
        $e.Delete()
        $w = New-Object IO.StreamWriter($zip.CreateEntry("docProps/core.xml").Open(), (New-Object Text.UTF8Encoding $false))
        $w.Write($xml); $w.Close()
    } finally { $zip.Dispose() }
}

$wersje = @(
    @{ Nazwa = "Kalkulator_delegacji_zagranicznej"; Skrypt = "build.py"; Formuly = "formulas.json"; Test = "test.ps1" },
    @{ Nazwa = "Kalkulator_delegacji_krajowej"; Skrypt = "build_krajowa.py"; Formuly = "formulas_krajowa.json"; Test = "test_krajowa.ps1" }
)
foreach ($w in $wersje) {
    $File = Join-Path $Katalog "$($w.Nazwa).xlsx"
    $Pusty = Join-Path $Katalog "$($w.Nazwa)_pusty.xlsx"
    # pusty szablon najpierw – plik z przykładem buduje się na końcu, więc formuły i układ (json) zostają z jego budowy
    Zbuduj $w.Skrypt $w.Formuly $Pusty @("--pusty")
    $bledy = & (Join-Path $PSScriptRoot "verify.ps1") -File $Pusty | Select-String "^BŁĄD"
    if ($bledy) { $bledy; throw "pusty szablon $($w.Nazwa) ma błędy formuł – nie publikuj go" }

    Zbuduj $w.Skrypt $w.Formuly $File @()
    & (Join-Path $PSScriptRoot $w.Test) -File $File
    if ($LASTEXITCODE) { throw "$($w.Test): testy nie przeszły – nie publikuj tego pliku" }

    UsunAutora $File
    UsunAutora $Pusty
    "wydanie: $File"
    "pusty szablon: $Pusty"
}
