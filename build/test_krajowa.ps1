param([string]$File = (Join-Path $PSScriptRoot "..\wydanie\Kalkulator_delegacji_krajowej.xlsx"))
# Testy regresji kalkulatora krajowego (build_krajowa.py) na pliku z przykładowymi danymi (domyślnie wydanie/). Plik nie jest zapisywany.
# Każdy przypadek: zmiany danych (-Set jak w verify.ps1), oczekiwany początek komunikatu kontroli E1 i kwoty (tekst jak w polskim Excelu;
# dieta 0 wyświetla się jako „-”). Kod wyjścia 1, gdy którykolwiek przypadek się nie zgadza. Nie wymaga internetu.
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"   # błąd Excela (np. plik się nie otwiera) przerywa testy z kodem wyjścia 1
$File = [IO.Path]::GetFullPath($File)
$L = Get-Content (Join-Path $PSScriptRoot "layout_krajowa.json") -Raw -Encoding utf8 | ConvertFrom-Json
$W = $L.WYJ; $P = $L.POW; $E0 = $L.E0
$S = "F$E0"; $O = "G$E0"; $K = "H$E0"   # śniadania, obiady, kolacje (etap 1)
$noc = "C$($L.NO0)"
# kilometrówka (sekcja 3): przełącznik, odcinek 1 (pojazd F, km G, koszt H), jazda na miejscu 1
$kmOn = "$($L.POLA.KM_ON)=tak"; $o1 = $L.PR0; $j1 = $L.JM0   # tabela noclegów wg rachunków (przykład: 480 zł w 1. wierszu)
# podróż jednodniowa od 06:00 bez godzin przyjazdu/wyjazdu, bez posiłków i bez rachunku za nocleg; czas ustawia $P
$dzien = "D$E0=;E$E0=;$S=0;$noc=;$W=2026-11-03 06:00"
$przypadki = @(
    @{ N = "przykład z build_krajowa.py (Gdańsk, 61,5 h, 2 śniadania)"; Set = ""; E1 = "OK"; Dieta = "112,50"; Wyplata = "112,50 zł"; Ogolem = "592,50"; Slownie = "pięćset dziewięćdziesiąt dwa złote i 50/100" },
    @{ N = "7 h 59 min → brak diety"; Set = "$dzien;$P=2026-11-03 13:59"; E1 = "OK"; Dieta = "-" },
    @{ N = "8 h → 50% (próg włącznie)"; Set = "$dzien;$P=2026-11-03 14:00"; E1 = "OK"; Dieta = "22,50" },
    @{ N = "12 h → 50% (próg włącznie)"; Set = "$dzien;$P=2026-11-03 18:00"; E1 = "OK"; Dieta = "22,50" },
    @{ N = "12 h 01 min → 100%"; Set = "$dzien;$P=2026-11-03 18:01"; E1 = "OK"; Dieta = "45,00" },
    @{ N = "24 h → 1 dieta"; Set = "$dzien;$P=2026-11-04 06:00"; E1 = "OK"; Dieta = "45,00" },
    @{ N = "1 doba + 8 h → 1,5 diety"; Set = "$dzien;$P=2026-11-04 14:00"; E1 = "OK"; Dieta = "67,50" },
    @{ N = "1 doba + 8 h 01 min → 2 diety"; Set = "$dzien;$P=2026-11-04 14:01"; E1 = "OK"; Dieta = "90,00" },
    @{ N = "10 h z obiadem → 0 (50% − 50%)"; Set = "$dzien;$P=2026-11-03 16:00;$O=1"; E1 = "OK"; Dieta = "-" },
    @{ N = "10 h ze śniadaniem → 11,25"; Set = "$dzien;$P=2026-11-03 16:00;$S=1"; E1 = "OK"; Dieta = "11,25" },
    @{ N = "13 h, całodzienne wyżywienie → 0"; Set = "$dzien;$P=2026-11-03 19:00;$S=1;$O=1;$K=1"; E1 = "OK"; Dieta = "-" },
    @{ N = "podróż do miejscowości zamieszkania → 0"; Set = "$($L.ZAMIESZK)=tak"; E1 = "OK"; Dieta = "-"; Ogolem = "480,00" },
    @{ N = "przejazd powrotny w ogółem i druku"; Set = "H$($L.PR0 + $L.ETAPY)=150"; E1 = "OK"; Dieta = "112,50"; Ogolem = "742,50" },
    @{ N = "tekst zamiast daty"; Set = "$W=abc"; E1 = "Niepoprawna data" },
    @{ N = "brak wyjazdu"; Set = "$W="; E1 = "Uzupełnij wyjazd" },
    @{ N = "powrót przed wyjazdem"; Set = "$P=2026-11-02 10:00"; E1 = "Powrót musi być po wyjeździe" },
    @{ N = "brak miejscowości docelowej"; Set = "C$E0="; E1 = "Wpisz miejscowość docelową" },
    @{ N = "pusty wiersz między miejscowościami"; Set = "C$($E0 + 2)=Gdynia"; E1 = "Nie zostawiaj pustego wiersza" },
    @{ N = "przyjazd przed wyjazdem z domu"; Set = "D$E0=2026-11-03 05:00"; E1 = "Przyjazd i wyjazd muszą być w kolejności" },
    @{ N = "więcej posiłków niż dób"; Set = "$S=4"; E1 = "Więcej posiłków niż dni" },
    @{ N = "ryczałt za nocleg 150% diety"; Set = "Ryczałty!E10=1"; E1 = "OK"; Ogolem = "660,00" },
    @{ N = "ryczałty: nocleg + komunikacja miejscowa 3 doby × 20%"; Set = "Ryczałty!F5=tak;Ryczałty!E10=1"; E1 = "OK"; Dieta = "112,50"; Wyplata = "207,00 zł"; Ogolem = "687,00" },
    @{ N = "ryczałty: więcej noclegów bez rachunku niż nocy"; Set = "Ryczałty!E10=3"; E1 = "Więcej noclegów bez rachunku" },
    @{ N = "noclegi wg rachunków ponad limit → 2 noce × 900 zł"; Set = "$noc=2000"; E1 = "OK"; Ogolem = "1 912,50" },
    @{ N = "noclegi ponad limit za zgodą pracodawcy"; Set = "$noc=2000;Ryczałty!F6=tak"; E1 = "OK"; Ogolem = "2 112,50" },
    @{ N = "limit przy nocy bez rachunku: 1 × 900 zł + ryczałt 67,50"; Set = "$noc=2000;Ryczałty!E10=1"; E1 = "OK"; Ogolem = "1 080,00" },
    @{ N = "noclegi wg rachunków, a wszystkie noce bez rachunku"; Set = "Ryczałty!E10=2"; E1 = "Noclegi wg rachunków, a brak nocy" },
    @{ N = "zmiana czasu (jesień): 25.10 0:00–12:00 = 13 h → 100%"; Set = "$dzien;$W=2026-10-25 00:00;$P=2026-10-25 12:00"; E1 = "OK"; Dieta = "45,00" },
    @{ N = "zmiana czasu (wiosna): 29.03 0:00–12:30 = 11,5 h → 50%"; Set = "$dzien;$W=2026-03-29 00:00;$P=2026-03-29 12:30"; E1 = "OK"; Dieta = "22,50" },
    @{ N = "8 miejscowości (Gdańsk + 7 kolejnych)"; Set = "C16=Miasto 2;C17=Miasto 3;C18=Miasto 4;C19=Miasto 5;C20=Miasto 6;C21=Miasto 7;C22=Miasto 8"; E1 = "OK"; Dieta = "112,50" },
    @{ N = "noclegi: dwa rachunki 480 + 300 zł"; Set = "C$($L.NO0 + 1)=300"; E1 = "OK"; Ogolem = "892,50" },
    @{ N = "inne wydatki: 20 + 30 zł"; Set = "C$($L.IN0)=20;C$($L.IN0 + 1)=30"; E1 = "OK"; Ogolem = "642,50" },
    @{ N = "słownie: pusty druk → puste pole"; Set = "$W=;$P=;C$E0=;D$E0=;E$E0=;$S=;$noc="; E1 = "Uzupełnij wyjazd"; Slownie = "" },
    @{ N = "kilometrówka: 300 km autem > 900 cm³ (1,15 zł)"; Set = "$kmOn;F$o1=auto > 900 cm³;G$o1=300"; E1 = "OK"; Dieta = "112,50"; Ogolem = "937,50"; DrukKm = "samochód służbowy 300 km × 1,15 zł" },
    @{ N = "kilometrówka: jazdy na miejscu 40 km autem ≤ 900 cm³"; Set = "$kmOn;F$j1=auto ≤ 900 cm³;G$j1=40"; E1 = "OK"; Ogolem = "628,10" },
    @{ N = "kilometrówka: stawka zmieniona w Parametry (1,00 zł)"; Set = "$kmOn;F$o1=auto > 900 cm³;G$o1=100;Parametry!C16=1"; E1 = "OK"; Ogolem = "692,50" },
    @{ N = "kilometrówka: km przy wyłączonej opcji"; Set = "F$o1=auto > 900 cm³;G$o1=300"; E1 = "Wpisano kilometry" },
    @{ N = "kilometrówka: auto elektryczne bez stawki"; Set = "$kmOn;F$o1=auto elektryczne;G$o1=100"; E1 = "Brak stawki za 1 km" },
    @{ N = "kilometrówka: jazdy na miejscu przy ryczałcie na komunikację"; Set = "$kmOn;F$j1=motocykl;G$j1=40;Ryczałty!F5=tak"; E1 = "Jazdy na miejscu kilometrówką" }
)
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$bledy = 0
try {
    foreach ($p in $przypadki) {
        $wb = $x.Workbooks.Open($File, 0, $true)
        try {
            $k = $wb.Worksheets.Item("Kalkulator")
            if ($p.Set) { foreach ($kv in $p.Set.Split(";")) { $a, $v = $kv.Split("=", 2); if ($a -match "^(.+)!(.+)$") { $wb.Worksheets.Item($Matches[1]).Range($Matches[2]).Formula = $v } else { $k.Range($a).Formula = $v } } }
            $x.CalculateFull()
            $wynik = @()
            $e1 = $k.Range("E1").Text
            if (-not $e1.StartsWith($p.E1)) { $wynik += "kontrola: '$e1', oczekiwano '$($p.E1)...'" }
            $w = $wb.Worksheets.Item($L.WYL); $dieta = $w.Range("L$($L.R0)").Text
            if ($p.Dieta -and $dieta -ne $p.Dieta) { $wynik += "dieta: '$dieta', oczekiwano '$($p.Dieta)'  ($($w.Range("B$($L.RN)").Text))" }
            $d = $wb.Worksheets.Item("Delegacja")
            $og = $L.OG
            if ($p.Wyplata -and $k.Range("I2").Text -ne $p.Wyplata) { $wynik += "do wypłaty: $($k.Range("I2").Text), oczekiwano $($p.Wyplata)" }
            if ($p.Ogolem) {
                $ok = $k.Range("C$($L.KT)").Text
                if ($ok -ne $p.Ogolem) { $wynik += "ogółem: $ok, oczekiwano $($p.Ogolem)" }
                $og2 = $d.Range("I$og").Text
                if ($og2 -ne $p.Ogolem) { $wynik += "Delegacja ogółem: $og2, oczekiwano $($p.Ogolem)" }
            }
            if ($p.ContainsKey("Slownie")) {
                $sl = [string]$d.Range("I$($og + 1)").Value2
                if ($sl -ne $p.Slownie) { $wynik += "słownie: '$sl', oczekiwano '$($p.Slownie)'" }
            }
            if ($p.DrukKm) {
                $f = $d.Range("B1:I200").Find("km ×", [Type]::Missing, -4163, 2)   # szukaj w wartościach, część tekstu
                $t = if ($f) { $f.Text } else { "(brak)" }
                if ($t -ne $p.DrukKm) { $wynik += "druk – środek lokomocji: '$t', oczekiwano '$($p.DrukKm)'" }
            }
            if ($p.E1 -eq "OK") {   # przy poprawnych danych żaden arkusz nie może mieć błędu #... (Value2: błąd = Int32)
                foreach ($ws in $wb.Worksheets) {
                    $ur = $ws.UsedRange; $v = $ur.Value2
                    if ($v -isnot [array]) { continue }
                    for ($i = 1; $i -le $v.GetLength(0); $i++) { for ($j = 1; $j -le $v.GetLength(1); $j++) {
                        if ($v[$i, $j] -is [int]) { $wynik += "$($ws.Name)!$($ur.Cells.Item($i, $j).Address(0,0)) = $($ur.Cells.Item($i, $j).Text)" }
                    } }
                }
            }
            if ($wynik) { $bledy++; "BŁĄD  $($p.N)"; $wynik | ForEach-Object { "      $_" } } else { "OK    $($p.N)" }
        } finally { $wb.Close($false) }
    }
} finally { $x.Quit() }
if ($bledy) { "Nie przeszło: $bledy z $($przypadki.Count)"; exit 1 }
"Wszystkie testy przeszły ($($przypadki.Count))."
