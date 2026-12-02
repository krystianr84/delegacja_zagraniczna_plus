param([string]$File = (Join-Path $PSScriptRoot "..\wydanie\Kalkulator_delegacji_zagranicznej.xlsx"))
# Testy regresji na pliku z przykładowymi danymi z build.py (domyślnie wydanie/). Plik nie jest zapisywany.
# Każdy przypadek: zmiany danych (-Set jak w verify.ps1), oczekiwany początek komunikatu kontroli E1 i kwoty (tekst jak w polskim Excelu).
# Kod wyjścia 1, gdy którykolwiek przypadek się nie zgadza. Wymaga internetu (kursy NBP).
$OutputEncoding = [Console]::OutputEncoding = [Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"   # błąd Excela (np. plik się nie otwiera) przerywa testy z kodem wyjścia 1
$File = [IO.Path]::GetFullPath($File)
$L = Get-Content (Join-Path $PSScriptRoot "layout.json") -Raw -Encoding utf8 | ConvertFrom-Json
$RET = "D$($L.RET)"   # powrót przez granicę
$kontrolny = "C15=Węgry;D15=2026-09-28 12:00;E15=0;C16=;D16=;E16=;$RET=2026-10-02 16:00;K7=2026-10-08;K8=w dniu daty kursu"
# kwota słownie na druku Delegacji: ogółem = dieta z przykładu (930,46) + inne wydatki, noclegi wyzerowane
# noclegi wg rachunków: tabela od NO0 (przykład: 2 rachunki 220 + 160 EUR), inne wydatki: tabela od IN0
$noc = "C$($L.NO0)"; $bezNoc = "C$($L.NO0)=;C$($L.NO0 + 1)="; $inne = "C$($L.IN0)"
$bezKraju = "C15=;D15=;E15=;C16=;D16=;E16=;$bezNoc"
# kilometrówka (sekcja 3): przełącznik, odcinek 1 (pojazd F, km G, koszt H), jazda na miejscu 1
$kmOn = "$($L.POLA.KM_ON)=tak"; $o1 = $L.PR0; $j1 = $L.JM0
$auto = "F$o1=auto > 900 cm³;G$o1=920"
$przypadki = @(
    @{ N = "przykład z build.py (Niemcy + Austria)"; Set = ""; E1 = "OK"; Dieta = "930,46"; Wyplata = "930,46 zł"; Ogolem = "2 570,96"; Slownie = "dwa tysiące pięćset siedemdziesiąt złotych i 96/100" },
    @{ N = "przypadek kontrolny (Węgry)"; Set = $kontrolny; E1 = "OK"; Dieta = "834,92" },
    @{ N = "krótki wyjazd 7,5 h → 1/3 diety"; Set = "C16=;D16=;E16=;E15=1;$RET=2026-09-14 18:00"; E1 = "OK"; Dieta = "38,77" },
    @{ N = "dwie miejscowości w Niemczech = jeden pobyt (jak przykład)"; Set = "E15=1;C16=Niemcy;D16=2026-09-15 18:00;E16=1;F16=0;G16=0;C17=Austria;D17=2026-09-16 14:00;E17=2;F17=0;G17=0"; E1 = "OK"; Dieta = "930,46" },
    @{ N = "trzy miejscowości w Niemczech = jeden pobyt"; Set = "C16=Niemcy;D16=2026-09-15 08:00;E16=0;F16=0;G16=0;C17=Niemcy;D17=2026-09-15 20:00;E17=0;F17=0;G17=0;C18=Austria;D18=2026-09-16 14:00;E18=2;F18=0;G18=0"; E1 = "OK"; Dieta = "930,46" },
    @{ N = "posiłki ponad doby grupy etapów z tym samym krajem"; Set = "E15=2;C16=Niemcy;D16=2026-09-15 18:00;E16=2;F16=0;G16=0;C17=Austria;D17=2026-09-16 14:00;E17=2;F17=0;G17=0"; E1 = "Więcej posiłków niż dni" },
    @{ N = "ryczałty: samochodem (domyślnie) → tylko nocleg 25% limitu"; Set = "Ryczałty!I10=1;Ryczałty!K10=tam i z powrotem"; E1 = "OK"; Ogolem = "2 754,44" },
    @{ N = "ryczałty: nocleg + dojazd z dworca + komunikacja miejscowa"; Set = "Ryczałty!I5=nie;Ryczałty!I10=1;Ryczałty!K10=tam i z powrotem"; E1 = "OK"; Dieta = "930,46"; Wyplata = "1 462,76 zł"; Ogolem = "3 103,26" },
    @{ N = "ryczałty: dojazd w jedną stronę, bez komunikacji"; Set = "Ryczałty!I5=nie;Ryczałty!I6=nie;Ryczałty!K11=w jedną stronę"; E1 = "OK"; Ogolem = "2 694,00" },
    @{ N = "ryczałty: więcej noclegów bez rachunku niż nocy"; Set = "Ryczałty!I10=3"; E1 = "Więcej noclegów bez rachunku" },
    @{ N = "szpital 2 doby (Węgry): 4,33 diety − 2 × 75%"; Set = "$kontrolny;K15=2"; E1 = "OK"; Dieta = "545,92" },
    @{ N = "szpital przez cały pobyt → 25% diety"; Set = "$kontrolny;K15=5"; E1 = "OK"; Dieta = "208,74" },
    @{ N = "szpital: więcej dób niż pobytu"; Set = "$kontrolny;K15=6"; E1 = "Więcej dób w szpitalu" },
    @{ N = "noclegi wg rachunków ponad limit → limit 2×170 + 2×150 = 640 EUR"; Set = "$noc=2000;C$($L.NO0 + 1)="; E1 = "OK"; Ogolem = "3 693,40" },
    @{ N = "noclegi ponad limit za zgodą pracodawcy"; Set = "$noc=2000;C$($L.NO0 + 1)=;Ryczałty!I7=tak"; E1 = "OK"; Ogolem = "9 564,66" },
    @{ N = "noclegi wg rachunków, a wszystkie noce bez rachunku"; Set = "Ryczałty!I10=2;Ryczałty!I11=2"; E1 = "Noclegi wg rachunków, a brak nocy" },
    @{ N = "zmiana czasu (jesień): 25.10 0:00–7:30 = 8,5 h"; Set = "C15=Węgry;D15=2026-10-25 00:00;E15=0;C16=;D16=;E16=;$RET=2026-10-25 07:30;K7=2026-10-26;K8=w dniu daty kursu;$bezNoc"; E1 = "OK"; Czas = "8,50" },
    @{ N = "zmiana czasu (wiosna): 29.03 0:00–8:30 = 7,5 h"; Set = "C15=Węgry;D15=2026-03-29 00:00;E15=0;C16=;D16=;E16=;$RET=2026-03-29 08:30;K7=2026-03-30;K8=w dniu daty kursu;$bezNoc"; E1 = "OK"; Czas = "7,50" },
    @{ N = "§14 ust. 4: należność 50 EUR w Niemczech"; Set = "L15=50"; E1 = "OK"; Dieta = "714,61" },
    @{ N = "§14 ust. 4: należność wyższa od diety → 0 w Niemczech"; Set = "L15=200"; E1 = "OK"; Dieta = "500,35" },
    @{ N = "8 etapów w tym samym kraju = jeden pobyt (Węgry)"; Set = "$kontrolny;C16=Węgry;D16=2026-09-28 15:00;E16=0;C17=Węgry;D17=2026-09-28 18:00;E17=0;C18=Węgry;D18=2026-09-29 12:00;E18=0;C19=Węgry;D19=2026-09-29 15:00;E19=0;C20=Węgry;D20=2026-09-29 18:00;E20=0;C21=Węgry;D21=2026-09-30 12:00;E21=0"; E1 = "OK"; Dieta = "834,92" },
    @{ N = "8. etap: 7 × Węgry + Austria"; Set = "$kontrolny;C16=Węgry;D16=2026-09-28 15:00;E16=0;C17=Węgry;D17=2026-09-28 18:00;E17=0;C18=Węgry;D18=2026-09-29 12:00;E18=0;C19=Węgry;D19=2026-09-29 15:00;E19=0;C20=Węgry;D20=2026-09-29 18:00;E20=0;C21=Węgry;D21=2026-09-30 12:00;E21=0;C22=Austria;D22=2026-10-01 16:00"; E1 = "OK"; Dieta = "891,85" },
    @{ N = "noclegi: trzeci rachunek w PLN"; Set = "C$($L.NO0 + 2)=100;D$($L.NO0 + 2)=PLN"; E1 = "OK"; Ogolem = "2 670,96" },
    @{ N = "inne wydatki: 10 PLN + 5 EUR"; Set = "$inne=10;C$($L.IN0 + 1)=5;D$($L.IN0 + 1)=EUR"; E1 = "OK"; Ogolem = "2 602,55" },
    @{ N = "pusty etap między krajami"; Set = "C16=;D16=;E16=;C17=Austria;D17=2026-09-16 14:00"; E1 = "Nie zostawiaj pustego etapu" },
    @{ N = "tekst zamiast daty"; Set = "D15=abc"; E1 = "Niepoprawna data" },
    @{ N = "więcej posiłków niż dób"; Set = "E15=9"; E1 = "Więcej posiłków niż dni" },
    @{ N = "powrót przed wjazdem"; Set = "$RET=2026-09-15 10:00"; E1 = "Powrót przez granicę musi być po" },
    @{ N = "brak kursu (data z przyszłości)"; Set = "K7=2099-12-31"; E1 = "Brak kursu NBP" },
    @{ N = "kurs ręczny zamiast NBP (Węgry, 4,4)"; Set = "$kontrolny;K7=2099-12-31;Kursy NBP!F8=4.4;Kursy NBP!G8=2026-10-08;Kursy NBP!H8=196/A/NBP/2026"; E1 = "OK"; Dieta = "838,95" },
    @{ N = "słownie: 932 → złote"; Set = "$bezNoc;$inne=1.54"; E1 = "OK"; Slownie = "dziewięćset trzydzieści dwa złote i 00/100" },
    @{ N = "słownie: 935 → złotych"; Set = "$bezNoc;$inne=4.54"; E1 = "OK"; Slownie = "dziewięćset trzydzieści pięć złotych i 00/100" },
    @{ N = "słownie: 1012 → złotych (12–14)"; Set = "$bezNoc;$inne=81.54"; E1 = "OK"; Slownie = "jeden tysiąc dwanaście złotych i 00/100" },
    @{ N = "słownie: 1022 → złote"; Set = "$bezNoc;$inne=91.54"; E1 = "OK"; Slownie = "jeden tysiąc dwadzieścia dwa złote i 00/100" },
    @{ N = "słownie: 1 → złoty"; Set = "$bezKraju;$inne=1"; E1 = "Wybierz kraj"; Slownie = "jeden złoty i 00/100" },
    @{ N = "słownie: pusty druk → puste pole"; Set = $bezKraju; E1 = "Wybierz kraj"; Slownie = "" },
    @{ N = "kurs ręczny bez nr tabeli"; Set = "Kursy NBP!F8=4.4;Kursy NBP!G8=2026-10-08"; E1 = "Kurs ręczny: uzupełnij" },
    @{ N = "kilometrówka: 920 km autem > 900 cm³ (1,15 zł)"; Set = "$kmOn;$auto"; E1 = "OK"; Dieta = "930,46"; Ogolem = "3 628,96"; DrukKm = "samochód służbowy 920 km × 1,15 zł" },
    @{ N = "kilometrówka: jazdy na miejscu 60 km motocyklem"; Set = "$kmOn;F$j1=motocykl;G$j1=60"; E1 = "OK"; Ogolem = "2 612,36" },
    @{ N = "kilometrówka: stawka zmieniona w Parametry (1,00 zł)"; Set = "$kmOn;F$o1=auto > 900 cm³;G$o1=100;Parametry!C14=1"; E1 = "OK"; Ogolem = "2 670,96" },
    @{ N = "kilometrówka: km przy wyłączonej opcji"; Set = "$auto"; E1 = "Wpisano kilometry" },
    @{ N = "kilometrówka: włączona bez km"; Set = $kmOn; E1 = "Kilometrówka włączona" },
    @{ N = "kilometrówka: km bez pojazdu"; Set = "$kmOn;G$o1=100"; E1 = "Wybierz pojazd" },
    @{ N = "kilometrówka: auto elektryczne bez stawki"; Set = "$kmOn;F$o1=auto elektryczne;G$o1=100"; E1 = "Brak stawki za 1 km" },
    @{ N = "kilometrówka: km i koszt biletu w jednym odcinku"; Set = "$kmOn;$auto;H$o1=50"; E1 = "Odcinek z kilometrami" },
    @{ N = "kilometrówka: Ryczałty – podróż samochodem = nie"; Set = "$kmOn;$auto;Ryczałty!I5=nie"; E1 = "Kilometrówka, a w arkuszu Ryczałty" }
)
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$bledy = 0
try {
    foreach ($p in $przypadki) {
        $wb = $x.Workbooks.Open($File, 0, $true)
        try {
            $k = $wb.Worksheets.Item("Kalkulator"); $w = $wb.Worksheets.Item($L.WYL)   # wyliczenia diety
            if ($p.Set) { foreach ($kv in $p.Set.Split(";")) { $a, $v = $kv.Split("=", 2); if ($a -match "^(.+)!(.+)$") { $wb.Worksheets.Item($Matches[1]).Range($Matches[2]).Formula = $v } else { $k.Range($a).Formula = $v } } }
            $x.CalculateFull()
            # NBP chwilowo odrzuca zapytania po kilkuset w krótkim czasie (16 przypadków × ~20 zapytań) – przy nieudanym
            # pobraniu kursu z daty nie z przyszłości odczekaj i przelicz ponownie (do 6 × 10 s)
            $kn = $wb.Worksheets.Item("Kursy NBP")
            for ($proba = 0; $proba -lt 6; $proba++) {
                $c5 = $kn.Range("C5").Value2
                $blad = @($L.KRS0..$L.KRS1 | Where-Object { [string]$kn.Range("N$_").Value2 -eq "BLAD" }).Count
                if (-not $blad -or $c5 -isnot [double] -or $c5 -gt (Get-Date).ToOADate()) { break }
                Start-Sleep -Seconds 10; $x.CalculateFull()
            }
            $wynik = @()
            $e1 = $k.Range("E1").Text
            if (-not $e1.StartsWith($p.E1)) { $wynik += "kontrola: '$e1', oczekiwano '$($p.E1)...'" }
            if ($p.Dieta -and $w.Range("M$($L.RS)").Text -ne $p.Dieta) { $wynik += "dieta: $($w.Range("M$($L.RS)").Text), oczekiwano $($p.Dieta)" }
            if ($p.Czas -and $w.Range("H$($L.R0)").Text -ne $p.Czas) { $wynik += "czas: $($w.Range("H$($L.R0)").Text), oczekiwano $($p.Czas)" }
            if ($p.Wyplata -and $k.Range("I2").Text -ne $p.Wyplata) { $wynik += "do wypłaty: $($k.Range("I2").Text), oczekiwano $($p.Wyplata)" }
            if ($p.Ogolem) {
                $og = $k.Range("F$($L.KT)").Text
                if ($og -ne $p.Ogolem) { $wynik += "ogółem: $og, oczekiwano $($p.Ogolem)" }
                $d = $wb.Worksheets.Item("Delegacja")
                $og2 = $d.Range("I" + $d.Range("F1:F200").Find("Ogółem").Row).Text
                if ($og2 -ne $p.Ogolem) { $wynik += "Delegacja ogółem: $og2, oczekiwano $($p.Ogolem)" }
            }
            if ($p.ContainsKey("Slownie")) {
                $d = $wb.Worksheets.Item("Delegacja")
                $sl = [string]$d.Range("I" + ($d.Range("F1:F200").Find("Ogółem").Row + 1)).Value2
                if ($sl -ne $p.Slownie) { $wynik += "słownie: '$sl', oczekiwano '$($p.Slownie)'" }
            }
            if ($p.DrukKm) {
                $d = $wb.Worksheets.Item("Delegacja"); $f = $d.Range("B1:I200").Find("km ×", [Type]::Missing, -4163, 2)   # szukaj w wartościach, część tekstu
                $t = if ($f) { $f.Text } else { "(brak)" }
                if ($t -ne $p.DrukKm) { $wynik += "druk – środek lokomocji: '$t', oczekiwano '$($p.DrukKm)'" }
            }
            if ($p.E1 -eq "OK") {   # przy poprawnych danych żaden arkusz nie może mieć błędu #...
                # Value2 całego arkusza naraz (szybko); błąd Excela przychodzi jako Int32 (kod CVErr), liczby jako Double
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
