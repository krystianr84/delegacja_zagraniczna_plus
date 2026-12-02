# Budowanie, testy i wydawanie

Dokument dla osób, które chcą zmieniać kalkulator. Do samego korzystania z niego wystarczy [README](../README.md).

Pliki `.xlsx` są **generowane** – nie edytuj ich ręcznie, zmieniaj `build/build.py` (kalkulator zagraniczny), `build/build_krajowa.py` (krajowy) albo wspólny `build/wspolne.py`. Notatki techniczne i sprawdzone pułapki (ustawienia regionalne, parsowanie kursów NBP, ochrona arkuszy) są w [`CLAUDE.md`](../CLAUDE.md).

## Struktura repozytorium

```
├── wydanie/                 pliki publikowane w Wydaniach: z przykładowymi danymi i pusty szablon (_pusty)
├── build/
│   ├── build.py             kalkulator zagraniczny: układ, formaty, dane, walidacje → .xlsx + formulas.json + layout.json
│   ├── build_krajowa.py     kalkulator krajowy → .xlsx + formulas_krajowa.json + layout_krajowa.json
│   ├── wspolne.py           wspólne style, helpery, kwota słownie i druk delegacji (używane przez oba build*.py)
│   ├── apply.ps1            Excel przez COM: wpisuje formuły, przelicza, chroni arkusze, zapisuje (-Formuly formulas_krajowa.json)
│   ├── verify.ps1           przelicza plik, szuka błędów #..., wypisuje wyniki (rozpoznaje plik krajowy)
│   ├── test.ps1             testy regresji kalkulatora zagranicznego (m.in. przypadek kontrolny)
│   ├── test_krajowa.ps1     testy regresji kalkulatora krajowego (progi § 7, posiłki, kontrole)
│   ├── export_raport.ps1    eksport wybranego arkusza do PDF (podgląd wydruku)
│   ├── przenies_dane.ps1    przenosi wpisane dane ze starego pliku do świeżo zbudowanego
│   ├── wydanie.ps1          buduje publiczne pliki obu kalkulatorów w wydanie/, uruchamia testy, czyści metadane
│   ├── social_preview.py    obrazek podglądu repo (docs/social-preview.png) ze zrzutów w docs/
│   ├── kraje.json           120 państw: [nazwa, waluta, dieta, limit noclegu]
│   ├── formulas*.json       wygenerowane formuły (składnia angielska) – widać w nich zmiany logiki
│   └── layout*.json         wygenerowane adresy pól wejściowych
├── docs/                    zrzuty ekranu, obrazek podglądu repo (social-preview.png) i ten dokument
├── .github/ISSUE_TEMPLATE/  formularze zgłoszeń (błąd w wyliczeniu, plik nie działa, propozycja)
├── CHANGELOG.md             historia zmian
├── CLAUDE.md                notatki techniczne i pułapki (dla Claude Code)
└── LICENSE                  licencja MIT
```

Arkusze kalkulatora zagranicznego: **Kalkulator**, **Raport**, **Delegacja**, **Instrukcja**, **Kursy NBP**, **Kraje** (stawki diet), **Parametry** (procenty za posiłki).

Arkusze kalkulatora krajowego: **Kalkulator**, **Raport**, **Delegacja**, **Instrukcja**, **Parametry** (dieta za dobę i procenty za posiłki). Druk **Delegacja** jest wspólny (`druk_delegacji()` w `wspolne.py`) – zmiana druku dotyczy obu plików.

## Budowanie

Potrzebne: Windows z Excelem, Python 3 z `openpyxl` (`pip install -r requirements.txt`), PowerShell 7 (`pwsh`) i internet.

Budowa ma dwa etapy i **zawsze trzeba uruchomić oba**. Formuły są wpisywane przez Excel, bo openpyxl źle zapisuje funkcje tablic dynamicznych (prefiksy `_xlfn.`, niejawne przecięcie `@`).

Publiczne pliki w `wydanie/` buduje jeden skrypt – dla każdego z kalkulatorów plik z przykładowymi danymi (sprawdzany testami) i pusty szablon `_pusty.xlsx` (`--pusty`, sprawdzany pod kątem błędów `#...`). Na koniec usuwa z metadanych plików nazwę użytkownika, którą Excel dopisuje przy zapisie. Przy błędzie formuł albo nieudanym teście skrypt przerywa pracę:

```bash
pwsh -NoProfile -File build/wydanie.ps1
```

Ręcznie, krok po kroku:

```bash
cd build
python build.py ../wydanie/Kalkulator_delegacji_zagranicznej.xlsx       # struktura → .xlsx (jeszcze bez formuł)
pwsh -NoProfile -File apply.ps1  -File "<pełna ścieżka do .xlsx>"        # formuły, przeliczenie, ochrona
pwsh -NoProfile -File verify.ps1 -File "<pełna ścieżka do .xlsx>"        # kontrola wyników i błędów #...

# kalkulator krajowy
python build_krajowa.py ../wydanie/Kalkulator_delegacji_krajowej.xlsx
pwsh -NoProfile -File apply.ps1  -File "<pełna ścieżka do .xlsx>" -Formuly formulas_krajowa.json
pwsh -NoProfile -File verify.ps1 -File "<pełna ścieżka do .xlsx>"
```

Bez argumentu `build.py` i skrypty działają na roboczym pliku `Kalkulator_delegacji_zagranicznej.xlsx` w katalogu głównym (`build_krajowa.py` – na `Kalkulator_delegacji_krajowej.xlsx`; skryptom `.ps1` podaj go w `-File`). Robocze pliki zawierają prawdziwe dane i nie trafiają do repozytorium (`.gitignore`). Przebudowa kasuje wpisane dane, więc przed nią zrób kopię, a po `apply.ps1` przywróć dane: `pwsh -NoProfile -File przenies_dane.ps1 -Z "<kopia>.xlsx"` (plik krajowy: dodaj `-File "<plik>"`; rodzaj kalkulatora rozpoznawany jest sam). Pola są opisane nazwami w `layout*.json`; plik z poprzedniego układu przenieś z `-ZLayout`: 2.9 (przed sekcją „Przejazdy”) – `layout_2.9.json` (krajowy 1.3: `layout_krajowa_1.3.json`), przed 2.9 (5 etapów, jeden wiersz noclegów) – `layout_2.8.json` (krajowy: `layout_krajowa_1.2.json`). Próbne buildy rób z argumentem `../wydanie/...xlsx` – bez niego `build.py` nadpisuje roboczy plik.

## Testy

`build/test.ps1` otwiera plik w Excelu (bez zapisywania) i sprawdza 46 przypadków: przykład z `build.py`, kilometrówkę (odcinek, jazdy na miejscu, zmiana stawki, tekst na druku i wszystkie kontrole), przypadek kontrolny (Węgry), 8 etapów, zmianę czasu (jesień i wiosna), należność na wyżywienie (§ 14 ust. 4), pobyt w szpitalu, limit noclegów, kilka rachunków w tabelach kosztów, krótki wyjazd (1/3 diety), kilka miejscowości w jednym kraju (jeden pobyt, posiłki w grupie etapów), ryczałty (nocleg, dojazd z dworca, komunikacja miejscowa, nadmiar noclegów), pusty etap między krajami, tekst zamiast daty, nadmiar posiłków, powrót przed wjazdem, brak kursu, kurs ręczny (poprawny i bez nr tabeli) oraz kwotę słownie na druku Delegacji (odmiana złoty/złote/złotych, puste pole przy zerze). Dla poprawnych danych porównuje kwoty diety i ogółem (także na druku Delegacji) i szuka błędów `#...` we wszystkich arkuszach. NBP chwilowo odrzuca zapytania po kilkuset w krótkim czasie – test wtedy czeka i przelicza ponownie, więc całość może potrwać kilka minut. Kod wyjścia 1 oznacza, że któryś test nie przeszedł.

```bash
pwsh -NoProfile -File build/test.ps1                      # domyślnie wydanie/Kalkulator_delegacji_zagranicznej.xlsx
```

`build/test_krajowa.ps1` sprawdza 39 przypadków kalkulatora krajowego: przykład z `build_krajowa.py`, kilometrówkę (odcinek, jazdy na miejscu, zmiana stawki, kontrole), zmianę czasu (jesień i wiosna), 8 miejscowości, tabele noclegów i innych wydatków, limit noclegów, wszystkie progi § 7 (7:59, 8:00, 12:00 i 12:01 h, 24 h, doba + 8 h i doba + 8 h 01 min), posiłki (dieta do zera, całodzienne wyżywienie), podróż do miejscowości zamieszkania, przejazd powrotny w kwocie ogółem i na druku, każdą regułę kontroli danych, ryczałty (nocleg 150%, komunikacja miejscowa 20%, nadmiar noclegów) i puste pole słownie. Nie potrzebuje internetu.

```bash
pwsh -NoProfile -File build/test_krajowa.ps1              # domyślnie wydanie/Kalkulator_delegacji_krajowej.xlsx
```

Testy potrzebują Excela (zagraniczne także internetu), więc nie da się ich uruchomić w GitHub Actions.

Test scenariusza bez zapisywania zmian w pliku (tu: przypadek kontrolny – oczekiwany wynik 4 dni 4 godz. 0 min, 190,67 EUR, 834,92 PLN). Adres bez nazwy arkusza dotyczy Kalkulatora; inne arkusze: `Kursy NBP!F8=4.4`:

```bash
pwsh -NoProfile -File verify.ps1 -File "<.xlsx>" -Set "C15=Węgry;D15=2026-09-28 12:00;E15=0;C16=;D16=;E16=;D20=2026-10-02 16:00;K7=2026-10-08;K8=w dniu daty kursu"
pwsh -NoProfile -File export_raport.ps1 -File "<.xlsx>" -Sheet Delegacja -Pdf "$TEMP/d.pdf"
```

## Wydanie nowej wersji

1. Zmień `WERSJA` / `WERSJA_DATA` w `build/build.py` (kalkulator krajowy ma własną wersję w `build/build_krajowa.py`) i dopisz zmiany do [`CHANGELOG.md`](../CHANGELOG.md).
2. Zbuduj publiczny plik: `pwsh -NoProfile -File build/wydanie.ps1`. Jeśli zmienił się wygląd albo numer wersji (widoczny w nagłówku), odśwież zrzuty w `docs/`: eksport arkuszy Kalkulator, Raport i Delegacja z `wydanie/` przez `export_raport.ps1 -Sheet …`, potem `pdftoppm -r 110 -png` i przycięcie białych marginesów (strona 1 Kalkulatora i Raportu, obie strony Delegacji). Na koniec `python build/social_preview.py` i wgranie `docs/social-preview.png` w **Settings → General → Social preview** (GitHub nie ma do tego API).
3. Zatwierdź zmiany i wypchnij je na GitHub.
4. Na GitHubie: **Releases → Draft a new release**, tag `vX.Y`, tytuł „Wersja X.Y”, w opisie zmiany z `CHANGELOG.md`. Dołącz wszystkie cztery pliki z `wydanie/` (`Kalkulator_delegacji_zagranicznej.xlsx`, `Kalkulator_delegacji_zagranicznej_pusty.xlsx`, `Kalkulator_delegacji_krajowej.xlsx`, `Kalkulator_delegacji_krajowej_pusty.xlsx`) **pod tymi samymi nazwami** – linki „Pobierz” w README prowadzą zawsze do plików o tych nazwach w najnowszym wydaniu. Jeśli zmienił się przykład w `build.py` albo stawki, popraw tabelę „Przykład krok po kroku” w README.

## Aktualizacja stawek

Po zmianie przepisów popraw `build/kraje.json` (kraj, waluta, dieta dzienna, limit noclegu) i wydaj nową wersję. Procenty za posiłki są w arkuszu **Parametry**. Dieta krajowa: stała `DIETA_ZL` i procenty w `build/build_krajowa.py` (arkusz **Parametry** pliku krajowego); po zmianie popraw też sekcję „Delegacja krajowa” w README.
