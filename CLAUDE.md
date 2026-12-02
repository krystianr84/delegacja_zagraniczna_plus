# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Cel projektu

Kalkulatory diety dla serwisantów w Excelu z automatycznym wypełnianiem druku delegacji (lokalny wzór `DELEGACJA.pdf`, poza repozytorium): **zagraniczny** (`build.py`) i **krajowy** (`build_krajowa.py`, od 29.11.2026). **Liczone** są dieta i ryczałty (arkusz „Ryczałty”: za noclegi bez rachunku, dojazd z/do dworca, komunikacja miejscowa); przejazdy, noclegi wg rachunków, inne wydatki i zaliczka są **wpisywane** kwotami (w zagranicznym z przeliczeniem waluty po kursie NBP) na potrzeby druku delegacji. Kilometrówka – poza zakresem, nie dodawaj bez prośby.

Produktami są `Kalkulator_delegacji_zagranicznej.xlsx` i `Kalkulator_delegacji_krajowej.xlsx` (krajowy bez NBP i walut, nie potrzebuje internetu). Plik jest bez makr, a wszystko liczą formuły. Kursy NBP pobiera `WEBSERVICE` z `api.nbp.pl`, a waluta i stawka diety wynikają z wybranego kraju. Użytkownicy pracują na Excelu desktopowym na Windows (Microsoft 365 / Excel 2024).

## Wersje

Numer wersji to stałe `WERSJA`/`WERSJA_DATA` w `build.py`, widoczne w nagłówku Kalkulatora i w Instrukcji (kalkulator krajowy ma własne w `build_krajowa.py`, obecnie 1.2). Wydanie wersji = zamrożona kopia `Kalkulator_delegacji_zagranicznej ver. X.Y.xlsx` w katalogu głównym (nie nadpisuj jej przy kolejnych zmianach).
- **1.0** – kalkulator diety zagranicznej + Raport.
- **2.8** (02.12.2026) – pobyt w szpitalu (§ 15: kolumna O etapów, ukryta kolumna U = doby grupy, potrącenie w kolumnie J sekcji 3); limit noclegów wg rachunków w obu kalkulatorach (krajowy 1.2) ze zgodą pracodawcy (Ryczałty I7 / F6); kolejne punkty planu: 2.9 = 8 etapów w obu kalkulatorach + tabele noclegów i innych wydatków, 3.0 = kilometrówka.
- **2.7** (01.12.2026) – kolejne etapy z tym samym krajem = jeden pobyt (dieta i posiłki liczone łącznie w etapie głównym; ukryte kolumny pomocnicze P:T w wierszach wyliczeń), Raport pokazuje tylko etapy główne; arkusz „Ryczałty” w obu kalkulatorach (krajowy 1.1), limit noclegu w „Kraje”, procenty w „Parametry”; K7 = „Data przedłożenia rachunku”, opcja K8 „ostatni dzień roboczy przed datą przedłożenia” (porównywana w formułach jest tylko „w dniu daty kursu”); data przedłożenia w Delegacji F70.
- **2.6** (29.11.2026) – kalkulator delegacji krajowej (własna wersja 1.0) wg § 7; wspólny moduł `wspolne.py` (druk delegacji, style, `slownie()`); `test_krajowa.ps1`, `wydanie.ps1` buduje oba.
- **2.5** (09.10.2026) – kwota słownie z odmianą złoty/złote/złotych (`slownie()` z krotką form w `jedn`), puste pole słownie przy ogółem = 0; testy słownie.
- **2.4** (09.10.2026) – kurs ręczny awaryjny (Kursy NBP F:H, zastępuje kurs z WEBSERVICE; data i nr tabeli wymagane – kontrola E1), `-Set` z nazwą arkusza.
- **2.3** (09.10.2026) – przykłady dat w komunikatach w formacie pól (`14.09.2026 10:30`).
- **2.2** (09.10.2026) – kwota słownie w Delegacji (I61) ze słowami „złotych i” przed groszami (parametr `jedn` helpera `slownie()`).
- **2.1** (09.10.2026) – kontrole: pusty etap między krajami (dawał podwójną dietę), tekst w polach dat (+ walidacja dat), więcej posiłków danego rodzaju niż rozpoczętych dób etapu; `test.ps1`, `wydanie.ps1`, licencja MIT.
- **2.0** (09.10.2026) – arkusz Delegacja (druk z `DELEGACJA.pdf`), koszty przejazdów/noclegów/ryczałtów/zaliczka, godziny przyjazdu i wyjazdu z miejscowości, sekcja 1 w dwóch kolumnach, kafelki wyniku, pola wymagane i podświetlanie błędów, polskie daty, ochrona arkuszy.

## Budowanie i weryfikacja

Plik `.xlsx` jest **generowany** – nie edytuj go ręcznie, zmieniaj skrypty w `build/`. Budowa ma dwa etapy i **zawsze trzeba uruchomić oba**:

```bash
cd build
python build.py                    # openpyxl: struktura, formaty, dane statyczne, walidacje → .xlsx + formulas.json
pwsh -NoProfile -File apply.ps1    # Excel przez COM: wpisuje formuły (Formula2), przelicza, zapisuje
pwsh -NoProfile -File verify.ps1   # przelicza w Excelu, szuka błędów #..., wypisuje wyniki i kursy
pwsh -NoProfile -File test.ps1     # testy regresji (domyślnie na wydanie/…xlsx z przykładowymi danymi); kod wyjścia 1 = błąd
pwsh -NoProfile -File export_raport.ps1 -Pdf "$TEMP/r.pdf"   # eksport arkusza „Raport” do PDF (podgląd wydruku)
pwsh -NoProfile -File export_raport.ps1 -Sheet Delegacja -Pdf "$TEMP/d.pdf"   # druk delegacji (2 strony)
```

Kalkulator krajowy: `python build_krajowa.py [plik]` → `formulas_krajowa.json` + `layout_krajowa.json`, potem `apply.ps1 -File "<plik>" -Formuly formulas_krajowa.json`, testy `test_krajowa.ps1` (bez internetu). `verify.ps1` i `przenies_dane.ps1` rozpoznają plik krajowy po braku arkusza „Kursy NBP” (pola do przeniesienia: lista `POLA` w `layout_krajowa.json`).

Sam `build.py` nadpisuje `.xlsx` wersją **bez formuł**. Formuły trafiają do pliku dopiero po `apply.ps1`. Opcjonalny argument to inna ścieżka wyjściowa (`python build.py ../wydanie/Kalkulator_delegacji_zagranicznej.xlsx`); `apply.ps1`, `verify.ps1` i `export_raport.ps1` przyjmują wtedy `-File "<pełna ścieżka>"`.

**Repozytorium (GitHub):** robocze `*.xlsx` w katalogu głównym (w tym kopie „ver. X.Y”) zawierają prawdziwe dane i są w `.gitignore`. Publiczny plik do pobrania to `wydanie/Kalkulator_delegacji_zagranicznej.xlsx` – czysty build z przykładowymi danymi z `build.py`; przebuduj go przy każdej zmianie: `pwsh -NoProfile -File build/wydanie.ps1` (build.py + apply + testy + usunięcie `lastModifiedBy`, które Excel wypełnia nazwiskiem użytkownika). Skrypt buduje oba kalkulatory (krajowy: `wydanie/Kalkulator_delegacji_krajowej.xlsx` + `_pusty`) i pusty szablon `wydanie/Kalkulator_delegacji_zagranicznej_pusty.xlsx` (`build.py --pusty` – bez przykładowych danych, zostaje tylko tryb kursu; sprawdzany przez verify.ps1 pod kątem błędów `#...`). Nowe przykładowe dane w `build.py` dodawaj tak, żeby `--pusty` je pomijał. Liczby przykładu są rozpisane w README („Przykład krok po kroku”) – po zmianie przykładu albo stawek popraw tę tabelę i odśwież zrzuty w `docs/` (eksport arkuszy do PDF → PNG), jeśli zmienił się wygląd. Użytkownicy pobierają plik z GitHub Releases (link `releases/latest/download/Kalkulator_delegacji_zagranicznej.xlsx` w README), więc nowa wersja = też nowe wydanie z tagiem `vX.Y` i plikiem pod **tą samą nazwą**; zmiany dopisz do `CHANGELOG.md` (kroki w `docs/BUDOWANIE.md`). README jest dla użytkownika (pobieranie, obsługa, FAQ), sprawy techniczne idą do `docs/BUDOWANIE.md`.

**Właściciel wpisuje w pliku prawdziwe dane – przebudowa je kasuje.** Przed `build.py` skopiuj plik, a po `apply.ps1` przywróć dane:
`pwsh -NoProfile -File przenies_dane.ps1 -Z "<kopia>.xlsx"` (kopiuje pola wejściowe wg `layout.json`; działa tylko przy tym samym układzie – po zmianie układu trzeba przenieść dane mapowaniem stary→nowy adres). Ręczne zmiany wyglądu zrobione przez właściciela w pliku najpierw przenieś do `build.py`.

Arkusze są chronione bez hasła (`apply.ps1` na końcu wywołuje `Protect`; dozwolone formatowanie, szerokości i wysokości). Edytowalne są tylko komórki odblokowane w `build.py` – `inp()` ustawia `Protection(locked=False)`, a pętla przed zapisem odblokowuje całe scalenia. Nowe pole wejściowe zawsze twórz przez `inp()`, inaczej będzie zablokowane. Skrypty z `-Set` i `przenies_dane.ps1` piszą tylko w pola wejściowe, więc działają przy włączonej ochronie.

Kalkulator ma trzy warstwy formatowania warunkowego, w kolejności pierwszeństwa: czerwone pola z błędem (`blad()` w `build.py`), pomarańczowa ramka pól wymaganych (`wymagane()` – K7, C15, D15, D20 na stałe, D16:D19 po wybraniu kraju) i wyszarzanie nieużywanych etapów. Kafelki wyniku (I1:N2): „Do wypłaty – dieta” (= dieta + ryczałty z arkusza Ryczałty – wydatki bez rachunków właściciel pokrywa z własnych pieniędzy; przy ryczałtach > 0 etykieta „+ ryczałty”), „Wydatki (z zaliczki na wydatki)” (= ogółem − dieta − ryczałty; test: właściwość `Wyplata` = tekst I2) i „Ogółem do rozliczenia”; pokazują „—”, gdy kontrola E1 ≠ OK. Zaliczka na wydatki jest rozliczana poza kalkulatorem. Nowa reguła w kontroli E1 (zagnieżdżone IF w `build.py`) = nowe podświetlenie `blad()` + nowy przypadek w `test.ps1`.

Daty mają format `dd.mm.yyyy hh:mm` (w pliku kody są niezależne od języka, polski Excel pokazuje dd.mm.rrrr).

Test scenariusza bez zmiany pliku (zmiany nie są zapisywane):
```bash
pwsh -NoProfile -File export_raport.ps1 -Pdf "$TEMP/r.pdf" -Set "C15=Węgry;D15=2026-09-28 12:00;E15=0;C16=;D16=;E16=;D20=2026-10-02 16:00;K7=2026-10-08;K8=w dniu daty kursu"
```
To przypadek kontrolny: oczekiwany wynik to „4 dni 4 godz. 0 min”, 190,67 EUR i 834,92 PLN (kurs 4,3789 z tabeli 196/A/NBP/2026). Komórki wejściowe (aktualne adresy zawsze w `build/layout.json`, generowanym przez `build.py`): sekcja 1 – lewa kolumna C5:C11 (pracownik, stanowisko, cel, nr polecenia, data polecenia, miejscowość wyjazdu, środki lokomocji), prawa K5:K11 (wyjazd z / powrót do miejscowości, K7 data przedłożenia rachunku – od niej zależy kurs NBP, K8 tryb kursu, zaliczka, termin rozliczenia, liczba dowodów); etapy C15:O19 (C kraj, D wjazd, E–G posiłki, H miejscowość, I–J przyjazd/wyjazd z miejscowości – tylko do druku, K–M przejazd: środek, koszt, waluta; N = PLN; O doby w szpitalu); wiersz 20 „Powrót” (D20 powrót przez granicę, K20:M20 przejazd powrotny); sekcja 5 C46:D50 (dojazdy, noclegi, inne wydatki z walutą; wiersze ryczałtów są formułami z arkusza Ryczałty; F noclegów wg rachunków = kwota ograniczona do limitu z Ryczałty!S, G = informacja o limicie; F51 = ogółem do rozliczenia).

Do skryptów `.ps1` używaj `pwsh` (PowerShell 7). Wymagany jest zainstalowany Excel i internet (NBP). Python potrzebuje `openpyxl` (nie ma `pywin32`, dlatego COM obsługuje PowerShell).

## Architektura

- `build/wspolne.py` – wspólne dla obu kalkulatorów: style, `inp()`/`out()`/`sec()`/`hdr()`, `wymagane()`/`blad()` (z arkuszem jako 1. argumentem), legenda, kafelki, `slownie()` i `druk_delegacji(ws, F, p)` – arkusz Delegacja sparametryzowany źródłami danych Kalkulatora (słownik `p`, opis w docstringu). Zmiana druku dotyczy obu plików; po refaktorze wspólnego kodu sprawdź, że `formulas.json` kalkulatora zagranicznego się nie zmienił (o ile nie było to zamierzone) i uruchom oba testy.
- `build/build_krajowa.py` – kalkulator krajowy: sekcja 1 (C5:C11 jak w zagranicznym; K5 wyjazd, K6 powrót – od nich liczy się dieta, K7 „Do miejscowości zamieszkania?” tak/nie, K8 zaliczka, K9 termin, K10 dowody), sekcja 2 C15:J19 (miejscowość, przyjazd, wyjazd – tylko do druku, posiłki F–H, przejazd I–J; wiersz 20 „Powrót” I:J), sekcja 3 wiersz 24 (dieta należna L24, opis reguły B25), sekcja 4 C29:C33 + ogółem C34 (ryczałty – formuły z arkusza Ryczałty). Stawka, procenty i krotność limitu noclegu w arkuszu Parametry (C3:C9).
- `build/build.py` – jedyne źródło prawdy o układzie kalkulatora zagranicznego. Formuły nie są zapisywane przez openpyxl, tylko zbierane w słowniku `F` (`"Arkusz!Komórka" → formuła` w składni angielskiej, z przecinkami) i zrzucane do `formulas.json`. Robimy tak, bo openpyxl źle zapisuje funkcje tablic dynamicznych (`LET`, `TEXTAFTER`, `TEXTSPLIT`, `DROP`, `XLOOKUP` wymagałyby prefiksów `_xlfn.` i spowodowałyby niejawne przecięcie `@`). Numery wierszy wynikają ze stałych `ETAPY`, `E0` (etapy – dane), `RET` (wiersz „Powrót” pod etapami), `R0`/`RS` (wyliczenie i suma) i `V0` (dieta wg walut). `verify.ps1` i `przenies_dane.ps1` czytają numery wierszy z `layout.json`.
- `build/kraje.json` – 120 państw `[nazwa, waluta, dieta, limit_noclegu]` z załącznika do rozporządzenia MPiPS z 29.01.2013 (t.j. Dz.U. 2023 poz. 2190). Limit noclegu → ryczałt za nocleg (25%) i limit zwrotu noclegów wg rachunków.
- Arkusze:
  - **Kalkulator**: sekcja 1 to dane podróży i polecenia wyjazdu (dwie kolumny pól), sekcja 2 to do 5 etapów-krajów (kraj, wjazd, posiłki, miejscowość, godziny, przejazd) i doby w szpitalu, plus wiersz „Powrót”, sekcja 3 liczy dietę wiersz w wiersz, sekcja 4 to dieta wg walut, sekcja 5 to pozostałe koszty i ogółem do rozliczenia.
  - **Raport**: wydruk A4 (pionowo, jedna strona). Zawiera dane podróży, tabelę diet i sekcję „Koszty podróży”. Pobiera wszystko formułami z Kalkulatora: sekcji 3 i 4 oraz arkusza Kursy NBP (data i nr tabeli). Kwoty w tekście formatuje `FIXED`, nie `TEXT` (ustawienia regionalne).
  - **Delegacja**: druk „Polecenie wyjazdu służbowego” (str. 1) + „Rachunek kosztów podróży” (str. 2) odwzorowany z `DELEGACJA.pdf`; skala 84%, ręczny podział strony przed wierszem 41. Trasa w tabeli przejazdów: dom (K5) → miejscowość 1 (przyjazd I15) → … → miejscowość n (wyjazd Jn) → dom (K6); puste godziny zastępowane czasami przekroczenia granic. Kwota słownie stoi pod kwotą Ogółem (I61:I65) – układ wybrany przez właściciela; Diety = Kalkulator!M{RS}; koszty przejazdu z kolumny N etapów, pozostałe pozycje z sekcji 5 Kalkulatora (kwoty w walutach obcych przeliczane po kursie NBP z arkusza Kursy NBP, tym samym co dla diety). Sumy w druku liczone `SUM(...)`, nie `+`, bo puste pozycje to tekst "". Kwota słownie z helpera `slownie()` w `build.py` (LET + LAMBDA; nazwy w LET nie mogą wyglądać jak adres komórki, np. `w3`, `c`, `r`). Pola podpisów i zatwierdzeń zostają kropkami; wyjątek: data pod „Niniejszy rachunek przedkładam” (F70) = data przedłożenia rachunku K7 – tylko w zagranicznym (opcjonalne pole `DPRZED` w `p["pola"]`), w krajowym kropki. Arkusza **Raport** nie zmieniaj przy pracach nad Delegacją (prośba właściciela).
  - **Kursy NBP**: A to kurs do przeliczenia, B to kursy z okresu w formułach rozlewanych. W A kolumny C:E (kurs, data, nr tabeli – używane przez Kalkulator i Raport) biorą wartości z kursu ręcznego F:H, gdy F nie jest puste; I = źródło kursu. `przenies_dane.ps1` kopiuje F:H tylko z wierszy z wpisanym kursem. Surowy XML jest w ukrytej kolumnie N i ukrytym wierszu 23.
  - **Ryczałty** (oba kalkulatory): zagraniczny – ustawienia I5 (podróż samochodem → brak ryczałtów za dojazdy, § 17 ust. 4) i I6 (komunikacja miejscowa), tabela wiersz w wiersz z etapami (wiersze 10–14: noce z dat I/J etapów, I = noclegi bez rachunku, K = dojazd z/do dworca; komunikacja liczona w etapie głównym grupy jak dieta), sumy P15 (noclegi) i Q15 (dojazdy) w PLN → sekcja 5 Kalkulatora (te pozycje są tam formułami, nie polami); I7 zgoda pracodawcy na noclegi ponad limit, R–S limit noclegów z rachunkiem (waluta, PLN), S15 = limit dla sekcji 5. Krajowy – F5 (komunikacja miejscowa), F6 (zgoda na noclegi ponad limit), E10:E14 noclegi bez rachunku, G limit noclegów z rachunkiem, sumy F15 i F19 → sekcja 4; sekcja 4 arkusza (F22:F24) liczy kwotę noclegów do zwrotu – idzie do ogółem C34 i do druku zamiast kwoty wpisanej w Kalkulatorze. Pola wejściowe w `layout*.json` pod kluczem `RYCZ` (przenosi je `przenies_dane.ps1`).
  - **Kraje** (dieta i limit noclegu), **Parametry** (procenty za posiłki i ryczałtów), **Instrukcja**.

## Pułapki (sprawdzone)

- **Nie używaj `FILTERXML` do liczb z NBP.** W polskich ustawieniach regionalnych „4.3171” daje bzdurną liczbę. Parsuj tekstowo: `NUMBERVALUE(TEXTBEFORE(TEXTAFTER(xml,"<Mid>",-1),"</Mid>"),".")`.
- **Nie używaj `TEXT(data,"yyyy-mm-dd")`.** Kody formatu zależą od ustawień regionalnych (w PL to `rrrr`). Daty do URL buduj z `YEAR`/`MONTH`/`DAY` (helper `ymd()` w `build.py`).
- **NBP ogranicza liczbę zapytań**: po ~12 przeliczeniach pliku w kilka sekund (~240 zapytań `WEBSERVICE`) zwraca błędy przez krótki czas. `test.ps1` przy nieudanym pobraniu kursu z daty nie z przyszłości czeka i przelicza ponownie; w innych skryptach przy masowych przeliczeniach rób przerwy.
- Kurs „z dnia X” = zapytanie o zakres X−14…X i wybór ostatniego notowania (weekendy i święta zwracają 404). Pojedyncze zapytanie API obejmuje maksymalnie 93 dni.
- W skryptach `.ps1` nie używaj polskich cudzysłowów „ ” wewnątrz stringów w podwójnych cudzysłowach – PowerShell traktuje je jak zwykłe `"` i skrypt się nie parsuje.
- Błędy formuł przez COM szukaj w `UsedRange.Value2` (błąd = `Int32`), nie przez `.Text` komórka po komórce – to drugie trwa minuty.
- Tekst `"w dniu daty kursu"` z listy wyboru jest porównywany w formule. Po zmianie etykiety popraw też formułę.

## Reguły merytoryczne zaszyte w formułach

- Czas (§12): od przekroczenia granicy (samolot: start) do powrotu przez granicę (lądowanie). Etap kończy się wjazdem do kolejnego kraju.
- Dieta krajowa (§ 7, stawka 45 zł od 01.01.2023): od wyjazdu do powrotu; do doby: < 8 h → 0, 8–12 h (włącznie) → 50%, > 12 h → 100%; ponad dobę: pełne doby 100%, reszta ≤ 8 h → 50%, > 8 h → 100%. Posiłki: −25% / −50% / −25% **pełnej stawki** (nie diety należnej – stanowisko Gofin/MPiPS), suma z całej podróży, dieta nie spada poniżej 0. Podróż do miejscowości zamieszkania → 0 (§ 7 ust. 3). Źródło: § 7 z przepisy.gofin.pl (gofin.pl blokuje automatyczne pobieranie – 403; treść z wyników wyszukiwania).
- Dieta (§13): liczona osobno dla każdego pobytu w kraju – kolejne etapy z tym samym krajem (kilka miejscowości) to jeden pobyt; Niemcy → Austria → Niemcy = dwa pobyty w Niemczech. Pełne doby + reszta: ≤8 h → 1/3, ≤12 h → 1/2, >12 h → 1.
- Posiłki (§14): −15% / −30% / −30% diety dziennej za każdy posiłek; dieta nie spada poniżej 0. § 14 ust. 4 (należność pieniężna na wyżywienie od strony zagranicznej zmniejsza dietę, z wyrównaniem do diety należnej) – jeszcze niezaimplementowane.
- Szpital (§15): za każdą dobę w szpitalu 25% diety → potrącenie (1 − 25%) × dieta × MIN(doby w szpitalu, liczba diet pobytu); posiłki dalej potrącane, dieta ≥ 0.
- Noclegi wg rachunków: zagraniczny §16 ust. 1 i 3 (limit kraju × noce z rachunkiem, ponad limit za zgodą), krajowy §8 ust. 1–2 (20 × dieta za dobę hotelową). Tekst §§ 12–21 sprawdzony w PDF z ISAP (WDU20230002190).
- Ryczałty zagraniczne (tekst rozporządzenia sprawdzony w PDF z ISAP): §16 ust. 2 nocleg bez rachunku 25% limitu (nie za czas przejazdu, nie przy zapewnionym noclegu); §17 ust. 1 dojazd z/do dworca 1 dieta w miejscowości docelowej i każdej z noclegiem, ust. 2 w jedną stronę 50%, ust. 3 komunikacja miejscowa 10% diety za rozpoczętą dobę pobytu; ust. 4 – brak ryczałtów 1–3 przy podróży samochodem/motocyklem/motorowerem, zapewnionych dojazdach lub braku kosztów. Krajowe: §8 ust. 3–5 nocleg 150% diety (≥ 6 h między 21 a 7), §9 komunikacja 20% diety za rozpoczętą dobę (nie, gdy brak kosztów).
- Stawki są z rozporządzenia obowiązującego od 29.11.2022. W 2026 r. był projekt podwyżki. Przy zmianie przepisów aktualizuj `kraje.json`.
