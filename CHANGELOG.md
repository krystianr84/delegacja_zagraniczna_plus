# Historia zmian

Numer wersji jest widoczny w nagłówku arkusza Kalkulator i w arkuszu Instrukcja. Pliki poszczególnych wersji są w [Wydaniach (Releases)](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases).

## 3.0 (02.12.2026)

**Dodano**
- **Kilometrówka** w obu kalkulatorach (krajowy – wersja 2.0) – opcja, domyślnie wyłączona: przejazd samochodem, motocyklem lub motorowerem niebędącym własnością pracodawcy. Przy każdym odcinku trasy wybierasz pojazd (może się zmieniać) i wpisujesz km – koszt = km × stawka za 1 km. Jazdy na miejscu (np. hotel – klient) w osobnej tabeli trafiają do „Dojazdy udokumentowane”. Na druku delegacji przy środku lokomocji pojawia się liczba km i stawka, w Raporcie – łączna liczba km i kwota.
- **Stawki za 1 km w arkuszu „Parametry”** – domyślnie maksymalne z rozporządzenia MI z 25.03.2002 (0,89 / 1,15 zł samochód do / powyżej 900 cm³, 0,69 zł motocykl, 0,42 zł motorower), do zmiany w każdej chwili; wiersz „auto elektryczne” bez stawki (przepisy jej nie przewidują).
- Kontrole: km przy wyłączonej opcji, opcja włączona bez km, km bez pojazdu, pojazd bez stawki, km i koszt biletu w jednym odcinku; zagraniczny – kilometrówka przy „podróż samochodem = nie” (arkusz Ryczałty), krajowy – jazdy na miejscu przy ryczałcie na komunikację miejscową.
- 15 testów regresji kilometrówki; testy kończą się błędem, gdy Excel nie otworzy pliku.

**Zmieniono**
- **Nowy układ arkuszy** (wyniki bez zmian):
  - Kalkulator: sekcja 2 bez kolumn przejazdu (w zagranicznym „Doby w szpitalu” i „Należność na wyżywienie” stoją zaraz obok godzin), pod nią linijka z należną dietą; nowa **sekcja 3 „Przejazdy”** – jeden wiersz na odcinek trasy z trasą wpisywaną automatycznie (np. „Poznań → Monachium”), środkiem lokomocji, kosztem i walutą; pozostałe koszty to teraz sekcja 4.
  - Nowy arkusz **„Wyliczenia”**: wyliczenie diety etap po etapie i dieta według walut (dawne sekcje 3–4 zagranicznego), w krajowym wyliczenie diety z opisem reguły.
  - Kolejność arkuszy: Kalkulator, Ryczałty, Delegacja, Raport, Wyliczenia, Instrukcja i arkusze pomocnicze.
- Dane z pliku w układzie 2.9 przenosi `build/przenies_dane.ps1 -ZLayout layout_2.9.json` (krajowy 1.3: `layout_krajowa_1.3.json`).

W przygotowaniu: zwrot kosztów przejazdu samochodem, motocyklem lub motorowerem niebędącym własnością pracodawcy – liczba kilometrów × stawka za 1 km (nie wyższa niż stawka maksymalna z rozporządzenia; stawki edytowalne w arkuszu „Parametry”), z liczbą km i stawką na druku delegacji. Szczegóły (stawka z regulaminu firmy czy maksymalna, kilometry na odcinkach trasy czy łącznie, kalkulator krajowy) zostaną ustalone na podstawie przykładowego rozliczenia z firmy.

## 2.9 (02.12.2026)

**Dodano**
- **Do 8 etapów** w obu kalkulatorach (wcześniej 5): zagraniczny – 8 krajów / miejscowości w sekcji 2, krajowy (wersja 1.3) – 8 miejscowości. Tabela przejazdów na druku Delegacji ma tyle wierszy, ile trzeba (dom → 8 miejscowości → dom), i nadal mieści się na 2. stronie.
- **Tabele noclegów wg rachunków i innych wydatków** (sekcja 5 zagranicznego, sekcja 4 krajowego): po 8 wierszy z opisem (np. „Hotel – Monachium”, „Parking”), kwotą i – w zagranicznym – walutą przeliczaną po kursie NBP. Sumy trafiają do podsumowania (limit noclegów liczony od sumy rachunków), do kwoty ogółem i na druk Delegacji.
- **Zmiana czasu letni/zimowy** w obu kalkulatorach: czas podróży i pobytu w kraju liczony z uwzględnieniem przestawienia zegarów (ostatnia niedziela marca 2:00 → 3:00, ostatnia niedziela października 3:00 → 2:00). Przykład: 25.10.2026 0:00–12:00 = 13 h (wcześniej 12 h), 29.03.2026 0:00–12:00 = 11 h. Daty i godziny wpisuje się czasem polskim.
- **Należność na wyżywienie od strony zagranicznej** (kalkulator zagraniczny, § 14 ust. 4): nowa kolumna „Należność na wyżywienie” w sekcji 2 (kwota w walucie diety kraju). Pomniejsza dietę za pobyt w danym kraju; gdy jest równa diecie lub wyższa, dieta nie przysługuje. Widać ją w kolumnie „Potrącenie (posiłki, szpital, należność)” sekcji 3 i „Potrącenia” w Raporcie.
- 13 testów regresji (8 etapów, kilka rachunków w tabelach, zmiana czasu jesienią i wiosną w obu kalkulatorach, należność niższa i wyższa od diety).

**Zmieniono**
- Układ arkusza Kalkulator: wiersz „Powrót” i kolejne sekcje przesunęły się w dół (etapy w wierszach 15–22, powrót w 23). Pozycja „Dojazdy udokumentowane” jest wpisywana w podsumowaniu sekcji 5 / 4. Dane z pliku w poprzednim układzie (5 etapów) przenosi `build/przenies_dane.ps1 -ZLayout layout_2.8.json` (krajowy: `layout_krajowa_1.2.json`).

## 2.8 (02.12.2026)

**Dodano**
- **Pobyt w szpitalu** (kalkulator zagraniczny, § 15): nowa kolumna „Doby w szpitalu” w sekcji 2 – za każdą dobę pobytu w szpitalu lub innym zakładzie leczniczym przysługuje 25% diety (procent w arkuszu „Parametry”). Potrącenie widać w sekcji 3 i w Raporcie w kolumnie „Potrącenie (posiłki, szpital)”. Kontrola „więcej dób w szpitalu niż dni pobytu w kraju”.
- **Limit noclegów wg rachunków** w obu kalkulatorach:
  - zagraniczny (§ 16 ust. 1 i 3): zwrot najwyżej do limitu = noce z rachunkiem (noce w miejscowości − noclegi bez rachunku) × limit noclegu kraju, przeliczony po kursie NBP (arkusz „Ryczałty”, kolumny R–S);
  - krajowy (wersja 1.2; § 8 ust. 1–2): limit 20 × dieta (900 zł) za każdą noc z rachunkiem (arkusz „Ryczałty”, kolumna G i sekcja 4);
  - gdy rachunki są wyższe, do ogółem i druku Delegacji trafia limit, a obok kwoty pojawia się informacja; nowe ustawienie „Zgoda pracodawcy na zwrot noclegów wg rachunków ponad limit?” (zagraniczny – Ryczałty I7, krajowy – F6) przywraca pełną kwotę;
  - kontrola „noclegi wg rachunków, a brak nocy z rachunkiem”.
- 10 testów regresji (szpital, limit noclegów, zgoda pracodawcy).

**Zmieniono**
- Arkusz „Ryczałty” kalkulatora krajowego mieści się na szerokość strony przy wydruku.

## 2.7 (01.12.2026)

**Poprawiono**
- Kilka miejscowości (noclegów) w jednym kraju wpisanych jako kolejne etapy z tym samym krajem było liczonych jak osobne pobyty – każda niepełna doba zaokrąglana osobno, więc dieta wychodziła za wysoka. Teraz kolejne etapy z tym samym krajem łączą się w jeden pobyt: dieta liczona od pierwszego wjazdu do wyjazdu z kraju, posiłki sumowane (także w kontroli „więcej posiłków niż dni”). Raport pokazuje taki kraj w jednym wierszu.

**Dodano**
- **Automatyczne ryczałty** – nowy arkusz „Ryczałty” w obu kalkulatorach; wynik trafia do pozycji „Ryczałty za dojazdy” i „Noclegi – ryczałt” (sekcja 5 / 4 Kalkulatora i druk Delegacji):
  - zagraniczny (§ 16 ust. 2, § 17): nocleg bez rachunku 25% limitu noclegu kraju, dojazd z i do dworca / lotniska 1 dieta (w jedną stronę 50%) w każdej miejscowości z noclegiem, komunikacja miejscowa 10% diety za rozpoczętą dobę pobytu w kraju; przy podróży samochodem ryczałty za dojazdy nie przysługują (ustawienie domyślne „tak”); kwoty w walucie kraju przeliczane po kursie NBP;
  - krajowy (wersja 1.1; § 8 ust. 3, § 9): nocleg bez rachunku 150% diety, komunikacja miejscowa 20% diety za rozpoczętą dobę podróży (domyślnie wyłączona);
  - liczba nocy w miejscowości z dat przyjazdu i wyjazdu; kontrola „więcej noclegów bez rachunku niż nocy”.
- Limit noclegu w arkuszu „Kraje”, procenty ryczałtów w arkuszu „Parametry”.
- 10 testów regresji (dwie i trzy miejscowości w Niemczech, posiłki w grupie etapów, ryczałty w obu kalkulatorach).
- Druk Delegacji (kalkulator zagraniczny): pod „Niniejszy rachunek przedkładam” wpisuje się data przedłożenia rachunku z Kalkulatora (K7).

**Zmieniono**
- Pole „Data kursu NBP” (K7) nazywa się „Data przedłożenia rachunku”, a opcja trybu kursu „dzień przed datą kursu” – „ostatni dzień roboczy przed datą przedłożenia”. Sposób wyboru kursu bez zmian; komunikaty kontroli danych i Instrukcja odnoszą się do daty przedłożenia rachunku.
- Kafelek „Do wypłaty” obejmuje dietę i ryczałty (wydatki bez rachunków pokryte z własnych pieniędzy; etykieta „+ ryczałty”), a „Wydatki (z zaliczki na wydatki)” – tylko wydatki wg rachunków (poprawka wydania 2.7 z 01.12.2026).
- Pozycje „Ryczałty za dojazdy” i „Noclegi – ryczałt” w Kalkulatorze są liczone (nie wpisuje się ich ręcznie). `przenies_dane.ps1` przenosi też pola arkusza „Ryczałty” i pomija pola, które w nowej wersji są liczone.

## 2.6 (29.11.2026)

**Dodano**
- **Kalkulator delegacji krajowej** – osobny plik `Kalkulator_delegacji_krajowej.xlsx` (wersja 1.0, z przykładem i pusty szablon): dieta 45 zł wg § 7 rozporządzenia (progi 8 h / 12 h dla podróży do doby, 8 h dla niepełnej doby), potrącenia za posiłki 25% / 50% / 25% od stawki diety, brak diety przy podróży do miejscowości zamieszkania; do 5 miejscowości docelowych z godzinami, posiłkami i przejazdami; pozostałe koszty kwotami z podpowiedziami limitów; kontrola danych z podświetlaniem błędów, kafelki wyniku, Raport i ten sam druk Delegacji. Nie wymaga internetu.
- 21 testów regresji kalkulatora krajowego (`test_krajowa.ps1`); `wydanie.ps1` buduje i testuje oba kalkulatory.

**Zmieniono**
- Style, helpery, kwota słownie i druk delegacji przeniesione do wspólnego modułu `build/wspolne.py` – kalkulator zagraniczny generuje się identycznie jak wcześniej.

## 2.5 (09.10.2026)

**Zmieniono**
- Kwota słownie na druku Delegacji ma poprawną odmianę: „jeden złoty”, „dwa / trzy / cztery złote” (także 22, 103 itd.), „pięć / dwanaście / dwadzieścia jeden złotych”.
- Przy kwocie ogółem równej zero (np. pusty szablon) pole „Słownie złotych” zostaje puste zamiast „zero złotych i 00/100”.

**Dodano**
- Sześć testów regresji kwoty słownie (złote, złotych, 12–14, 22, jeden złoty, puste pole). Testy ponawiają pobranie kursów, gdy NBP chwilowo odrzuca zapytania.

## 2.4 (09.10.2026)

**Dodano**
- **Kurs ręczny** w arkuszu Kursy NBP (kolumny F–H: kurs, data notowania, nr tabeli) – na wypadek, gdy kursy nie pobierają się automatycznie (np. sieć firmowa blokuje api.nbp.pl). Wpisany kurs zastępuje kurs z NBP w diecie, kosztach, Raporcie i Delegacji; kolumna „Źródło kursu” pokazuje, skąd jest kurs.
- Kontrolę „Kurs ręczny: uzupełnij datę notowania i nr tabeli” (czerwone podświetlenie brakującego pola). Komunikat „Brak kursu NBP” podpowiada kurs ręczny.
- **Pusty szablon** `Kalkulator_delegacji_zagranicznej_pusty.xlsx` w wydaniu – te same arkusze bez przykładowych danych (`build.py --pusty`; `wydanie.ps1` buduje oba pliki).
- Dwa testy regresji (kurs ręczny zamiast NBP, kurs ręczny bez nr tabeli); `-Set` w skryptach przyjmuje adresy z nazwą arkusza (`Kursy NBP!F8=4.4`). `przenies_dane.ps1` przenosi też kurs ręczny.

**Zmieniono**
- Kolumny z nr tabeli w arkuszu Kursy NBP są szersze (numer mieści się w całości).

## 2.3 (09.10.2026)

**Zmieniono**
- Przykłady dat w komunikatach i podpowiedziach (kontrola danych, walidacja pól z datą, Instrukcja) są w formacie wyświetlanym w polach: `14.09.2026 10:30` zamiast `2026-09-14 10:30`.

## 2.2 (09.10.2026)

**Zmieniono**
- Na druku Delegacji (str. 2) kwota słownie pod „Ogółem” ma słowa „złotych i” przed groszami, np. „dwa tysiące pięćset siedemdziesiąt złotych i 96/100”.

## 2.1 (09.10.2026)

**Naprawiono**
- Pusty etap między dwoma krajami (np. kraj w etapach 1 i 3, etap 2 pusty) dawał podwójną dietę za ten sam okres. Teraz kontrola zgłasza błąd „Nie zostawiaj pustego etapu między krajami”.

**Dodano**
- Kontrolę tekstu w polach dat (np. data wpisana z błędem, której Excel nie rozpoznał): komunikat „Niepoprawna data” i czerwone podświetlenie pola. Dotyczy dat wjazdu i powrotu, godzin przyjazdu i wyjazdu, wyjazdu i powrotu do miejscowości, daty kursu i daty polecenia.
- Walidację danych w polach z datą: Excel odrzuca wpis, który nie jest datą.
- Kontrolę posiłków: liczba śniadań, obiadów lub kolacji w etapie nie może przekraczać liczby rozpoczętych dób pobytu w danym kraju.
- Testy regresji `build/test.ps1` (8 przypadków, w tym przypadek kontrolny) i skrypt `build/wydanie.ps1`, który buduje publiczny plik w `wydanie/` i czyści z niego metadane.
- Licencję MIT oraz informację o Widoku chronionym i o licencji w arkuszu Instrukcja.

## 2.0 (09.10.2026)

**Dodano**
- Arkusz **Delegacja**: druk „Polecenie wyjazdu służbowego” (str. 1) i „Rachunek kosztów podróży” (str. 2) odwzorowany ze standardowego druku delegacji. Trasa w tabeli przejazdów prowadzi z miejscowości wyjazdu przez kolejne miejscowości z powrotem do domu. Gdy godzin przyjazdu i wyjazdu nie wpisano, druk podstawia czasy przekroczenia granic. Kwota ogółem jest też zapisana słownie.
- W sekcji 1 Kalkulatora pola polecenia wyjazdu: stanowisko, nr i data polecenia, miejscowość wyjazdu, środki lokomocji, wyjazd z miejscowości i powrót do niej, zaliczka, termin rozliczenia, liczba dowodów. Sekcja jest ułożona w dwóch kolumnach.
- W etapach: miejscowość, godziny przyjazdu do niej i wyjazdu z niej (tylko do druku) oraz przejazd do kraju (środek lokomocji, koszt, waluta). W wierszu „Powrót” jest przejazd powrotny.
- **Sekcję 5** – ryczałty, dojazdy, noclegi i inne wydatki z walutą. Kwoty w walutach obcych przelicza się po tym samym kursie NBP co dietę. Pod sekcją jest kwota ogółem do rozliczenia.
- Kafelki wyniku: „Do wypłaty – dieta”, „Wydatki (z zaliczki na wydatki)” i „Ogółem do rozliczenia”. Przy błędnych danych pokazują „—”.
- Pomarańczową ramkę pól wymaganych, czerwone podświetlenie pól z błędem, wyszarzanie nieużywanych etapów i legendę kolorów.
- Walidację kwot (liczby dziesiętne) i list wyboru walut.
- Ochronę arkuszy bez hasła: edytowalne są tylko żółte pola.
- Skrypt `build/przenies_dane.ps1`, który przenosi wpisane dane do przebudowanego pliku.

**Zmieniono**
- Daty mają format `dd.mm.rrrr gg:mm` (wcześniej `rrrr-mm-dd gg:mm`).
- W Raporcie kolumna „Czas (godz.)” nazywa się teraz „Czas pobytu”. Poza tym Raport się nie zmienił.

## 1.0

Pierwsza wersja: arkusze Kalkulator, Raport, Instrukcja, Kursy NBP, Kraje i Parametry.
- Do 5 etapów (krajów) plus wiersz „Powrót”. Dla każdego etapu podaje się chwilę wjazdu i liczbę zapewnionych posiłków.
- Dieta liczona osobno dla każdego etapu wg §12–14, w podziale na waluty, z przeliczeniem na PLN.
- Kursy NBP pobierane przez `WEBSERVICE` z dnia przed datą kursu albo z dnia daty kursu.
- Kontrola danych: brak kraju, brak daty wjazdu, kolejność etapów, data powrotu, brak daty kursu, brak kursu NBP.
- Raport na jednej stronie A4.

> Szczegóły wersji 1.0 i 2.1 pochodzą z porównania zamrożonych kopii plików. Kopii wersji 2.0 nie zachowano, dlatego podział zmian między 2.0 a 2.1 opiera się na notatkach z prac.
