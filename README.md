# Kalkulator diety zagranicznej (Excel)

[![Wersja](https://img.shields.io/github/v/release/krystianr84/delegacja_zagraniczna_plus?label=wersja)](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest)
[![Licencja: MIT](https://img.shields.io/badge/licencja-MIT-blue.svg)](LICENSE)

Kalkulator diety z tytułu zagranicznej podróży służbowej. Działa w Excelu i automatycznie wypełnia druk delegacji („Polecenie wyjazdu służbowego” + „Rachunek kosztów podróży”). Powstał dla serwisantów wyjeżdżających za granicę.

- **Bez makr.** Wszystko liczą formuły, plik `.xlsx` można otworzyć bez włączania VBA.
- **Kursy NBP pobierane automatycznie** z `api.nbp.pl`: średni kurs z tabeli A z ostatniego dnia roboczego przed datą przedłożenia rachunku albo z tego dnia. Przy dniu wolnym brany jest ostatni wcześniejszy kurs.
- **Waluta i stawka diety wynikają z kraju.** Dane obejmują 120 państw z załącznika do rozporządzenia.
- **Do 8 etapów (krajów lub miejscowości) w jednej podróży**, dla każdego kraju dieta liczona osobno, z potrąceniami za zapewnione posiłki.
- **Druk delegacji i raport** gotowe do wydruku na A4.
- **Osobny kalkulator delegacji krajowej** – dieta 45 zł wg § 7 rozporządzenia, ten sam druk delegacji, bez internetu (zobacz [Delegacja krajowa](#delegacja-krajowa)).

## ⬇️ Pobierz

| Plik | Dla kogo |
|---|---|
| **[Kalkulator z przykładem](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest/download/Kalkulator_delegacji_zagranicznej.xlsx)** | Na początek – fikcyjne dane („Jan Kowalski”, Niemcy + Austria) pokazują, jak działa kalkulator. Nadpisz je własnymi. Liczby z tego przykładu są rozpisane w sekcji [Przykład krok po kroku](#przykład-krok-po-kroku). |
| **[Pusty szablon](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest/download/Kalkulator_delegacji_zagranicznej_pusty.xlsx)** | Do codziennej pracy – te same arkusze i formuły, bez przykładowych danych. |

**Delegacja krajowa** (osobny plik, opis w sekcji [Delegacja krajowa](#delegacja-krajowa)):

| Plik | Dla kogo |
|---|---|
| **[Kalkulator krajowy z przykładem](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest/download/Kalkulator_delegacji_krajowej.xlsx)** | Fikcyjne dane („Jan Kowalski”, Poznań → Gdańsk) – pokazują, jak działa kalkulator. |
| **[Pusty szablon krajowy](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest/download/Kalkulator_delegacji_krajowej_pusty.xlsx)** | Do codziennej pracy – bez przykładowych danych. |

Najnowsza wersja, bez instalacji. Starsze wersje i opis zmian: [Wydania](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases) i [historia zmian](CHANGELOG.md).

## Zrzuty ekranu

**Kalkulator** – dane wpisuje się w żółte pola, resztę liczą formuły:

![Arkusz Kalkulator](docs/kalkulator.png)

| Raport | Delegacja – str. 1 | Delegacja – str. 2 |
|---|---|---|
| ![Raport](docs/raport.png) | ![Polecenie wyjazdu](docs/delegacja.png) | ![Rachunek kosztów](docs/delegacja-2.png) |

## Wymagania

- **Excel z Microsoft 365 lub Excel 2024 na Windows.** Na Macu, w Excelu w przeglądarce, w LibreOffice i w Arkuszach Google kursy się nie pobiorą (szczegóły w sekcji [Problemy i rozwiązania](#problemy-i-rozwiązania)).
- **Dostęp do internetu** (api.nbp.pl) przy otwieraniu i przeliczaniu pliku.

## Jak używać

1. Otwórz plik. Plik pobrany z internetu otwiera się w **Widoku chronionym**. Kliknij **Włącz edytowanie**, a jeśli Excel zapyta, także **Włącz zawartość**. Bez tego kursy NBP się nie pobiorą.
2. W arkuszu **Kalkulator** wypełnij żółte pola (pomarańczowa ramka = pole wymagane):
   - **sekcja 1** – pracownik, cel, nr i data polecenia, wyjazd i powrót do miejscowości, data przedłożenia rachunku (od niej zależy kurs NBP);
   - **sekcja 2** – kolejne kraje z chwilą przekroczenia granicy (samolot: start z ostatniego lotniska w kraju), liczbą zapewnionych posiłków, miejscowością i godzinami (do druku) oraz ewentualnymi dobami w szpitalu. W wierszu **Powrót** wpisz przekroczenie granicy PL w drodze powrotnej (samolot: lądowanie). Pod tabelą widać należną dietę – wyliczenie etap po etapie jest w arkuszu **Wyliczenia**;
   - **sekcja 3** – przejazdy: jeden wiersz na odcinek trasy (trasa wpisuje się sama, np. „Poznań → Monachium”, ostatni wiersz = powrót) ze środkiem lokomocji i kosztem biletu w dowolnej walucie. Opcjonalnie **kilometrówka** (zobacz [niżej](#kilometrówka));
   - **sekcja 4** – tabele noclegów wg rachunków i innych wydatków: każdy rachunek w osobnym wierszu (opis, kwota, waluta – kwoty w walutach obcych przeliczają się po kursie NBP); sumy trafiają do podsumowania i na druk delegacji. Noclegi wg rachunków są zwracane najwyżej do limitu noclegu kraju – chyba że w arkuszu **Ryczałty** zaznaczysz zgodę pracodawcy na wyższy koszt;
   - arkusz **Ryczałty** – czy podróż była samochodem, noclegi bez rachunku i dojazdy z/do dworca lub lotniska w każdej miejscowości. Ryczałty liczą się same i trafiają do sekcji 4.
3. **Kontrola danych** u góry arkusza pokazuje `OK` albo opis błędu, a pole z błędem podświetla się na czerwono. Kafelki pokazują kwotę do wypłaty (dieta i ryczałty – wydatki bez rachunków), wydatki wg rachunków (z zaliczki na wydatki) i kwotę ogółem do rozliczenia.
4. Drukuj arkusz **Raport** (1 strona) albo **Delegacja** (2 strony): `Ctrl+P` albo *Plik → Eksportuj → PDF*.

Więcej wskazówek jest w arkuszu **Instrukcja** w pliku.

## Problemy i rozwiązania

**Kontrola pokazuje „Brak kursu NBP” albo kursy są puste**
1. Sprawdź, czy kliknięto **Włącz edytowanie** (żółty pasek Widoku chronionego) i **Włącz zawartość**, jeśli Excel o to pytał.
2. Naciśnij `Ctrl+Alt+F9` – wymusza ponowne przeliczenie i pobranie kursów. Jeśli przeliczałeś/aś plik wiele razy pod rząd, NBP mógł na chwilę zablokować zapytania – odczekaj minutę i spróbuj ponownie.
3. Sprawdź **datę przedłożenia rachunku** (K7). Kurs z przyszłej daty jeszcze nie istnieje – NBP publikuje kursy w dni robocze, około południa.
4. Otwórz w przeglądarce <https://api.nbp.pl/api/exchangerates/tables/a/>. Jeśli strona się nie otwiera, a internet działa, sieć firmowa (proxy, zapora) blokuje NBP. Poproś dział IT o dostęp do `api.nbp.pl` albo **wpisz kurs ręcznie** (niżej).

**Kurs ręczny – gdy kursy nie pobierają się wcale**
W arkuszu **Kursy NBP**, w tabeli A, przy właściwej walucie wpisz w żółte pola: **kurs ręczny**, **datę notowania** i **nr tabeli** (np. `4,3789`, `08.10.2026`, `196/A/NBP/2026`). Kurs średni z tabeli A znajdziesz na [nbp.pl – tabela A](https://nbp.pl/statystyka-i-sprawozdawczosc/kursy/tabela-a/) (można wybrać datę notowania). Wpisany kurs zastępuje kurs z NBP w diecie, kosztach, Raporcie i Delegacji, a kolumna „Źródło kursu” pokazuje „wpisany ręcznie”. Datę i nr tabeli trzeba podać, bo Raport je drukuje. Żeby wrócić do kursu pobieranego automatycznie, usuń wpisany kurs ręczny.

**W komórkach widać `#NAZWA?`**
Excel jest za stary. Plik używa nowych funkcji (`LAMBDA`, `TEXTAFTER`, `TEXTSPLIT` i innych), których nie ma w Excelu 2021 i starszych. Potrzebny jest Excel z Microsoft 365 albo Excel 2024 na Windows.

**Używam Maca, Excela w przeglądarce, LibreOffice albo Arkuszy Google**
Te programy nie obsługują funkcji `WEBSERVICE`, więc kursy NBP się nie pobiorą. Kalkulator i tak wymaga Excela z Microsoft 365 albo Excela 2024 na Windows (inne funkcje też nie są tam dostępne).

**Nie mogę nic wpisać w komórkę**
Arkusze są chronione, żeby przypadkiem nie skasować formuły. Wpisywać można tylko w żółte pola. Ochrona jest **bez hasła** – w razie potrzeby wyłączysz ją przez *Recenzja → Nie chroń arkusza*.

**Excel nie przyjmuje daty**
Wpisz datę i godzinę w formacie `14.09.2026 10:30`. Tekst, którego Excel nie rozpoznał jako daty, kontrola oznacza jako „Niepoprawna data” i podświetla pole na czerwono.

**Kafelki wyniku pokazują „—”**
Kontrola danych nie jest `OK`. Przeczytaj komunikat u góry arkusza i popraw pole podświetlone na czerwono. Najczęstsze przyczyny: brak daty wjazdu albo powrotu, pusty etap między krajami, etapy nie po kolei, więcej posiłków niż dni pobytu w kraju.

**Jak wpisać podróż samolotem?**
Jako wjazd do kraju wpisz godzinę **startu** samolotu z ostatniego lotniska w Polsce, a jako powrót – godzinę **lądowania** na pierwszym lotnisku w Polsce (§12 rozporządzenia).

**Byłem w kilku krajach**
Każdy kraj to osobny etap (wiersz w sekcji 2), wpisany w kolejności podróży. Etap trwa od wjazdu do danego kraju do wjazdu do następnego, a ostatni – do powrotu przez granicę PL. Nie zostawiaj pustych wierszy między krajami.

**Nocowałem w kilku miejscowościach w jednym kraju**
Każdą miejscowość możesz wpisać jako osobny etap z **tym samym krajem** (np. Niemcy – Monachium, Niemcy – Kolonia, Niemcy – Berlin). W kolumnie „Wjazd” kolejnego etapu wpisz chwilę wyjazdu do tej miejscowości. Kolejne etapy z tym samym krajem łączą się w jeden pobyt: dieta jest liczona raz, od pierwszego wjazdu do wyjazdu z kraju, a posiłki są sumowane. Etapy-kontynuacje mają w wyliczeniu dopisek „↑ w etapie 1”, a Raport pokazuje kraj w jednym wierszu. Jeśli pomiędzy pobytami był inny kraj (np. Niemcy → Austria → Niemcy), to są osobne pobyty.

**Co wpisać w posiłkach?**
Liczbę śniadań, obiadów i kolacji **zapewnionych** w danym kraju (np. śniadania w cenie hotelu, obiady u klienta). Każdy posiłek pomniejsza dietę o 15% (śniadanie) albo 30% (obiad, kolacja) stawki dziennej.

**Jak usunąć przykładowe dane?**
Najprościej pobierz [pusty szablon](https://github.com/krystianr84/delegacja_zagraniczna_plus/releases/latest/download/Kalkulator_delegacji_zagranicznej_pusty.xlsx). W pliku z przykładem kliknij żółte pole i naciśnij `Delete` (kilka pól naraz zaznaczysz z `Ctrl`). Jeśli zaznaczenie obejmie też zablokowaną komórkę, Excel odmówi – wtedy zaznacz same żółte pola. Formuł nie skasujesz, bo są chronione.

**Jak liczą się ryczałty?**
W arkuszu **Ryczałty** (§ 16–17 rozporządzenia):
- **nocleg bez rachunku** – 25% limitu noclegu danego kraju za każdy nocleg (nie za nocleg w pociągu/samolocie ani gdy nocleg był zapewniony);
- **dojazd z i do dworca / lotniska** – jedna dieta danego kraju w każdej miejscowości, w której był nocleg; tylko w jedną stronę – 50% diety;
- **komunikacja miejscowa** – 10% diety za każdą rozpoczętą dobę pobytu w kraju.

Ryczałty za dojazdy nie przysługują przy podróży samochodem, motocyklem lub motorowerem (ustawienie „tak” jest domyślne), przy zapewnionych bezpłatnych dojazdach albo gdy pracownik nie ponosi kosztów. Kwoty w walucie przeliczają się po tym samym kursie NBP co dieta.

**Rachunek za hotel jest wyższy niż limit – co się dzieje?**
Do zwrotu trafia limit: liczba nocy z rachunkiem × limit noclegu kraju (arkusz **Kraje**), przeliczony po kursie NBP (§ 16 ust. 1). Obok kwoty w sekcji 4 pojawia się informacja. Jeśli pracodawca zgodził się na wyższy koszt (§ 16 ust. 3), w arkuszu **Ryczałty** ustaw „Zgoda pracodawcy na zwrot noclegów wg rachunków ponad limit?” na „tak” – wtedy zwracana jest cała kwota z rachunków.

**Klient zapłacił mi za wyżywienie (dostałem pieniądze na jedzenie)**
W sekcji 2 wpisz otrzymaną kwotę w kolumnie **Należność na wyżywienie** przy danym kraju, w walucie diety tego kraju. Dieta za pobyt w kraju jest o tę kwotę mniejsza, a gdy kwota jest równa diecie lub wyższa – dieta nie przysługuje (§ 14 ust. 4).

**Podróż obejmowała zmianę czasu (koniec marca / października)**
Wpisuj daty i godziny czasem polskim – kalkulator sam uwzględnia przestawienie zegarów. Np. wyjazd 25.10.2026 o 0:00 i powrót o 12:00 to 13 h podróży, a 29.03.2026 od 0:00 do 12:00 – 11 h. Dotyczy obu kalkulatorów.

**Pracownik trafił do szpitala za granicą**
W sekcji 2 wpisz liczbę dób w szpitalu w kolumnie **Doby w szpitalu** przy danym kraju. Za każdą taką dobę przysługuje 25% diety (§ 15). Za te doby nie wpisuj zapewnionych posiłków. Koszty leczenia (§ 19) wpisz w „Inne wydatki wg załączników”.

**Gdzie są szczegóły wyliczenia diety?**
W arkuszu **Wyliczenia** – czas, liczba diet, potrącenia i dieta w walucie i w PLN dla każdego etapu oraz dieta według walut (w krajowym: wyliczenie i zastosowana reguła). Arkusz liczy się sam, nic w nim nie wpisujesz.

## Kilometrówka

Opcja w obu kalkulatorach – większość wyjazdów jej nie potrzebuje, więc jest **domyślnie wyłączona** i wtedy nic nie zmienia. Dotyczy przejazdu samochodem, motocyklem lub motorowerem **niebędącym własnością pracodawcy**.

1. W sekcji 3 Kalkulatora ustaw **Kilometrówka** na „tak”.
2. Przy odcinku trasy przejechanym takim pojazdem wybierz **pojazd** i wpisz **km** – koszt = km × stawka za 1 km liczy się sam. Pojazd może być inny na każdym odcinku; odcinki bez km (np. samolot) mają koszt biletu jak dotąd.
3. Jazdy na miejscu (np. hotel – klient) wpisz w tabeli **Jazdy na miejscu** (opis, pojazd, km) – trafiają do pozycji „Dojazdy udokumentowane”.
4. Na druku delegacji przy środku lokomocji pojawia się liczba km i stawka (np. „samochód prywatny 920 km × 1,15 zł”), a w Raporcie – łączna liczba km i kwota.

Stawki za 1 km są w arkuszu **Parametry** – domyślnie maksymalne z rozporządzenia Ministra Infrastruktury z 25.03.2002 (Dz.U. 2023 poz. 5) i możesz je zmienić w każdej chwili (np. niższe z regulaminu firmy):

| Pojazd | Stawka za 1 km |
|---|---|
| samochód osobowy, silnik do 900 cm³ | 0,89 zł |
| samochód osobowy, silnik powyżej 900 cm³ | 1,15 zł |
| motocykl | 0,69 zł |
| motorower | 0,42 zł |
| samochód elektryczny | brak stawki w przepisach – pole puste do uzupełnienia |

Kontrola danych zgłasza: km przy wyłączonej opcji, opcję włączoną bez km, km bez pojazdu, pojazd bez stawki, km i koszt biletu w jednym odcinku. W kalkulatorze zagranicznym przy kilometrówce ustaw w arkuszu **Ryczałty** „podróż samochodem” = „tak” (ryczałty za dojazdy wtedy nie przysługują, § 17 ust. 4), a w krajowym jazdy na miejscu wykluczają ryczałt na komunikację miejscową.

## Zasady obliczeń

Rozporządzenie MPiPS z 29.01.2013 w sprawie należności przysługujących pracownikowi z tytułu podróży służbowej (t.j. Dz.U. 2023 poz. 2190), stawki obowiązujące od 29.11.2022:

| Przepis | Reguła |
|---|---|
| §12 – czas | Od przekroczenia granicy w drodze za granicę do przekroczenia jej w drodze powrotnej (samolot: start – lądowanie). Etap kończy się wjazdem do kolejnego kraju. |
| §13 – dieta | Za każdą pełną dobę 100%; niepełna doba: do 8 h – 1/3, ponad 8 do 12 h – 1/2, ponad 12 h – 100%. Liczona osobno dla każdego kraju. |
| §14 – posiłki | Śniadanie −15%, obiad −30%, kolacja −30% diety dziennej. Dieta nie spada poniżej zera. |
| §14 ust. 4 – należność na wyżywienie | Pieniądze na wyżywienie od strony zagranicznej pomniejszają dietę; gdy są równe diecie lub wyższe – dieta nie przysługuje. |
| §15 – szpital | Za każdą dobę pobytu w szpitalu lub innym zakładzie leczniczym 25% diety. |
| §16 – noclegi | Wg rachunku w granicach limitu noclegu kraju (ponad limit – za zgodą pracodawcy); bez rachunku – ryczałt 25% limitu. |
| kilometrówka (opcja) | Pojazd niebędący własnością pracodawcy: km × stawka za 1 km, nie wyższa niż maksymalna z rozporządzenia MI z 25.03.2002 (stawki w arkuszu „Parametry”). |
| §20 – kurs | Średni kurs NBP (tabela A) z ostatniego dnia roboczego przed datą przedłożenia rachunku albo z dnia tej daty (do wyboru). Przy dniu wolnym – ostatni wcześniejszy kurs. |

### Przykład krok po kroku

Dane z pliku z przykładem: wyjazd samochodem do Monachium i Linzu, 2 śniadania w hotelu w każdym kraju, data przedłożenia rachunku 10.09.2026, kurs z ostatniego dnia roboczego przed nią.

| | Niemcy | Austria |
|---|---|---|
| Wjazd do kraju | 14.09.2026 10:30 | 16.09.2026 14:00 |
| Koniec etapu | 16.09.2026 14:00 (wjazd do Austrii) | 18.09.2026 16:45 (powrót przez granicę PL) |
| Czas pobytu | 51 h 30 min = 2 doby + 3 h 30 min | 50 h 45 min = 2 doby + 2 h 45 min |
| Liczba diet (§13) | 2 + ⅓ (reszta do 8 h) | 2 + ⅓ (reszta do 8 h) |
| Dieta za dobę | 49 EUR | 57 EUR |
| Wysokość diet | 49 × 2⅓ = 114,33 EUR | 57 × 2⅓ = 133,00 EUR |
| Potrącenie za posiłki (§14) | 2 śniadania × 15% × 49 = 14,70 EUR | 2 śniadania × 15% × 57 = 17,10 EUR |
| **Należna dieta** | **99,63 EUR** | **115,90 EUR** |
| Kurs NBP | 4,3171 (tab. 175/A/NBP/2026 z 09.09.2026) | 4,3171 |
| **Dieta w PLN** | 99,63 × 4,3171 = **430,11 PLN** | 115,90 × 4,3171 = **500,35 PLN** |

Dieta razem: 215,53 EUR = **930,46 PLN**. Do tego noclegi (dwa rachunki w tabeli sekcji 4: 220 + 160 EUR) 380 EUR × 4,3171 = 1 640,50 PLN, więc ogółem do rozliczenia **2 570,96 PLN**. Kwoty w PLN są liczone i zaokrąglane osobno dla każdego kraju.

**Przypadek kontrolny**: Węgry, 28.09.2026 12:00 → 02.10.2026 16:00, bez posiłków, kurs z 08.10.2026 → **4 dni 4 godz. 0 min, 190,67 EUR, 834,92 PLN** (kurs 4,3789, tabela 196/A/NBP/2026).

**Aktualność stawek:** stawki diet są w arkuszu **Kraje**. Po zmianie przepisów można je tam poprawić (po wyłączeniu ochrony arkusza) albo pobrać nową wersję kalkulatora. W 2026 r. był projekt podwyżki stawek – sprawdź, czy weszła w życie.

## Delegacja krajowa

Plik `Kalkulator_delegacji_krajowej.xlsx` liczy dietę za podróż służbową na terenie Polski i wypełnia ten sam druk delegacji. Nie pobiera kursów, więc **nie potrzebuje internetu**. Wymaga Excela z Microsoft 365 albo Excela 2024 na Windows.

![Kalkulator diety krajowej](docs/kalkulator-krajowy.png)

1. **Sekcja 1** – dane polecenia wyjazdu oraz **wyjazd i powrót** (data i godzina). Od wyjazdu do powrotu liczy się dieta. Pole „Do miejscowości zamieszkania?” ustaw na „tak”, jeśli delegacja jest do miejscowości, w której pracownik mieszka – wtedy dieta nie przysługuje.
2. **Sekcja 2** – do 8 miejscowości docelowych z godzinami przyjazdu i wyjazdu (do druku) i zapewnione posiłki. Wyliczenie diety z opisem zastosowanej reguły jest w arkuszu **Wyliczenia**.
3. **Sekcja 3** – przejazdy: odcinki trasy (ostatni = powrót) ze środkiem lokomocji i kosztem; opcjonalnie [kilometrówka](#kilometrówka) i jazdy na miejscu.
4. **Sekcja 4** – tabele noclegów wg rachunków i innych wydatków (każdy rachunek w osobnym wierszu: opis i kwota). Noclegi wg rachunków są zwracane najwyżej do limitu: 20 × dieta (900 zł) za każdą noc z rachunkiem (§ 8 ust. 1); zgodę pracodawcy na wyższy koszt (§ 8 ust. 2) zaznaczysz w arkuszu **Ryczałty**.
5. Arkusz **Ryczałty** – liczba noclegów bez rachunku w każdej miejscowości (**150% diety** = 67,50 zł za nocleg, gdy trwał co najmniej 6 h między 21:00 a 7:00, § 8) i ryczałt na komunikację miejscową (**20% diety** = 9 zł za każdą rozpoczętą dobę podróży, § 9 – domyślnie „nie”, bo nie przysługuje, gdy nie ponosisz kosztów dojazdów, np. jeździsz samochodem). Wynik trafia do sekcji 4.

Zasady (§ 7 rozporządzenia MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190):

| Czas podróży | Dieta |
|---|---|
| do 1 doby: mniej niż 8 h | nie przysługuje |
| do 1 doby: od 8 do 12 h | 50% (22,50 zł) |
| do 1 doby: ponad 12 h | 100% (45 zł) |
| ponad dobę: każda pełna doba | 100% |
| ponad dobę: niepełna doba do 8 h / ponad 8 h | 50% / 100% |

Zapewnione bezpłatnie posiłki pomniejszają dietę: śniadanie 25%, obiad 50%, kolacja 25% stawki 45 zł. Dieta nie spada poniżej zera, a przy całodziennym wyżywieniu nie przysługuje. Czas podróży uwzględnia zmianę czasu letni/zimowy (25.10.2026 0:00–12:00 = 13 h → pełna dieta).

**Przykład z pliku:** wyjazd z Poznania 03.11.2026 06:00, powrót 05.11.2026 19:30 = 61 h 30 min = 2 doby + 13 h 30 min (ponad 8 h → pełna dieta), czyli 3 diety × 45 zł = 135,00 zł. Potrącenie za 2 śniadania w hotelu: 2 × 25% × 45 zł = 22,50 zł. **Należna dieta: 112,50 zł.** Z noclegami 480 zł ogółem do rozliczenia **592,50 zł**.

Stawka diety i procenty za posiłki są w arkuszu **Parametry**. Firma spoza sfery budżetowej może w regulaminie ustalić wyższą dietę, ale nie niższą niż z rozporządzenia.

## Zgłoś błąd albo pomysł

Kalkulator liczy inaczej, niż powinien, plik nie działa albo masz pomysł na zmianę? [Załóż zgłoszenie](https://github.com/krystianr84/delegacja_zagraniczna_plus/issues/new/choose) – formularz podpowie, co podać. Nie wpisuj w nim imion, nazwisk ani numerów poleceń, wystarczą kraje, daty i kwoty.

## Dla programistów

Plik `.xlsx` jest generowany ze skryptów w `build/` (Python + Excel przez COM). Budowanie, testy, struktura repozytorium i wydawanie nowych wersji: [`docs/BUDOWANIE.md`](docs/BUDOWANIE.md).

## Zastrzeżenie

Narzędzie pomocnicze, bez gwarancji poprawności wyliczeń. Przed wypłatą sprawdź wynik z obowiązującymi przepisami i regulaminem podróży w Twojej firmie. Projekt nie jest powiązany z NBP.

## Licencja

Kalkulator (plik `.xlsx`, skrypty w `build/` i dokumentacja) jest udostępniony na licencji **MIT** – zobacz [`LICENSE`](LICENSE). Możesz go używać, kopiować, zmieniać i rozpowszechniać, także w firmie i komercyjnie, pod warunkiem zachowania informacji o autorze i treści licencji. Oprogramowanie jest dostarczane „tak jak jest”, bez żadnej gwarancji.

Stawki diet pochodzą z rozporządzenia (akt prawny – nie podlega prawu autorskiemu).
