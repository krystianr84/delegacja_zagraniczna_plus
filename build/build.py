import json, os, sys, datetime as dt
from copy import copy
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
from wspolne import *

HERE = os.path.dirname(os.path.abspath(__file__))
ARGS = [a for a in sys.argv[1:] if not a.startswith("--")]
PUSTY = "--pusty" in sys.argv[1:]   # pusty szablon: bez przykładowych danych (zostają tylko wartości domyślne)
OUT = ARGS[0] if ARGS else os.path.join(HERE, "..", "Kalkulator_delegacji_zagranicznej.xlsx")
WERSJA, WERSJA_DATA = "3.0", "02.12.2026"
kraje = json.load(open(os.path.join(HERE, "kraje.json"), encoding="utf-8"))
WALUTY = ["EUR", "USD", "AUD", "DKK", "JPY", "CAD", "NOK", "CHF", "SEK", "GBP"]
F = {}  # formuły wpisywane później przez Excel (Formula2)

wb = Workbook()
kal = wb.active
kal.title = "Kalkulator"
kur = wb.create_sheet("Kursy NBP")
kra = wb.create_sheet("Kraje")
par = wb.create_sheet("Parametry")
ins = wb.create_sheet("Instrukcja")
rap = wb.create_sheet("Raport")
dele = wb.create_sheet("Delegacja")
ryc = wb.create_sheet("Ryczałty")
wyl = wb.create_sheet("Wyliczenia")
przygotuj_arkusze(wb)


# ---------------- Parametry ----------------
par.column_dimensions["A"].width = 2
par.column_dimensions["B"].width = 46
par.column_dimensions["C"].width = 12
par.column_dimensions["D"].width = 60
par["B1"] = "Parametry diety zagranicznej"
par["B1"].font = f_title
src_rozp = "Rozp. MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190"
P = [
    (3, "Potrącenie za śniadanie (% diety)", 0.15, f"{src_rozp}, §14 ust. 2"),
    (4, "Potrącenie za obiad (% diety)", 0.30, f"{src_rozp}, §14 ust. 2"),
    (5, "Potrącenie za kolację (% diety)", 0.30, f"{src_rozp}, §14 ust. 2"),
    (6, "Ryczałt za nocleg bez rachunku (% limitu noclegu)", 0.25, f"{src_rozp}, §16 ust. 2"),
    (7, "Ryczałt za dojazd z i do dworca / lotniska (% diety)", 1.00, f"{src_rozp}, §17 ust. 1"),
    (8, "Ryczałt za dojazd z lub do dworca – w jedną stronę (% diety)", 0.50, f"{src_rozp}, §17 ust. 2"),
    (9, "Ryczałt na komunikację miejscową (% diety za rozpoczętą dobę)", 0.10, f"{src_rozp}, §17 ust. 3"),
    (10, "Dieta za dobę pobytu w szpitalu (% diety)", 0.25, f"{src_rozp}, §15"),
]
for r, l, v, s in P:
    par[f"B{r}"] = l
    inp(par[f"C{r}"], v, "0%")
    note(par, f"D{r}", "Źródło: " + s)
KM_N, KM_S = stawki_km(par, 12)   # kilometrówka: B13:C17

# ---------------- Kraje ----------------
kra.column_dimensions["A"].width = 32
for c in "BC":
    kra.column_dimensions[c].width = 16
hdr(kra, 1, "ABCD", ["Państwo", "Waluta", "Dieta za dobę", "Limit noclegu"], 30)
kra.column_dimensions["D"].width = 16
for i, (n, w, d, limit) in enumerate(kraje, start=2):
    kra[f"A{i}"] = n
    kra[f"A{i}"].border = box
    inp(kra[f"B{i}"], w)
    inp(kra[f"C{i}"], d, "#,##0")
    inp(kra[f"D{i}"], limit, "#,##0")
KR_LAST = 1 + len(kraje)
note(kra, "F2", "Źródło: załącznik do " + src_rozp + " (stawki obowiązujące od 29.11.2022).")
note(kra, "F3", "Gibraltar = Wielka Brytania; Hongkong 55 USD; Tajwan 40 EUR (uwagi pod tabelą załącznika).")
note(kra, "F4", "Po zmianie rozporządzenia wystarczy poprawić kwoty w tej tabeli – kalkulator przeliczy się sam.")
kra.freeze_panes = "A2"
KR_A = f"Kraje!$A$2:$A${KR_LAST}"
KR = lambda col: f"Kraje!${col}$2:${col}${KR_LAST}"

# ---------------- Kalkulator: stałe układu ----------------
# sekcja 1: dwie kolumny pól – lewa (B: etykieta, C:G wartość), prawa (I:J etykieta, K:L wartość)
PRAC, STAN, CEL, NR, DPOL, MIEJ, SROD = (f"C{r}" for r in range(5, 12))
WYJ, POW, DKURS, TRYB, ZAL, TERM, DOW = (f"K{r}" for r in range(5, 12))
ETAPY = 8
E0 = 15                 # pierwszy wiersz etapów (dane)
E1 = E0 + ETAPY - 1
RET = E1 + 1            # wiersz „Powrót” (przekroczenie granicy PL)
PS = RET + 3            # sekcja 3 Kalkulatora: przejazdy (odcinki trasy, kilometrówka, jazdy na miejscu) – wspolne.sekcja_przejazdy()
# arkusz „Wyliczenia”: dieta etapami i według walut
R0 = 6                  # pierwszy wiersz wyliczeń
R1 = R0 + ETAPY - 1
RS = R1 + 1             # wiersz „DIETA RAZEM”
V0 = RS + 2             # sekcja: dieta wg walut
VL = V0 + 1 + len(WALUTY)

# ---------------- Kursy NBP ----------------
kur.column_dimensions["A"].width = 2
kur.column_dimensions["B"].width = 37.7
for c in "CDEFGHIJKL":
    kur.column_dimensions[c].width = 13
kur["B1"] = "Kursy średnie NBP (tabela A) – pobierane automatycznie z api.nbp.pl"
kur["B1"].font = f_title
sec(kur, 3, "A. Kursy do przeliczenia diety", "L")
kur["B4"] = "Data przedłożenia rachunku (z Kalkulatora)"
out(kur["C4"], D)
kur["C4"].font = f_link
F["'Kursy NBP'!C4"] = f'=IF(Kalkulator!{DKURS}="","",Kalkulator!{DKURS})'
kur["B5"] = "Szukany kurs: ostatni opublikowany do dnia"
out(kur["C5"], D)
F["'Kursy NBP'!C5"] = f'=IF(C4="","",C4-IF(Kalkulator!{TRYB}="w dniu daty kursu",0,1))'
# C:E – kurs użyty w wyliczeniach (z NBP albo z kursu ręcznego); F:H – kurs ręczny (awaryjnie, gdy WEBSERVICE nie działa)
hdr(kur, 7, "BCDEFGHI", ["Waluta", "Kurs średni (PLN za 1 jedn.)", "Data notowania", "Nr tabeli NBP",
                         "Kurs ręczny (opcjonalnie)", "Data notowania (ręcznie)", "Nr tabeli (ręcznie)", "Źródło kursu"], 42)
KRS0, KRS1 = 8, 7 + len(WALUTY)
for i, w in enumerate(WALUTY):
    r = KRS0 + i
    kur[f"B{r}"] = w
    for c in "BCDEI":
        out(kur[f"{c}{r}"])
    kur[f"C{r}"].number_format = M4
    kur[f"D{r}"].number_format = D
    inp(kur[f"F{r}"], fmt=M4)
    inp(kur[f"G{r}"], fmt=D)
    inp(kur[f"H{r}"], fmt="@")
    # surowa odpowiedź API (ukryta kolumna N) – jedno zapytanie na walutę
    F[f"'Kursy NBP'!N{r}"] = (
        f'=IF($C$5="","",IFERROR(WEBSERVICE("https://api.nbp.pl/api/exchangerates/rates/A/"&B{r}&"/"&'
        f'{ymd("($C$5-14)")}&"/"&{ymd("$C$5")}&"/?format=xml"),"BLAD"))')
    F[f"'Kursy NBP'!C{r}"] = (
        f'=IF(F{r}<>"",F{r},IF(N{r}="","",IFERROR(NUMBERVALUE(TEXTBEFORE(TEXTAFTER(N{r},"<Mid>",-1),"</Mid>"),"."),"brak kursu")))')
    F[f"'Kursy NBP'!D{r}"] = (
        f'=IF(F{r}<>"",IF(G{r}="","",G{r}),IF(N{r}="","",IFERROR(LET(s,TEXTBEFORE(TEXTAFTER(N{r},"<EffectiveDate>",-1),"</EffectiveDate>"),'
        f'DATE(LEFT(s,4),MID(s,6,2),RIGHT(s,2))),"-")))')
    F[f"'Kursy NBP'!E{r}"] = (
        f'=IF(F{r}<>"",H{r},IF(N{r}="","",IFERROR(TEXTBEFORE(TEXTAFTER(N{r},"<No>",-1),"</No>"),"-")))')
    F[f"'Kursy NBP'!I{r}"] = f'=IF(F{r}<>"","wpisany ręcznie",IF(ISNUMBER(C{r}),"NBP",""))'
KURS_W = f"'Kursy NBP'!$B${KRS0}:$B${KRS1}"
KURS_K = f"'Kursy NBP'!$C${KRS0}:$C${KRS1}"
KRF = f"'Kursy NBP'!$F${KRS0}:$F${KRS1}"
KRG = f"'Kursy NBP'!$G${KRS0}:$G${KRS1}"
KRH = f"'Kursy NBP'!$H${KRS0}:$H${KRS1}"
kur.column_dimensions["N"].hidden = True
for c in "FG":
    kur.column_dimensions[c].width = 14
kur.column_dimensions["I"].width = 15
for c in "EH":   # nr tabeli, np. 196/A/NBP/2026
    kur.column_dimensions[c].width = 15.5
note(kur, "K8", "Kurs z ostatniego dnia roboczego – zapytanie obejmuje 14 dni wstecz, więc weekendy i święta nie powodują błędu.")
note(kur, "K9", "Kursy pobierają się same po zmianie daty. Ręczne odświeżenie: Ctrl+Alt+F9.")
note(kur, "K11", "Kurs ręczny (F–H) wpisz tylko wtedy, gdy kurs nie pobiera się automatycznie (np. sieć firmowa blokuje api.nbp.pl).")
note(kur, "K12", "Kurs średni, datę i nr tabeli A znajdziesz na nbp.pl/statystyka-i-sprawozdawczosc/kursy/tabela-a. Wpisany kurs zastępuje kurs z NBP.")
note(kur, "K13", "Żeby wrócić do kursu pobieranego automatycznie, usuń kurs ręczny (kolumny F–H).")
vkr = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                     showErrorMessage=True, errorTitle="Niepoprawny kurs", error="Wpisz kurs większy od zera, np. 4,2563.")
vkd = DataValidation(type="decimal", operator="between", formula1="36526", formula2="73051", allow_blank=True,
                     showErrorMessage=True, errorTitle="Niepoprawna data", error="Wpisz datę notowania, np. 14.09.2026.")
for v_, ref_ in ((vkr, f"F{KRS0}:F{KRS1}"), (vkd, f"G{KRS0}:G{KRS1}")):
    kur.add_data_validation(v_)
    v_.add(ref_)
# brakująca data / nr tabeli przy wpisanym kursie ręcznym – czerwone pole (Raport drukuje datę i nr tabeli)
for c in "GH":
    kur.conditional_formatting.add(f"{c}{KRS0}:{c}{KRS1}", FormulaRule(
        formula=[f'AND($F{KRS0}<>"",{c}{KRS0}="")'], fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))
kur.conditional_formatting.add(f"I{KRS0}:I{KRS1}", FormulaRule(
    formula=[f'$F{KRS0}<>""'], font=Font(name=FONT, bold=True, color="C65911")))

sec(kur, 20, "B. Kursy NBP z podanego okresu (domyślnie pobyt za granicą – daty można nadpisać)", "L")
kur["B21"] = "Od dnia"
inp(kur["C21"], fmt=D)
F["'Kursy NBP'!C21"] = f'=IF(Kalkulator!D{E0}="","",INT(Kalkulator!D{E0}))'
kur["B22"] = "Do dnia"
inp(kur["C22"], fmt=D)
F["'Kursy NBP'!C22"] = f'=IF(Kalkulator!D{RET}="","",INT(Kalkulator!D{RET}))'
note(kur, "D21", "Maks. 93 dni w jednym zapytaniu (ograniczenie API NBP).")
hdr(kur, 24, ["B"] + list("CDEFGHIJKL"), ["Data notowania"] + WALUTY, 22)
for j, w in enumerate(WALUTY):
    c = "CDEFGHIJKL"[j]
    F[f"'Kursy NBP'!{c}23"] = (
        f'=IF(OR($C$21="",$C$22=""),"",IFERROR(WEBSERVICE("https://api.nbp.pl/api/exchangerates/rates/A/{w}/"&'
        f'{ymd("$C$21")}&"/"&{ymd("$C$22")}&"/?format=xml"),"BLAD"))')
    F[f"'Kursy NBP'!{c}25"] = (
        f'=IF({c}23="","",IFERROR(TRANSPOSE(NUMBERVALUE(TEXTBEFORE(DROP(TEXTSPLIT({c}23,"<Mid>"),,1),"</Mid>"),".")),"brak notowań"))')
F["'Kursy NBP'!B25"] = (
    '=IF(C23="","",IFERROR(LET(p,LEFT(DROP(TEXTSPLIT(C23,"<EffectiveDate>"),,1),10),'
    'TRANSPOSE(DATE(LEFT(p,4),MID(p,6,2),RIGHT(p,2)))),"brak notowań w tym okresie"))')
kur.row_dimensions[23].hidden = True
for r in range(25, 25 + 93):
    kur[f"B{r}"].number_format = D
    kur[f"B{r}"].alignment = Alignment(horizontal="center")
    for c in "CDEFGHIJKL":
        kur[f"{c}{r}"].number_format = "0.0000##"
kur.freeze_panes = "A4"

# ---------------- Kalkulator ----------------
widths = {"A": 2, "B": 31.6, "C": 22, "D": 19}
for c in "EFGHIJKLM":
    widths[c] = 13
widths["F"] = widths["G"] = 16.5
widths["I"] = widths["J"] = 16.5   # daty z godziną przyjazdu/wyjazdu; etykiety prawej kolumny sekcji 1 (I:J)
for k, v in widths.items():
    kal.column_dimensions[k].width = v
kal["B1"] = "Kalkulator diety zagranicznej"
kal["B1"].font = f_title
kal["B2"] = f"ver. {WERSJA} ({WERSJA_DATA}) · wg rozporządzenia MPiPS z 29.01.2013 (t.j. Dz.U. 2023 poz. 2190) · kursy NBP pobierane automatycznie"
kal["B2"].font = f_sub
kontrola_e1(kal)

sec(kal, 4, "1. Dane podróży i polecenia wyjazdu", "N")
dane = [  # (adres, etykieta, przykład, format, podpowiedź)
    (PRAC, "Pracownik (imię i nazwisko)", "Jan Kowalski", None, None),
    (STAN, "Stanowisko służbowe", "Serwisant", None, None),
    (CEL, "Cel podróży / zlecenie serwisowe", "Serwis linii pakującej – klient w Monachium i Linzu", None, None),
    (NR, "Nr polecenia wyjazdu", "1/2026", None, None),
    (DPOL, "Data polecenia (z dnia)", dt.date(2026, 9, 10), D, None),
    (MIEJ, "Miejscowość wyjazdu i powrotu", "Poznań", None, None),
    (SROD, "Środki lokomocji", "samochód służbowy", None, "Domyślny środek lokomocji w tabeli przejazdów delegacji."),
    (WYJ, "Wyjazd z miejscowości (data i godz.)", dt.datetime(2026, 9, 14, 5, 30), DT, "Wyjazd z domu / siedziby. Puste = przekroczenie granicy z etapu 1."),
    (POW, "Powrót do miejscowości (data i godz.)", dt.datetime(2026, 9, 18, 22, 0), DT, "Powrót do domu / siedziby. Puste = powrót przez granicę."),
    (DKURS, "Data przedłożenia rachunku", dt.date(2026, 9, 10), D, "Dzień przedłożenia rachunku kosztów podróży – od niego zależy kurs średni NBP (pobierany automatycznie)."),
    (TRYB, "Kurs NBP z dnia", "ostatni dzień roboczy przed datą przedłożenia", None, "„ostatni dzień roboczy przed datą przedłożenia” = kurs z ostatniego dnia roboczego przed datą z K7 (praktyka podatkowa); „w dniu” = §20 rozporządzenia."),
    (ZAL, "Pobrana zaliczka (zł)", None, M2, "Tylko do druku delegacji: pomniejsza kwotę do wypłaty."),
    (TERM, "Termin rozliczenia zaliczki (dni)", None, "0", None),
    (DOW, "Liczba załączonych dowodów", None, "0", "Rachunki, bilety itp. – do pola „Załączam … dowodów”."),
]
if PUSTY:
    dane = [(a, l, v if a == TRYB else None, fm_, n) for a, l, v, fm_, n in dane]
for a, l, v, fm_, n in dane:
    col, r = a[0], int(a[1:])
    lab = "B" if col == "C" else "I"
    kal[f"{lab}{r}"] = l
    if col == "C":
        kal.merge_cells(f"C{r}:G{r}")
    else:
        kal.merge_cells(f"I{r}:J{r}")
        kal.merge_cells(f"K{r}:L{r}")
    inp(kal[a], v, fm_)
    kal[a].alignment = Alignment(horizontal="left", shrink_to_fit=(a == TRYB))   # długa etykieta trybu kursu
    if n:
        kal[a].comment = Comment(n, "Kalkulator")

# pasek sekcji 2 podzielony na grupy kolumn: dieta | miejscowość i godziny | szpital i wyżywienie
GRUPY = [("B", "G", "2. Pobyt za granicą – kraj, wjazd i zapewnione posiłki (dieta)", "1F3864"),
         ("H", "J", "Miejscowość i godziny (do druku delegacji)", "2E75B6"),
         ("K", "L", "Szpital, wyżywienie", "C00000")]
for c0, c1, txt_, kol in GRUPY:
    kal[f"{c0}{E0-2}"] = txt_
    for c in kal[f"{c0}{E0-2}:{c1}{E0-2}"][0]:
        c.fill = PatternFill("solid", start_color=kol)
        c.font = f_sec
    kal[f"{c1}{E0-2}"].border = Border(right=Side(style="medium", color="FFFFFF"))
kal.row_dimensions[E0 - 2].height = 20
hdr(kal, E0 - 1, "BCDEFGHIJKL", ["Etap", "Kraj", "Wjazd do kraju (data i godz.)",
                                "Śniadania (szt.)", "Obiady (szt.)", "Kolacje (szt.)",
                                "Miejscowość", "Przyjazd (data i godz.)", "Wyjazd (data i godz.)",
                                "Doby w szpitalu", "Należność na wyżywienie"], 32)
kal[f"B{E0-1}"].comment = Comment("Każdy kraj to osobny etap. Etap trwa do wjazdu do następnego kraju albo do powrotu przez granicę.\n"
                                  "Kilka miejscowości w tym samym kraju = kolejne etapy z tym samym krajem – dieta liczy się dla nich łącznie, jak za jeden pobyt.\n"
                                  "Kolejny wiersz uaktywnia się po wybraniu kraju w poprzednim.", "Kalkulator")
kal[f"E{E0-1}"].comment = Comment("Liczba posiłków zapewnionych w tym kraju (np. śniadania w cenie hotelu) – pomniejszają dietę (§14).", "Kalkulator")
kal[f"K{E0-1}"].comment = Comment("Liczba dób pobytu w szpitalu lub innym zakładzie leczniczym w tym kraju – za każdą przysługuje 25% diety (§15).\n"
                                  "Za doby w szpitalu nie wpisuj zapewnionych posiłków.", "Kalkulator")
kal[f"L{E0-1}"].comment = Comment("Kwota otrzymana od strony zagranicznej (np. od klienta) na wyżywienie w tym kraju, w walucie diety kraju.\n"
                                  "Pomniejsza dietę; gdy jest równa diecie lub wyższa – dieta nie przysługuje (§14 ust. 4).", "Kalkulator")
przyklad = {
    E0: ["Niemcy", dt.datetime(2026, 9, 14, 10, 30), 2, 0, 0, "Monachium",
         dt.datetime(2026, 9, 14, 12, 15), dt.datetime(2026, 9, 16, 9, 0)],
    E0 + 1: ["Austria", dt.datetime(2026, 9, 16, 14, 0), 2, 0, 0, "Linz",
             dt.datetime(2026, 9, 16, 15, 30), dt.datetime(2026, 9, 18, 14, 0)],
}
if PUSTY:
    przyklad = {}
for i in range(ETAPY):
    r = E0 + i
    kal[f"B{r}"] = f"Etap {i+1}"
    kal[f"B{r}"].border = box
    kal[f"B{r}"].alignment = Alignment(horizontal="center")
    vals = przyklad.get(r, [None] * 8)
    for c, v, fm in zip("CDEFGHIJ", vals, [None, DT, "0", "0", "0", None, DT, DT]):
        inp(kal[f"{c}{r}"], v, fm)
        kal[f"{c}{r}"].alignment = Alignment(horizontal="center")
    inp(kal[f"K{r}"], fmt="0")
    kal[f"K{r}"].alignment = Alignment(horizontal="center")
    inp(kal[f"L{r}"], fmt=M2)
kal[f"B{RET}"] = "Powrót"
kal[f"C{RET}"] = "Polska"
for c in "BCEFGHIJKL":
    kal[f"{c}{RET}"].border = box
    kal[f"{c}{RET}"].fill = fill_off
    kal[f"{c}{RET}"].alignment = Alignment(horizontal="center")
kal[f"B{RET}"].font = f_bold
inp(kal[f"D{RET}"], None if PUSTY else dt.datetime(2026, 9, 18, 16, 45), DT)
kal[f"D{RET}"].alignment = Alignment(horizontal="center")
kal.merge_cells(f"E{RET}:G{RET}")
kal[f"E{RET}"] = "koniec pobytu za granicą (§12)"
kal[f"E{RET}"].font = f_note
kal.column_dimensions["K"].width = 13
kal.column_dimensions["L"].width = 15
kal[f"I{E0}"].comment = Comment("Godzina dotarcia na miejsce (hotel / klient).\nPuste = chwila wjazdu do kraju.\n"
                                "Tylko do druku delegacji – nie wpływa na dietę.", "Kalkulator")
kal[f"J{E0}"].comment = Comment("Godzina wyjazdu z miejscowości (np. z hotelu).\nPuste = wjazd do kolejnego kraju "
                                "albo powrót przez granicę.\nTylko do druku delegacji – nie wpływa na dietę.", "Kalkulator")
# pod etapami: dieta należna (szczegóły w arkuszu „Wyliczenia”)
kal.merge_cells(f"B{RET+1}:L{RET+1}")
kal[f"B{RET+1}"].font = Font(name=FONT, size=9, italic=True, color="1F3864")
F[f"Kalkulator!B{RET+1}"] = (f'=IF(COUNTIF(Wyliczenia!$M${R0}:$M${R1},"brak kursu")>0,"Dieta: brak kursu NBP – szczegóły w arkuszu „Wyliczenia”",'
                             f'IF(N(Wyliczenia!M{RS})=0,"","Dieta należna: "&FIXED(Wyliczenia!M{RS},2)&" zł"'
                             f'&IFERROR(" ("&TEXTJOIN(" + ",TRUE,FILTER(FIXED(Wyliczenia!C{V0+2}:C{VL},2)&" "&Wyliczenia!B{V0+2}:B{VL},Wyliczenia!C{V0+2}:C{VL}<>0))&")","")'
                             f'&" – wyliczenie etapami: arkusz „Wyliczenia”"))')

# sekcja 3: przejazdy – odcinki trasy (wiersz k = dojazd do etapu k, ostatni = powrót), kilometrówka, jazdy na miejscu
# przejazd: waluta obca → kurs NBP jak dla diety
pln = lambda kw, wal: (f'IF(N({kw})=0,"",IF(OR({wal}="",{wal}="PLN"),{kw},'
                       f'IFERROR(ROUND({kw}*XLOOKUP({wal},{KURS_W},{KURS_K}),2),"brak kursu")))')
DOM_K = f'IF(${MIEJ[0]}${MIEJ[1:]}="","Polska",${MIEJ[0]}${MIEJ[1:]})'
miejsce = lambda r: f'IF($H${r}<>"",$H${r},$C${r})'
N_ET_K = f'COUNTIF($C${E0}:$C${E1},"?*")'


def trasa(j):
    if j < ETAPY:
        k = E0 + j
        return f'IF($C${k}="","",{DOM_K if j == 0 else miejsce(k - 1)}&" → "&{miejsce(k)})'
    return (f'IF({N_ET_K}=0,"",INDEX(IF($H${E0}:$H${E1}<>"",$H${E0}:$H${E1},$C${E0}:$C${E1}),{N_ET_K})'
            f'&" → "&{DOM_K})')


PRZ = sekcja_przejazdy(kal, F, PS, ETAPY + 1, trasa, KM_N, KM_S, f"${SROD[0]}${SROD[1:]}", E0, waluta=WALUTY, pln=pln)
PR0, PR1, JM0, JM1, KMON = PRZ["PR0"], PRZ["PR1"], PRZ["JM0"], PRZ["JM1"], PRZ["ON"]

# ---------------- Wyliczenia (dieta etapami i wg walut – tylko formuły) ----------------
for k_, v_ in widths.items():
    wyl.column_dimensions[k_].width = v_
wyl["B1"] = "Wyliczenia diety (automatycznie)"
wyl["B1"].font = f_title
wyl["B2"] = "arkusz liczy się sam z danych w arkuszu „Kalkulator” · dieta wg §13–15 rozporządzenia MPiPS z 29.01.2013"
wyl["B2"].font = f_sub
sec(wyl, R0 - 2, "1. Wyliczenie diety dla każdego etapu", "M")
hdr(wyl, R0 - 1, "BCDEFGHIJKLM", [
    "Etap", "Kraj", "Waluta", "Dieta za dobę", "Od", "Do", "Czas (godz.)", "Liczba diet",
    "Potrącenie (posiłki, szpital, należność)", "Dieta należna (waluta)", "Kurs NBP", "Dieta należna (PLN)"], 42)
fm = {"C": None, "D": None, "E": "#,##0.00", "F": DT, "G": DT, "H": "0.00", "I": "0.0000",
      "J": M2, "K": M2, "L": "0.0000##", "M": M2}
# Kolejne etapy z tym samym krajem (np. kilka noclegów w różnych miejscowościach Niemiec) to jeden pobyt w kraju:
# dietę liczy pierwszy etap grupy („główny”) – od jego wjazdu do wjazdu do innego kraju / powrotu, z posiłkami całej grupy;
# etapy-kontynuacje pokazują tylko swój czas i odsyłacz. Ukryte kolumny pomocnicze (wiersze wyliczeń):
# P = nr etapu głównego grupy, Q:S = posiłki grupy (śniadania, obiady, kolacje – tylko w etapie głównym), T = liczba etapów w grupie,
# U = doby w szpitalu w grupie, W = należność na wyżywienie od strony zagranicznej w grupie (§14 ust. 4).
POM = "PQRSTUW"
for c in POM:
    wyl.column_dimensions[c].hidden = True
KAL = "Kalkulator!"
for i in range(ETAPY):
    r, k = R0 + i, E0 + i
    nxt = f'IF({KAL}C{k+1}<>"",{KAL}D{k+1},{KAL}$D${RET})' if i < ETAPY - 1 else f"{KAL}$D${RET}"
    wyl[f"B{r}"] = f"Etap {i+1}"
    wyl[f"B{r}"].border = box
    wyl[f"B{r}"].alignment = Alignment(horizontal="center")
    for c, f_ in fm.items():
        out(wyl[f"{c}{r}"], f_, bold=(c in "KM"))
    on = f'{KAL}C{k}=""'
    F[f"Wyliczenia!P{r}"] = (f'=IF({on},"",{i+1})' if i == 0 else
                             f'=IF({on},"",IF({KAL}C{k}={KAL}C{k-1},P{r-1},{i+1}))')
    F[f"Wyliczenia!T{r}"] = f'=IF(OR({on},P{r}<>{i+1}),"",COUNTIF($P${R0}:$P${R1},{i+1}))'
    for c_pos, c_e in zip("QRSUW", "EFGKL"):
        F[f"Wyliczenia!{c_pos}{r}"] = f'=IF(T{r}="","",SUMIF($P${R0}:$P${R1},{i+1},{KAL}{c_e}${E0}:{c_e}${E1}))'
    glowny = f'ISNUMBER(T{r})'
    off = f'OR({on},NOT({glowny}))'          # pusty etap albo kontynuacja – bez diety
    # koniec grupy: wjazd w etapie po ostatnim etapie grupy (pusty etap / wiersz „Powrót” → powrót przez granicę)
    koniec = (f'INDEX({KAL}$D${E0}:$D${RET},LET(poz,{i+1}+T{r},'
              f'IF(INDEX({KAL}$C${E0}:$C${RET},poz)="",{ETAPY+1},poz)))')
    F[f"Wyliczenia!C{r}"] = f'=IF({on},"",{KAL}C{k})'
    F[f"Wyliczenia!D{r}"] = f'=IF({on},"",XLOOKUP({KAL}C{k},{KR_A},{KR("B")},"?"))'
    F[f"Wyliczenia!E{r}"] = f'=IF({on},"",XLOOKUP({KAL}C{k},{KR_A},{KR("C")},0))'
    F[f"Wyliczenia!F{r}"] = f'=IF({on},"",{KAL}D{k})'
    F[f"Wyliczenia!G{r}"] = f'=IF({on},"",IF({glowny},{koniec},{nxt}))'
    # czas z uwzględnieniem zmiany czasu (daty czasem polskim) – czas_pl() w wspolne.py
    F[f"Wyliczenia!H{r}"] = f'=IF({on},"",IFERROR(MAX(0,ROUND(({czas_pl(f"F{r}", f"G{r}")})*1440,0)/60),0))'
    # §13 ust. 3: pełne doby + niepełna doba: do 8 h 1/3, 8–12 h 1/2, ponad 12 h cała dieta
    F[f"Wyliczenia!I{r}"] = (f'=IF({on},"",IF({glowny},LET(h,H{r},d,INT(h/24),reszta,h-24*d,'
                             f'd+IF(reszta=0,0,IF(reszta<=8,1/3,IF(reszta<=12,1/2,1)))),"↑ w etapie "&P{r}))')
    # §14 ust. 2: śniadanie 15%, obiad 30%, kolacja 30% diety dziennej (posiłki z całej grupy);
    # §15: za dobę w szpitalu 25% diety – potrącenie 75% diety za każdą dobę (niepełna doba: część jej diety)
    F[f"Wyliczenia!J{r}"] = (f'=IF({off},"",ROUND(E{r}*(N(Q{r})*Parametry!$C$3+N(R{r})*Parametry!$C$4'
                             f'+N(S{r})*Parametry!$C$5+(1-Parametry!$C$10)*MIN(N(U{r}),I{r})),2)+ROUND(N(W{r}),2))')
    # §14 ust. 4: należność pieniężna na wyżywienie od strony zagranicznej pomniejsza dietę (K = MAX(0, dieta − potrącenia))
    F[f"Wyliczenia!K{r}"] = f'=IF({off},"",MAX(0,ROUND(E{r}*I{r}-J{r},2)))'
    F[f"Wyliczenia!L{r}"] = f'=IF({off},"",XLOOKUP(D{r},{KURS_W},{KURS_K},"brak kursu"))'
    F[f"Wyliczenia!M{r}"] = f'=IF({off},"",IF(ISNUMBER(L{r}),ROUND(K{r}*L{r},2),"brak kursu"))'
wyl[f"B{RS}"] = "DIETA RAZEM (PLN)"
for c in "BCDEFGHIJKLM":
    wyl[f"{c}{RS}"].fill = fill_tot
    wyl[f"{c}{RS}"].font = f_total
    wyl[f"{c}{RS}"].border = box
F[f"Wyliczenia!M{RS}"] = f"=SUM(M{R0}:M{R1})"
wyl[f"M{RS}"].number_format = M2
wyl.conditional_formatting.add(f"B{R0}:M{R1}", FormulaRule(formula=[f'$C{R0}=""'], font=f_off))
wyl.conditional_formatting.add(f"B{R0}:M{R1}", FormulaRule(formula=[f'ISTEXT($I{R0})'], font=f_off))   # kontynuacja pobytu w tym samym kraju

sec(wyl, V0, "2. Dieta według walut", "E")
hdr(wyl, V0 + 1, "BCDE", ["Waluta", "Dieta (waluta)", "Kurs NBP", "Dieta (PLN)"], 30)
for i, w in enumerate(WALUTY):
    r = V0 + 2 + i
    wyl[f"B{r}"] = w
    wyl[f"B{r}"].alignment = Alignment(horizontal="center")
    for c, f_ in zip("BCDE", [None, M2, "0.0000##", M2]):
        out(wyl[f"{c}{r}"], f_)
    F[f"Wyliczenia!C{r}"] = f'=SUMIF($D${R0}:$D${R1},B{r},$K${R0}:$K${R1})'
    F[f"Wyliczenia!D{r}"] = f'=IF(C{r}=0,"",XLOOKUP(B{r},{KURS_W},{KURS_K},"brak kursu"))'
    F[f"Wyliczenia!E{r}"] = f'=IF(D{r}="",0,IF(ISNUMBER(D{r}),ROUND(C{r}*D{r},2),"brak kursu"))'
for r_, t_ in enumerate([
        "Czas: od wjazdu do kraju do wjazdu do kolejnego kraju albo powrotu przez granicę (§12), z uwzględnieniem zmiany czasu letni/zimowy.",
        "Dieta: pełne doby 100%, niepełna doba do 8 h 1/3, ponad 8 do 12 h 1/2, ponad 12 h 100% (§13). Kolejne etapy z tym samym krajem liczone łącznie (wiersz „↑ w etapie”).",
        "Potrącenia: posiłki 15% / 30% / 30% diety (§14 ust. 2), szpital 75% diety za dobę (§15), należność na wyżywienie od strony zagranicznej (§14 ust. 4); dieta ≥ 0."],
        start=VL + 2):
    note(wyl, f"B{r_}", t_)
wyl.freeze_panes = "A4"
wyl.page_setup.orientation = "landscape"
wyl.page_setup.fitToWidth = 1
wyl.page_setup.fitToHeight = 0
wyl.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------- Ryczałty (§16 ust. 2, §17) ----------------
# Ustawienia (I5, I6) + tabela wiersz w wiersz z etapami: noce w miejscowości, noclegi bez rachunku (wpisywane),
# dojazd z/do dworca (wybór), komunikacja miejscowa (doby pobytu w kraju – etapy z tym samym krajem łącznie, jak dieta).
RY_AUTO, RY_KOM, RY_ZGODA = "'Ryczałty'!$I$5", "'Ryczałty'!$I$6", "'Ryczałty'!$I$7"
RY0 = 10
RY1 = RY0 + ETAPY - 1
RYS = RY1 + 1
for c, w in {"A": 2, "B": 12, "C": 18, "D": 18, "E": 8, "F": 10, "G": 10, "H": 13, "I": 12, "J": 12, "K": 18,
             "L": 12, "M": 12, "N": 12, "O": 11, "P": 13, "Q": 13, "R": 13, "S": 13}.items():
    ryc.column_dimensions[c].width = w
ryc["B1"] = "Ryczałty za noclegi i dojazdy"
ryc["B1"].font = f_title
ryc["B2"] = "wg §16 i §17 rozporządzenia MPiPS z 29.01.2013 · kwoty w walucie kraju, przeliczane po kursie NBP jak dieta · wynik trafia do sekcji 4 Kalkulatora"
ryc["B2"].font = f_sub
sec(ryc, 4, "1. Ustawienia", "S")
for r, l, v, n in [
        (5, "Podróż samochodem, motocyklem lub motorowerem (służbowym lub prywatnym)?", "tak",
         "§17 ust. 4 pkt 1: przy podróży własnym/służbowym pojazdem ryczałty za dojazdy (z dworca i komunikacja miejscowa) nie przysługują."),
        (6, "Ryczałt na komunikację miejscową (ponoszę koszty dojazdów na miejscu)?", "tak",
         "§17 ust. 3: 10% diety za każdą rozpoczętą dobę pobytu. Nie przysługuje przy zapewnionych bezpłatnych dojazdach (§17 ust. 4 pkt 2–3)."),
        (7, "Zgoda pracodawcy na zwrot noclegów wg rachunków ponad limit?", "nie",
         "§16 ust. 1 i 3: nocleg wg rachunku zwraca się w granicach limitu kraju (kolumna S); ponad limit tylko za zgodą pracodawcy.")]:
    ryc[f"B{r}"] = l
    ryc[f"B{r}"].font = f_bold
    inp(ryc[f"I{r}"], v)
    ryc[f"I{r}"].alignment = Alignment(horizontal="center")
    note(ryc, f"J{r}", n)
dv(ryc, '"tak,nie"', "I5 I6 I7")
sec(ryc, RY0 - 2, "2. Ryczałty i limit noclegów według etapów (miejscowości)", "S")
hdr(ryc, RY0 - 1, "BCDEFGHIJKLMNOPQRS", [
    "Etap", "Kraj", "Miejscowość", "Waluta", "Dieta za dobę", "Limit noclegu", "Noce w miejscowości",
    "Noclegi bez rachunku (szt.)", "Ryczałt za noclegi (waluta)", "Dojazd z/do dworca, lotniska", "Ryczałt za dojazd (waluta)",
    "Doby pobytu w kraju", "Komunikacja miejscowa (waluta)", "Kurs NBP", "Noclegi – ryczałt (PLN)", "Ryczałty za dojazdy (PLN)",
    "Limit noclegów z rachunkiem (waluta)", "Limit noclegów z rachunkiem (PLN)"], 42)
K_ = lambda c, r: f"Kalkulator!{c}{r}"
for i in range(ETAPY):
    r, k, w3 = RY0 + i, E0 + i, R0 + i
    on = f'Kalkulator!C{k}=""'
    nxt = (f'IF(Kalkulator!C{k+1}<>"",Kalkulator!D{k+1},Kalkulator!$D${RET})' if i < ETAPY - 1 else f"Kalkulator!$D${RET}")
    ryc[f"B{r}"] = f"Etap {i+1}"
    ryc[f"B{r}"].border = box
    ryc[f"B{r}"].alignment = Alignment(horizontal="center")
    for c, f_ in {"C": None, "D": None, "E": None, "F": "#,##0.00", "G": "#,##0.00", "H": "0", "J": M2, "L": M2,
                  "M": "0", "N": M2, "O": "0.0000##", "P": M2, "Q": M2, "R": M2, "S": M2}.items():
        out(ryc[f"{c}{r}"], f_, bold=(c in "PQ"))
    inp(ryc[f"I{r}"], fmt="0")
    inp(ryc[f"K{r}"])
    for c in "CDEHIKM":
        ryc[f"{c}{r}"].alignment = Alignment(horizontal="center")
    F[f"'Ryczałty'!C{r}"] = f'=IF({on},"",Kalkulator!C{k})'
    F[f"'Ryczałty'!D{r}"] = f'=IF({on},"",IF(Kalkulator!H{k}="","",Kalkulator!H{k}))'
    F[f"'Ryczałty'!E{r}"] = f'=IF({on},"",Wyliczenia!D{w3})'
    F[f"'Ryczałty'!F{r}"] = f'=IF({on},"",Wyliczenia!E{w3})'
    F[f"'Ryczałty'!G{r}"] = f'=IF({on},"",XLOOKUP(Kalkulator!C{k},{KR_A},{KR("D")},0))'
    # noce: od przyjazdu do miejscowości (puste = wjazd) do wyjazdu z niej (puste = wjazd do kolejnego etapu / powrót)
    F[f"'Ryczałty'!H{r}"] = (f'=IF({on},"",IFERROR(MAX(0,INT(IF(Kalkulator!J{k}<>"",Kalkulator!J{k},{nxt}))'
                             f'-INT(IF(Kalkulator!I{k}<>"",Kalkulator!I{k},Kalkulator!D{k}))),0))')
    F[f"'Ryczałty'!J{r}"] = f'=IF({on},"",ROUND(N(I{r})*G{r}*Parametry!$C$6,2))'
    F[f"'Ryczałty'!L{r}"] = (f'=IF({on},"",IF(OR({RY_AUTO}="tak",K{r}=""),0,'
                             f'ROUND(F{r}*IF(K{r}="w jedną stronę",Parametry!$C$8,Parametry!$C$7),2)))')
    # komunikacja miejscowa: rozpoczęte doby pobytu w kraju (grupa etapów z tym samym krajem – w etapie głównym)
    F[f"'Ryczałty'!M{r}"] = (f'=IF({on},"",IF(ISNUMBER(Wyliczenia!T{w3}),'
                             f'ROUNDUP(ROUND(Wyliczenia!H{w3}*60,0)/1440,0),"↑ etap "&Wyliczenia!P{w3}))')
    F[f"'Ryczałty'!N{r}"] = (f'=IF({on},"",IF(OR({RY_AUTO}="tak",{RY_KOM}<>"tak",NOT(ISNUMBER(M{r}))),0,'
                             f'ROUND(F{r}*Parametry!$C$9*M{r},2)))')
    # §16 ust. 1: limit dla nocy z rachunkiem = (noce − noclegi bez rachunku) × limit noclegu kraju
    F[f"'Ryczałty'!R{r}"] = f'=IF({on},"",MAX(0,N(H{r})-N(I{r}))*G{r})'
    F[f"'Ryczałty'!O{r}"] = (f'=IF(OR({on},N(J{r})+N(L{r})+N(N{r})+N(R{r})=0),"",'
                             f'XLOOKUP(E{r},{KURS_W},{KURS_K},"brak kursu"))')
    F[f"'Ryczałty'!P{r}"] = f'=IF(OR({on},N(J{r})=0),"",IF(ISNUMBER(O{r}),ROUND(J{r}*O{r},2),"brak kursu"))'
    F[f"'Ryczałty'!Q{r}"] = f'=IF(OR({on},N(L{r})+N(N{r})=0),"",IF(ISNUMBER(O{r}),ROUND((L{r}+N{r})*O{r},2),"brak kursu"))'
    F[f"'Ryczałty'!S{r}"] = f'=IF(OR({on},N(R{r})=0),"",IF(ISNUMBER(O{r}),ROUND(R{r}*O{r},2),"brak kursu"))'
ryc[f"B{RYS}"] = "RAZEM (PLN)"
for c in "BCDEFGHIJKLMNOPQRS":
    ryc[f"{c}{RYS}"].fill = fill_tot
    ryc[f"{c}{RYS}"].font = f_total
    ryc[f"{c}{RYS}"].border = box
for c in "PQS":
    F[f"'Ryczałty'!{c}{RYS}"] = f"=SUM({c}{RY0}:{c}{RY1})"
    ryc[f"{c}{RYS}"].number_format = M2
dv(ryc, '"tam i z powrotem,w jedną stronę"', f"K{RY0}:K{RY1}",
   "Dojazd z i do dworca / lotniska w tej miejscowości (§17 ust. 1–2). Puste = brak.")
vr = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    showErrorMessage=True, error="Wpisz liczbę całkowitą ≥ 0.")
ryc.add_data_validation(vr)
vr.add(f"I{RY0}:I{RY1}")
blad(ryc, f"I{RY0}:I{RY1}", f'N(I{RY0})>N(H{RY0})')
blad(ryc, f"O{RY0}:S{RY1}", f'$O{RY0}="brak kursu"')
ryc.conditional_formatting.add(f"B{RY0}:S{RY1}", FormulaRule(formula=[f'$C{RY0}=""'], fill=p_off, font=f_off))
for r, t in enumerate([
        "Noce w miejscowości – liczone z dat przyjazdu i wyjazdu (Kalkulator, kolumny I–J etapów). Ryczałt za nocleg bez rachunku: 25% limitu noclegu kraju (§16 ust. 2);",
        "    nie przysługuje za czas przejazdu (nocleg w pociągu, samolocie) ani gdy nocleg zapewnia pracodawca lub strona zagraniczna (§16 ust. 4).",
        "Noclegi z rachunkiem wpisz w tabeli w sekcji 4 Kalkulatora – zwrot w granicach limitu (kolumna S: noce bez ryczałtu × limit noclegu kraju, §16 ust. 1);",
        "    wyższy koszt tylko za zgodą pracodawcy (ustawienie I7, §16 ust. 3).",
        "Dojazd z i do dworca, lotniska: jedna dieta w miejscowości docelowej i w każdej, w której był nocleg (§17 ust. 1); tylko w jedną stronę – 50% diety (§17 ust. 2).",
        "Komunikacja miejscowa: 10% diety za każdą rozpoczętą dobę pobytu (§17 ust. 3) – liczone dla każdego kraju (etapy z tym samym krajem łącznie).",
        "Ryczałty za dojazdy nie przysługują przy podróży samochodem, motocyklem lub motorowerem, przy zapewnionych bezpłatnych dojazdach albo gdy pracownik nie ponosi kosztów (§17 ust. 4).",
        "Procenty: arkusz „Parametry”; limity noclegów: arkusz „Kraje”."], start=RYS + 2):
    note(ryc, f"B{r}", t)
ryc.freeze_panes = "A4"
ryc.page_setup.orientation = "landscape"
ryc.page_setup.fitToWidth = 1
ryc.page_setup.fitToHeight = 0
ryc.sheet_properties.pageSetUpPr.fitToPage = True

# sekcja 4: pozostałe koszty podróży – tabele noclegów wg rachunków i innych wydatków + podsumowanie do druku Delegacji
S6 = PRZ["END"] + 2
sec(kal, S6, "4. Pozostałe koszty podróży (do rachunku kosztów w arkuszu „Delegacja”)", "M")
N_NOC, N_INNE = 8, 8      # liczba pozycji w tabelach


def tabela_kosztow(r0, n, tytul, przyklady):
    """Tabela pozycji: B opis, C kwota, D waluta (wpisywane), E kurs NBP, F kwota w PLN. Zwraca (pierwszy, ostatni) wiersz."""
    hdr(kal, r0, "BCDEF", [tytul, "Kwota", "Waluta", "Kurs NBP", "Kwota (PLN)"], 30)
    a, b = r0 + 1, r0 + n
    for i in range(n):
        r = a + i
        o, v, w = przyklady[i] if i < len(przyklady) else (None, None, "PLN")
        inp(kal[f"B{r}"], o)
        inp(kal[f"C{r}"], v, M2)
        inp(kal[f"D{r}"], w)
        kal[f"D{r}"].alignment = Alignment(horizontal="center")
        out(kal[f"E{r}"], "0.0000##")
        out(kal[f"F{r}"], M2)
        F[f"Kalkulator!E{r}"] = f'=IF(OR(N(C{r})=0,D{r}="",D{r}="PLN"),"",XLOOKUP(D{r},{KURS_W},{KURS_K},"brak kursu"))'
        F[f"Kalkulator!F{r}"] = f"={pln(f'C{r}', f'D{r}')}"
    return a, b


NO0, NO1 = tabela_kosztow(S6 + 1, N_NOC, "Noclegi wg rachunków – hotel, miejscowość",
                          [] if PUSTY else [("Hotel – Monachium", 220, "EUR"), ("Hotel – Linz", 160, "EUR")])
IN0, IN1 = tabela_kosztow(NO1 + 2, N_INNE, "Inne wydatki wg załączników – rodzaj (np. parking, wiza)", [])
note(kal, f"G{NO0}", "Zwrot najwyżej do limitu noclegu kraju za noce z rachunkiem (arkusz „Ryczałty”, kolumna S; §16 ust. 1).")
note(kal, f"G{IN0}", "Np. parking, opłaty drogowe, wiza, telefon, koszty leczenia (§19) – wg rachunków.")
# suma tabeli w PLN: "brak kursu", gdy w którejś pozycji nie ma kursu; "" przy 0
suma_tab = lambda a, b: f'IF(COUNTIF(F{a}:F{b},"brak kursu")>0,"brak kursu",IF(SUM(F{a}:F{b})=0,"",SUM(F{a}:F{b})))'

PH = IN1 + 2
hdr(kal, PH, "BCDEF", ["Podsumowanie (do druku delegacji)", "Kwota", "Waluta", "Kurs NBP", "Kwota (PLN)"], 30)
KOSZTY = ["Ryczałty za dojazdy", "Dojazdy udokumentowane", "Noclegi wg rachunków", "Noclegi – ryczałt",
          "Inne wydatki wg załączników"]
KO0 = PH + 1
KO = {}
RYCZ = {"Ryczałty za dojazdy": "Q", "Noclegi – ryczałt": "P"}   # kolumna sumy w arkuszu „Ryczałty”
TABELE = {"Noclegi wg rachunków": (NO0, NO1), "Inne wydatki wg załączników": (IN0, IN1)}
for i, l in enumerate(KOSZTY):
    r = KO0 + i
    KO[l] = r
    kal[f"B{r}"] = l
    kal[f"B{r}"].border = box
    out(kal[f"E{r}"], "0.0000##")
    out(kal[f"F{r}"], M2)
    if l in RYCZ or l in TABELE:
        # ryczałty z arkusza „Ryczałty” i sumy tabel – już w PLN
        out(kal[f"C{r}"], M2)
        out(kal[f"D{r}"])
        kal[f"D{r}"] = "PLN"
        kal[f"D{r}"].alignment = Alignment(horizontal="center")
        if l in RYCZ:
            F[f"Kalkulator!C{r}"] = f"='Ryczałty'!{RYCZ[l]}{RYS}"
            F[f"Kalkulator!F{r}"] = f"=IF(N(C{r})=0,\"\",C{r})"
            continue
        F[f"Kalkulator!C{r}"] = f"={suma_tab(*TABELE[l])}"
        if l == "Noclegi wg rachunków":
            # §16 ust. 1 i 3: zwrot w granicach limitu (arkusz Ryczałty, kolumna S), ponad limit tylko za zgodą pracodawcy
            lim = f"'Ryczałty'!$S${RYS}"
            F[f"Kalkulator!F{r}"] = (f'=LET(k,C{r},lim,{lim},'
                                     f'IF(AND(ISNUMBER(k),ISNUMBER(lim),{RY_ZGODA}<>"tak",k>lim),lim,k))')
            F[f"Kalkulator!G{r}"] = (f'=LET(k,C{r},lim,{lim},IF(AND(ISNUMBER(k),ISNUMBER(lim),k>lim),'
                                     f'IF({RY_ZGODA}="tak","Ponad limit "&FIXED(lim,2)&" zł – zgoda pracodawcy (§16 ust. 3)",'
                                     f'"Rachunki "&FIXED(k,2)&" zł – do zwrotu limit (§16 ust. 1); zgoda na więcej: arkusz Ryczałty I7"),""))')
            kal[f"G{r}"].font = Font(name=FONT, size=9, italic=True, color="C65911")
        else:
            F[f"Kalkulator!F{r}"] = f"=C{r}"
        continue
    inp(kal[f"C{r}"], None, M2)
    inp(kal[f"D{r}"], "PLN")
    kal[f"D{r}"].alignment = Alignment(horizontal="center")
    F[f"Kalkulator!E{r}"] = f'=IF(OR(N(C{r})=0,D{r}="",D{r}="PLN"),"",XLOOKUP(D{r},{KURS_W},{KURS_K},"brak kursu"))'
    F[f"Kalkulator!F{r}"] = f"={pln(f'C{r}', f'D{r}')}"
    if l == "Dojazdy udokumentowane":
        F[f"Kalkulator!F{r}"] = (f'=LET(d,{pln(f"C{r}", f"D{r}")},j,N({PRZ["JS"]}),'
                                 f'IF(AND(N(d)=0,j=0),"",IF(d="brak kursu",d,N(d)+j)))')
KO1 = KO0 + len(KOSZTY) - 1
note(kal, f"G{KO['Ryczałty za dojazdy']}", "Liczone automatycznie w arkuszu „Ryczałty” (dojazd z/do dworca, komunikacja miejscowa – §17).")
note(kal, f"G{KO['Dojazdy udokumentowane']}", "")
F[f"Kalkulator!G{KO['Dojazdy udokumentowane']}"] = (f'=IF(N({PRZ["JS"]})>0,"W tym jazdy na miejscu – kilometrówka: "&FIXED({PRZ["JS"]},2)&" zł (sekcja 3).",'
                                                   f'"Udokumentowane koszty dojazdów na miejscu – zamiast ryczałtu na komunikację miejscową.")')
note(kal, f"G{KO['Noclegi – ryczałt']}", "Liczone automatycznie w arkuszu „Ryczałty” (25% limitu noclegu za nocleg bez rachunku – §16 ust. 2).")
note(kal, f"G{KO['Inne wydatki wg załączników']}", "Suma tabeli „Inne wydatki wg załączników” powyżej.")
KT = KO1 + 1
kal[f"B{KT}"] = "OGÓŁEM do rozliczenia (PLN): diety + przejazdy + pozostałe koszty"
for c in "BCDEF":
    kal[f"{c}{KT}"].fill = fill_tot
    kal[f"{c}{KT}"].font = f_total
    kal[f"{c}{KT}"].border = box
F[f"Kalkulator!F{KT}"] = f"=Wyliczenia!M{RS}+SUM(J{PR0}:J{PR1})+SUM(F{KO0}:F{KO1})"
kal[f"F{KT}"].number_format = M2
KL = KT

# kontrola danych
F["Kalkulator!E1"] = (
    f'=IF(C{E0}="","Wybierz kraj w etapie 1",'
    # pusty etap między krajami: poprzedni kraj liczyłby się do powrotu, a kolejny drugi raz (podwójna dieta)
    f'IF(SUMPRODUCT((C{E0+1}:C{E1}<>"")*(C{E0}:C{E1-1}=""))>0,"Nie zostawiaj pustego etapu między krajami",'
    f'IF(SUMPRODUCT(--ISTEXT(D{E0}:D{RET}))+SUMPRODUCT(--ISTEXT(I{E0}:J{E1}))+ISTEXT({WYJ})+ISTEXT({POW})+ISTEXT({DKURS})+ISTEXT({DPOL})>0,'
    f'"Niepoprawna data (wpisz np. 14.09.2026 10:30) – zobacz czerwone pole",'
    f'IF(SUMPRODUCT((C{E0}:C{E1}<>"")*(D{E0}:D{E1}=""))>0,"Uzupełnij datę wjazdu w każdym etapie",'
    f'IF(SUMPRODUCT((C{E0+1}:C{E1}<>"")*(D{E0+1}:D{E1}<=D{E0}:D{E1-1}))>0,"Etapy muszą być w kolejności chronologicznej",'
    f'IF(D{RET}="","Uzupełnij datę powrotu przez granicę",'
    f'IF(D{RET}<=MAX(D{E0}:D{E1}),"Powrót przez granicę musi być po ostatnim wjeździe",'
    # posiłków jednego rodzaju nie może być więcej niż rozpoczętych dób pobytu w danym kraju
    f'IF(SUM((IFERROR(--Wyliczenia!Q{R0}:S{R1},0)>IFERROR(ROUNDUP(Wyliczenia!I{R0}:I{R1},0),1E9))*1)>0,"Więcej posiłków niż dni pobytu w kraju – sprawdź śniadania, obiady i kolacje",'
    f'IF(SUM((IFERROR(--Wyliczenia!U{R0}:U{R1},0)>IFERROR(ROUNDUP(Wyliczenia!I{R0}:I{R1},0),1E9))*1)>0,"Więcej dób w szpitalu niż dni pobytu w kraju – sprawdź kolumnę „Doby w szpitalu”",'
    f'IF(SUM((IFERROR(--\'Ryczałty\'!I{RY0}:I{RY1},0)>IFERROR(--\'Ryczałty\'!H{RY0}:H{RY1},0))*1)>0,"Więcej noclegów bez rachunku niż nocy w miejscowości – arkusz Ryczałty",'
    # noclegi wg rachunków bez żadnej nocy z rachunkiem (limit = 0)
    f'IF(AND(SUM(C{NO0}:C{NO1})>0,SUM(\'Ryczałty\'!R{RY0}:R{RY1})=0),"Noclegi wg rachunków, a brak nocy z rachunkiem – sprawdź daty I–J etapów i noclegi bez rachunku (arkusz Ryczałty)",'
    + "".join(f'IF({w_},"{k_}",' for w_, k_ in PRZ["E1"] + [(f'AND({KMON}="tak",{PRZ["KM_SUM"]}>0,{RY_AUTO}<>"tak")',
                                "Kilometrówka, a w arkuszu Ryczałty „podróż samochodem” = nie – zmień na „tak” (§17 ust. 4)")]) +
    f'IF({DKURS}="","Uzupełnij datę przedłożenia rachunku",'
    # kurs ręczny bez daty notowania lub nr tabeli (Raport drukuje oba)
    f'IF(SUMPRODUCT(({KRF}<>"")*((({KRG}="")+({KRH}=""))>0))>0,"Kurs ręczny: uzupełnij datę notowania i nr tabeli (arkusz Kursy NBP)",'
    f'IF(COUNTIF(Wyliczenia!M{R0}:M{R1},"brak kursu")>0,"Brak kursu NBP – sprawdź datę przedłożenia rachunku i internet albo wpisz kurs ręcznie (arkusz Kursy NBP)","OK"))))))))))))))'
    + ")" * len(PRZ["E1"] + [0]))
kontrola_e1_kolory(kal)

dv(kal, '"ostatni dzień roboczy przed datą przedłożenia,w dniu daty kursu"', TRYB)
WAL_LIST = '"' + ",".join(["PLN"] + WALUTY) + '"'
KDOJ = KO["Dojazdy udokumentowane"]
dv(kal, WAL_LIST, f"I{PR0}:I{PR1} D{NO0}:D{NO1} D{IN0}:D{IN1} D{KDOJ}")
vk = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    showErrorMessage=True, error="Wpisz kwotę ≥ 0.")
kal.add_data_validation(vk)
vk.add(f"H{PR0}:H{PR1}")
vk.add(f"C{NO0}:C{NO1}")
vk.add(f"C{IN0}:C{IN1}")
vk.add(f"C{KDOJ}")
dv(kal, f"={KR_A}", f"C{E0}:C{E1}", "Wybierz kraj – waluta i stawka diety ustawią się automatycznie.")
v = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                   showErrorMessage=True, error="Wpisz liczbę całkowitą ≥ 0.")
kal.add_data_validation(v)
v.add(f"E{E0}:G{E1}")
v.add(f"K{E0}:K{E1}")
vn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    showErrorMessage=True, error="Wpisz kwotę ≥ 0 w walucie diety kraju.")
kal.add_data_validation(vn)
vn.add(f"L{E0}:L{E1}")
vd = DataValidation(type="decimal", operator="between", formula1="36526", formula2="73051", allow_blank=True,
                    showErrorMessage=True, errorTitle="Niepoprawna data",
                    error="Wpisz datę (i godzinę), np. 14.09.2026 10:30.")
kal.add_data_validation(vd)
for ref in (f"D{E0}:D{RET}", f"I{E0}:J{E1}", WYJ, POW, DKURS, DPOL):
    vd.add(ref)

kal[f"D{E0}"].comment = Comment("Podróż lądowa: chwila przekroczenia granicy.\nSamolot: start z ostatniego lotniska w kraju (§12).\nKolejny etap: wjazd do kolejnego kraju.", "Kalkulator")
kal[f"D{RET}"].comment = Comment("Podróż lądowa: przekroczenie granicy w drodze powrotnej.\nSamolot: lądowanie na pierwszym lotnisku w kraju.", "Kalkulator")
# kafelki z wynikiem (wiersze 1–2, kolumny I:N)
# do wypłaty: dieta + ryczałty (wydatki bez rachunków, pokryte z własnych pieniędzy);
# pozostałe wydatki (wg rachunków) serwisant pokrywa z zaliczki na wydatki (poza kalkulatorem)
RYC_PLN = f"SUM(F{KO['Ryczałty za dojazdy']},F{KO['Noclegi – ryczałt']})"
WC, WB = f"Wyliczenia!C{V0+2}:C{VL}", f"Wyliczenia!B{V0+2}:B{VL}"
KAFLE = [("I", "J", f'="Do wypłaty – dieta"&IF($E$1<>"OK","",IFERROR(" ("&TEXTJOIN(" + ",TRUE,FILTER(FIXED({WC},2)&" "&{WB},{WC}<>0))&")",""))'
          f'&IF({RYC_PLN}>0," + ryczałty","")',
          f"=Wyliczenia!M{RS}+{RYC_PLN}"),
         ("K", "L", '="Wydatki (z zaliczki na wydatki)"', f"=F{KT}-Wyliczenia!M{RS}-{RYC_PLN}"),
         ("M", "N", '="Ogółem do rozliczenia"', f"=F{KT}")]
kafelki(kal, F, KAFLE)

# --- pola wymagane (pomarańczowa ramka) i legenda kolorów ---
for ref in (f"{DKURS}:{chr(ord(DKURS[0]) + 1)}{DKURS[1:]}", f"C{E0}", f"D{E0}", f"D{RET}"):
    wymagane(kal, ref)
# data wjazdu w kolejnych etapach jest wymagana dopiero po wybraniu kraju
kal.conditional_formatting.add(f"D{E0+1}:D{E1}", FormulaRule(formula=[f'$C{E0+1}<>""'], border=Border(left=o_t, right=o_t, top=o_t, bottom=o_t)))
legenda(kal)

# --- podświetlenie komórek z błędem (czerwone; reguły dodane przed wyszarzaniem, więc mają pierwszeństwo) ---
nast = f'IF(AND($C{E0+1}<>"",$D{E0+1}<>""),$D{E0+1},$D${RET})'   # wjazd do kolejnego kraju albo powrót przez granicę
blad(kal, f"C{E0}", f'$C{E0}=""')
blad(kal, f"C{E0+1}:C{E1-1}", f'AND($C{E0+1}="",COUNTIF($C{E0+2}:$C${E1},"?*")>0)')   # pusty etap między krajami
blad(kal, f"D{E0}:D{RET}", f'ISTEXT($D{E0})')
blad(kal, f"I{E0}:J{E1}", f'ISTEXT(I{E0})')
for a in (WYJ, POW, DKURS):
    blad(kal, f"{a}:{chr(ord(a[0]) + 1)}{a[1:]}", f'ISTEXT(${a[0]}${a[1:]})')
blad(kal, f"{DPOL}:G{DPOL[1:]}", f'ISTEXT(${DPOL[0]}${DPOL[1:]})')
blad(kal, f"E{E0}:G{E1}", f'AND($C{E0}<>"",N(INDEX(Wyliczenia!Q${R0}:Q${R1},Wyliczenia!$P{R0}))>IFERROR(ROUNDUP(INDEX(Wyliczenia!$I${R0}:$I${R1},Wyliczenia!$P{R0}),0),1E9))')   # więcej posiłków niż dób (w grupie etapów z tym samym krajem)
blad(kal, f"K{E0}:K{E1}", f'AND($C{E0}<>"",N(INDEX(Wyliczenia!U${R0}:U${R1},Wyliczenia!$P{R0}))>IFERROR(ROUNDUP(INDEX(Wyliczenia!$I${R0}:$I${R1},Wyliczenia!$P{R0}),0),1E9))')   # więcej dób w szpitalu niż dób pobytu
blad(kal, f"C{NO0}:D{NO1}", f"AND(N($C{NO0})>0,SUM('Ryczałty'!$R${RY0}:$R${RY1})=0)")   # rachunki bez nocy z rachunkiem
blad(kal, f"D{E0}:D{E1}", f'AND($C{E0}<>"",$D{E0}="")')
blad(kal, f"D{E0+1}:D{E1}", f'AND($C{E0+1}<>"",$D{E0+1}<>"",$D{E0+1}<=$D{E0})')
blad(kal, f"D{RET}", f'AND($C${E0}<>"",OR($D${RET}="",$D${RET}<=MAX($D${E0}:$D${E1})))')
blad(kal, f"{DKURS}:{chr(ord(DKURS[0]) + 1)}{DKURS[1:]}", f'${DKURS[0]}${DKURS[1:]}=""')
blad(kal, f"{WYJ}:{chr(ord(WYJ[0]) + 1)}{WYJ[1:]}", f'AND(${WYJ[0]}${WYJ[1:]}<>"",$D${E0}<>"",${WYJ[0]}${WYJ[1:]}>$D${E0})')
blad(kal, f"{POW}:{chr(ord(POW[0]) + 1)}{POW[1:]}", f'AND(${POW[0]}${POW[1:]}<>"",$D${RET}<>"",${POW[0]}${POW[1:]}<$D${RET})')
blad(kal, f"I{E0}:I{E1}", f'AND($I{E0}<>"",$D{E0}<>"",OR($I{E0}<$D{E0},$I{E0}>{nast}))')
blad(kal, f"J{E0}:J{E1}", f'AND($J{E0}<>"",OR($J{E0}<IF($I{E0}<>"",$I{E0},$D{E0}),$J{E0}>{nast}))')
blad(kal, f"I{PR0}:I{PR1}", f'$J{PR0}="brak kursu"')
for rng_, w_ in PRZ["podsw"]:
    blad(kal, rng_, w_)
blad(ryc, "I5", f'AND(Kalkulator!{KMON}="tak",SUM(Kalkulator!$G${PR0}:$G${PR1},Kalkulator!$G${JM0}:$G${JM1})>0,$I$5<>"tak")')
blad(kal, f"D{KO0}:D{KO1}", f'$F{KO0}="brak kursu"')
blad(kal, f"D{NO0}:D{IN1}", f'$F{NO0}="brak kursu"')

# wyszarzanie nieużywanych etapów: wiersz uaktywnia się po wybraniu kraju w poprzednim
kal.conditional_formatting.add(f"B{E0+1}:C{E1}", FormulaRule(formula=[f'$C{E0}=""'], fill=p_off, font=f_off))
kal.conditional_formatting.add(f"D{E0}:L{E1}", FormulaRule(formula=[f'$C{E0}=""'], fill=p_off, font=f_off))
for rng_, cf_ in PRZ["cf"]:   # kilometrówka wyłączona; odcinki do nieużywanych etapów
    kal.conditional_formatting.add(rng_, cf_)
kal.freeze_panes = "A4"
kal.page_setup.orientation = "landscape"
kal.page_setup.fitToWidth = 1
kal.page_setup.fitToHeight = 0
kal.sheet_properties.pageSetUpPr.fitToPage = True
kal.print_area = f"A1:N{KL}"

# ---------------- Raport (wydruk) ----------------
rap.column_dimensions["A"].width = 2
for c, w in zip("BCDEFGHIJK", [18, 15.5, 15.5, 19, 9, 8.5, 10.5, 10.5, 10.5, 7]):
    rap.column_dimensions[c].width = w
DTR = "dd.mm.yyyy hh:mm"
f_rt = Font(name=FONT, size=14, bold=True)
f_rl = Font(name=FONT, size=10, bold=True)
f_rv = Font(name=FONT, size=10)
f_rs = Font(name=FONT, size=10, bold=True)
line = Border(bottom=Side(style="thin", color="D9D9D9"))
fill_rs = PatternFill("solid", start_color="F2F2F2")


def r_sec(row, text):
    rap.merge_cells(f"B{row}:K{row}")
    rap[f"B{row}"] = text
    rap[f"B{row}"].font = f_rs
    rap[f"B{row}"].fill = fill_rs
    rap[f"B{row}"].alignment = Alignment(horizontal="center", vertical="center")
    rap.row_dimensions[row].height = 22


def r_kv(row, label, formula, fmt=None, bold=False):
    rap.merge_cells(f"B{row}:D{row}")
    rap.merge_cells(f"E{row}:K{row}")
    rap[f"B{row}"] = label
    rap[f"B{row}"].font = f_rl
    rap[f"E{row}"].font = f_rl if bold else f_rv
    rap[f"E{row}"].alignment = Alignment(horizontal="right", vertical="center")
    if fmt:
        rap[f"E{row}"].number_format = fmt
    for c in "BCDEFGHIJK":
        rap[f"{c}{row}"].border = line
    rap.row_dimensions[row].height = 20
    F[f"Raport!E{row}"] = formula


rap.merge_cells("B2:K2")
rap["B2"] = "Rozliczenie diety z tytułu zagranicznej podróży służbowej"
rap["B2"].font = f_rt
rap.merge_cells("B3:K3")
rap["B3"] = "wg rozporządzenia MPiPS z 29.01.2013 (t.j. Dz.U. 2023 poz. 2190) · kursy średnie NBP (tabela A)"
rap["B3"].font = f_sub
rap.merge_cells("B4:K4")
rap["B4"].font = Font(name=FONT, size=10, bold=True, color="C00000")
F["Raport!B4"] = '=IF(Kalkulator!E1="OK","","UWAGA: "&Kalkulator!E1)'

kraje_rng = f"Kalkulator!C{E0}:C{E1}"
start, koniec = f"Kalkulator!D{E0}", f"Kalkulator!D{RET}"
r_sec(6, "Dane podróży")
r_kv(7, "Pracownik:", f'=IF(Kalkulator!{PRAC}="","",Kalkulator!{PRAC})')
r_kv(8, "Cel podróży:", f'=IF(Kalkulator!{CEL}="","",Kalkulator!{CEL})')
r_kv(9, "Kraj docelowy:", f'=IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER({kraje_rng},{kraje_rng}<>""))),"")')
r_kv(10, "Data i godzina rozpoczęcia:", f'=IF({start}="","",{start})', DTR)
r_kv(11, "Data i godzina zakończenia:", f'=IF({koniec}="","",{koniec})', DTR)
r_kv(12, "Czas podróży:", (
    f'=IF(OR({start}="",{koniec}=""),"",LET(m,ROUND(({czas_pl(start, koniec)})*1440,0),d,INT(m/1440),'
    f'h,INT(MOD(m,1440)/60),mi,MOD(m,60),d&IF(d=1," dzień "," dni ")&h&" godz. "&mi&" min"))'))

r_sec(14, "Diety")
RH = 15
for c, l in zip("BCDEFGHIJK", ["Kraj", "Od", "Do", "Czas pobytu", "Dieta za dobę", "Liczba diet",
                                "Wysokość diet", "Potrącenia", "Należna dieta", "Waluta"]):
    x = rap[f"{c}{RH}"]
    x.value = l
    x.font = Font(name=FONT, size=8, bold=True)
    x.alignment = wrap_c
    x.border = Border(bottom=Side(style="thin", color="808080"))
rap.row_dimensions[RH].height = 30
for i in range(ETAPY):
    r = RH + 1 + i
    # i-ty etap główny (kontynuacje pobytu w tym samym kraju są w nim wliczone); 0 = brak
    nr_ = f'IFERROR(SMALL(IF(ISNUMBER(Wyliczenia!$T${R0}:$T${R1}),ROW(Wyliczenia!$T${R0}:$T${R1})-{R0-1}),{i+1}),0)'
    kol = lambda c_: f"INDEX(Wyliczenia!${c_}${R0}:${c_}${R1},nr)"
    cols = {"B": ("C", None), "C": ("F", DTR), "D": ("G", DTR), "F": ("E", "#,##0.00"),
            "G": ("I", "0.0000"), "J": ("K", "#,##0.00"), "K": ("D", None)}
    for c, (sc, fmt_) in cols.items():
        F[f"Raport!{c}{r}"] = f'=LET(nr,{nr_},IF(nr=0,"",{kol(sc)}))'
        if fmt_:
            rap[f"{c}{r}"].number_format = fmt_
    # czas pobytu w dniach i godzinach (minuty tylko, gdy niezerowe)
    F[f"Raport!E{r}"] = (f'=LET(nr,{nr_},IF(nr=0,"",LET(m,ROUND({kol("H")}*60,0),d,INT(m/1440),'
                         f'h,INT(MOD(m,1440)/60),mi,MOD(m,60),d&IF(d=1," dzień "," dni ")&h&" godz."&IF(mi>0," "&mi&" min",""))))')
    F[f"Raport!H{r}"] = f'=LET(nr,{nr_},IF(nr=0,"",ROUND({kol("E")}*{kol("I")},2)))'
    F[f"Raport!I{r}"] = f'=LET(nr,{nr_},IF(nr=0,"",{kol("J")}))'
    rap[f"H{r}"].number_format = rap[f"I{r}"].number_format = "#,##0.00"
    for c in "BCDEFGHIJK":
        rap[f"{c}{r}"].font = Font(name=FONT, size=9, bold=(c == "J"))
        rap[f"{c}{r}"].border = line
        rap[f"{c}{r}"].alignment = Alignment(horizontal="left" if c == "B" else "center", vertical="center")
    rap.row_dimensions[r].height = 18

# podsumowanie wg walut (arkusz „Wyliczenia”, sekcja 2)
VW = f"Wyliczenia!$B${V0+2}:$B${VL}"
VK = f"Wyliczenia!$C${V0+2}:$C${VL}"
VR = f"Wyliczenia!$D${V0+2}:$D${VL}"
RK = RH + ETAPY + 2
r_sec(RK, "Koszty podróży")
r_kv(RK + 1, "Należne diety w walucie:", f'=IFERROR(TEXTJOIN("; ",TRUE,FILTER(FIXED({VK},2)&" "&{VW},{VK}<>0)),"")')
r_kv(RK + 2, "Kurs średni NBP:", (
    f'=IFERROR(TEXTJOIN("; ",TRUE,FILTER(LET(w,{VW},k,{VR},'
    f'd,XLOOKUP(w,{KURS_W},\'Kursy NBP\'!$D${KRS0}:$D${KRS1}),n,XLOOKUP(w,{KURS_W},\'Kursy NBP\'!$E${KRS0}:$E${KRS1}),'
    f'"1 "&w&" = "&IF(ISNUMBER(k),FIXED(k,IF(k<0.1,6,4),TRUE),"brak kursu")&" PLN (tab. "&n&" z "&{dmy("d")}&")"),{VK}<>0)),"")'))
r_kv(RK + 3, "Koszt całkowity w PLN:", f"=Wyliczenia!M{RS}", '#,##0.00 "PLN"', bold=True)
rap[f"B{RK+3}"].font = Font(name=FONT, size=11, bold=True)
r_kv(RK + 4, "", f'=IF(Kalkulator!{KMON}<>"tak","",LET(km_,SUM(Kalkulator!G{PR0}:G{PR1},Kalkulator!G{JM0}:G{JM1}),FIXED(km_,IF(km_=INT(km_),0,1)))&" km – "'
                 f'&FIXED(SUMIFS(Kalkulator!J{PR0}:J{PR1},Kalkulator!G{PR0}:G{PR1},">0")+N(Kalkulator!{PRZ["JS"]}),2)&" zł (w kosztach przejazdu i dojazdów)")')
F[f"Raport!B{RK+4}"] = f'=IF(Kalkulator!{KMON}<>"tak","","Kilometrówka:")'
rap[f"E{RK+3}"].font = Font(name=FONT, size=11, bold=True)

RP = RK + 6
rap.merge_cells(f"B{RP}:K{RP}")
F[f"Raport!B{RP}"] = (f'="Kurs NBP z "&IF(Kalkulator!{TRYB}="w dniu daty kursu","dnia ","ostatniego dnia roboczego przed dniem ")'
                      f'&IF(Kalkulator!{DKURS}="","-",{dmy("Kalkulator!" + DKURS)})&". Dieta liczona wg §13–15 rozporządzenia, osobno dla każdego kraju."')
rap[f"B{RP}"].font = f_note
rap.merge_cells(f"B{RP+1}:K{RP+1}")
F[f"Raport!B{RP+1}"] = f'="Data sporządzenia: "&{dmy("TODAY()")}'
rap[f"B{RP+1}"].font = f_note

rap.print_area = f"A1:K{RP+1}"
rap.page_setup.paperSize = rap.PAPERSIZE_A4
rap.page_setup.orientation = "portrait"
rap.page_setup.fitToWidth = 1
rap.page_setup.fitToHeight = 1
rap.sheet_properties.pageSetUpPr.fitToPage = True
rap.print_options.horizontalCentered = True
rap.page_margins.left = rap.page_margins.right = 0.5
rap.page_margins.top = rap.page_margins.bottom = 0.6

# ---------------- Delegacja (druk: polecenie wyjazdu służbowego + rachunek kosztów podróży) ----------------
K = lambda a: f"Kalkulator!${a[0]}${a[1:]}"
START = f'IF({K(WYJ)}="",Kalkulator!$D${E0},{K(WYJ)})'
KONIEC = f'IF({K(POW)}="",Kalkulator!$D${RET},{K(POW)})'
druk_delegacji(dele, F, dict(
    pole=K, pola=dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, SROD=SROD, ZAL=ZAL, TERM=TERM, DOW=DOW, DPRZED=DKURS),
    uwaga=(
        f'=IF(Kalkulator!E1<>"OK","UWAGA: "&Kalkulator!E1,'
        f'IF(AND({K(WYJ)}<>"",{K(WYJ)}>Kalkulator!$D${E0}),"UWAGA: wyjazd z miejscowości jest po przekroczeniu granicy",'
        f'IF(AND({K(POW)}<>"",{K(POW)}<Kalkulator!$D${RET}),"UWAGA: powrót do miejscowości jest przed przekroczeniem granicy",'
        f'IF(COUNTIF(Kalkulator!$J${PR0}:$J${PR1},"brak kursu")+COUNTIF(Kalkulator!$F${KO0}:$F${KO1},"brak kursu")>0,'
        f'"UWAGA: brak kursu NBP dla waluty kosztu – sprawdź datę przedłożenia rachunku",'
        f'IF(SUMPRODUCT((Kalkulator!$I${E0}:$I${E1}<>"")*(Kalkulator!$I${E0}:$I${E1}<Kalkulator!$D${E0}:$D${E1}))'
        f'+SUMPRODUCT((Kalkulator!$J${E0}:$J${E1}<>"")*((Kalkulator!$J${E0}:$J${E1}<IF(Kalkulator!$I${E0}:$I${E1}<>"",Kalkulator!$I${E0}:$I${E1},Kalkulator!$D${E0}:$D${E1}))'
        f'+(Kalkulator!$J${E0}:$J${E1}>IF(Kalkulator!$C${E0+1}:$C${RET}<>"",Kalkulator!$D${E0+1}:$D${RET},Kalkulator!$D${RET}))))>0,'
        f'"UWAGA: godziny przyjazdu/wyjazdu z miejscowości nie zgadzają się z przekroczeniami granic – zobacz czerwone pola w Kalkulatorze","")))))'),
    MIEJSCA=f'IF(Kalkulator!$H${E0}:$H${E1}<>"",Kalkulator!$H${E0}:$H${E1},Kalkulator!$C${E0}:$C${E1})',
    AKTYWNE=f'Kalkulator!$C${E0}:$C${E1}<>""',
    N_ET=f'COUNTIF(Kalkulator!$C${E0}:$C${E1},"?*")',
    DOM=f'IF({K(MIEJ)}="","Polska",{K(MIEJ)})', START=START, KONIEC=KONIEC,
    # przyjazd do miejscowości (puste = wjazd do kraju); wyjazd z niej (puste = wjazd do kolejnego kraju / powrót przez granicę)
    PRZYJ=f'IF(Kalkulator!$I${E0}:$I${E1}="",Kalkulator!$D${E0}:$D${E1},Kalkulator!$I${E0}:$I${E1})',
    WYJAZ=(f'IF(Kalkulator!$J${E0}:$J${E1}="",IF(Kalkulator!$C${E0+1}:$C${RET}<>"",Kalkulator!$D${E0+1}:$D${RET},'
           f'Kalkulator!$D${RET}),Kalkulator!$J${E0}:$J${E1})'),
    SRODKI=PRZ["SRODKI"], KOSZTY_PRZ=PRZ["KOSZTY"], POWROT_IDX=ETAPY + 1,
    DIETA=f"Wyliczenia!M{RS}", KOSZTY={poz: f"Kalkulator!F{KO[poz]}" for poz in DRUK_POZYCJE}))

# ---------------- Instrukcja ----------------
ins.column_dimensions["A"].width = 2
ins.column_dimensions["B"].width = 120
txt = [
    ("Jak korzystać z kalkulatora diety zagranicznej", f_title),
    (f"Wersja {WERSJA} z {WERSJA_DATA}: kilometrówka (opcja, stawki w arkuszu „Parametry”) i nowy układ – przejazdy w sekcji 3, wyliczenia diety w arkuszu „Wyliczenia”; zmiana czasu letni/zimowy w czasie podróży; należność na wyżywienie od strony zagranicznej (§14 ust. 4); do 8 etapów; tabele noclegów wg rachunków i innych wydatków; pobyt w szpitalu (25% diety, §15); limit noclegów wg rachunków (§16 ust. 1 i 3); kilka miejscowości w jednym kraju liczone jako jeden pobyt; ryczałty liczone automatycznie (arkusz „Ryczałty”); kurs ręczny awaryjny; kontrola pustych etapów, posiłków i dat; druk delegacji (polecenie wyjazdu + rachunek kosztów), "
     "koszty przejazdów, noclegów i ryczałtów, kafelki z wynikiem, oznaczenie pól wymaganych i błędów, ochrona arkuszy.", f_sub),
    ("", None),
    ("1. Arkusz „Kalkulator” – wypełniaj tylko żółte pola z niebieskim tekstem: sekcja 1 dane podróży, sekcja 2 etapy, sekcja 3 przejazdy, sekcja 4 pozostałe koszty.", None),
    ("    Wyliczenie diety etapami i według walut jest w arkuszu „Wyliczenia” (tylko do podglądu).", None),
    ("2. Sekcja 2: każdy kraj to osobny etap. Wpisz chwilę przekroczenia granicy (samolot: start z ostatniego lotniska w kraju), np. 14.09.2026 10:30.", None),
    ("    Etap kończy się wjazdem do kolejnego kraju. W wierszu „Powrót” wpisz przekroczenie granicy PL (samolot: lądowanie w kraju).", None),
    ("    Kilka miejscowości (noclegów) w jednym kraju: wpisz je jako kolejne etapy z tym samym krajem, w kolumnie „Wjazd” – chwila wyjazdu do tej miejscowości.", None),
    ("    Takie etapy łączą się w jeden pobyt – dieta liczona jest raz, od pierwszego wjazdu do wyjazdu z kraju, z posiłkami ze wszystkich tych etapów.", None),
    ("    Pobyt w szpitalu lub innym zakładzie leczniczym: wpisz liczbę dób w kolumnie „Doby w szpitalu” – za każdą przysługuje 25% diety (§15).", None),
    ("    Pieniądze na wyżywienie otrzymane od strony zagranicznej (np. od klienta): wpisz kwotę w walucie diety kraju w kolumnie „Należność na wyżywienie” –", None),
    ("    dieta jest o nią mniejsza, a gdy kwota jest równa diecie lub wyższa, dieta nie przysługuje (§14 ust. 4).", None),
    ("    Daty i godziny wpisuj czasem polskim. Zmiana czasu (ostatnia niedziela marca i października) jest uwzględniana: 25.10.2026 0:00–12:00 = 13 h.", None),
    ("3. Waluta i stawka diety ustawiają się automatycznie po wybraniu kraju (arkusz „Kraje”).", None),
    ("4. Kursy średnie NBP pobierają się automatycznie z api.nbp.pl (arkusz „Kursy NBP”). Wymagany internet i Excel z Microsoft 365 lub Excel 2024 na Windows.", None),
    ("    Plik pobrany z internetu otwiera się w Widoku chronionym – kliknij „Włącz edytowanie” (i „Włącz zawartość”, jeśli Excel zapyta), inaczej kursy się nie pobiorą.", None),
    ("    Jeśli kursy się nie odświeżyły: Ctrl+Alt+F9.", None),
    ("    Gdy kursy nie pobierają się wcale (np. sieć firmowa blokuje api.nbp.pl): w arkuszu „Kursy NBP” wpisz kurs ręczny z datą notowania i nr tabeli (kolumny F–H) – zastąpi kurs z NBP.", None),
    ("5. „Kontrola danych” (góra arkusza) pokazuje OK albo opis błędu w danych. Kafelki obok pokazują kwotę do wypłaty (dieta i ryczałty), wydatki wg rachunków pokrywane z zaliczki na wydatki i ogółem do rozliczenia.", None),
    ("    Arkusze są chronione bez hasła – można wpisywać tylko w żółte pola. Żeby zmienić coś innego: Recenzja → Nie chroń arkusza.", None),
    ("6. Wydruk: przejdź do arkusza „Raport” i naciśnij Ctrl+P (albo Plik → Eksportuj → PDF). Raport mieści się na jednej stronie A4.", None),
    ("7. Druk delegacji: arkusz „Delegacja” (polecenie wyjazdu + rachunek kosztów podróży, 2 strony A4) wypełnia się sam z Kalkulatora.", None),
    ("    Godziny przyjazdu do miejscowości i wyjazdu z niej: kolumny I–J etapów. Koszty przejazdu: sekcja 3 – jeden wiersz na odcinek trasy (ostatni = powrót); noclegi wg rachunków i inne wydatki: tabele w sekcji 4 – każdy rachunek w osobnym wierszu (kwoty w walucie przeliczają się po kursie NBP).", None),
    ("    Dodatkowe dane (nr polecenia, stanowisko, miejscowość wyjazdu, środki lokomocji, zaliczka) – sekcja 1 Kalkulatora; miejscowości – kolumna H etapów.", None),
    ("8. Ryczałty: arkusz „Ryczałty” liczy je sam i przenosi do sekcji 4 Kalkulatora. Ustaw, czy podróż była samochodem (wtedy ryczałty za dojazdy nie przysługują),", None),
    ("    i dla każdej miejscowości wpisz liczbę noclegów bez rachunku (25% limitu noclegu, §16 ust. 2) oraz dojazd z/do dworca lub lotniska (1 dieta, w jedną stronę 50%, §17 ust. 1–2).", None),
    ("    Komunikacja miejscowa: 10% diety za każdą rozpoczętą dobę pobytu w kraju (§17 ust. 3).", None),
    ("9. Noclegi wg rachunków (tabela w sekcji 4): zwrot w granicach limitu noclegu kraju za noce bez ryczałtu (§16 ust. 1). Gdy rachunki przekraczają limit, do zwrotu jest limit,", None),
    ("    chyba że w arkuszu „Ryczałty” (I7) zaznaczysz zgodę pracodawcy na wyższy koszt (§16 ust. 3). Informacja pojawia się obok kwoty w podsumowaniu sekcji 4.", None),
    ("10. Kilometrówka (opcja – zwykle wyłączona): przejazd samochodem, motocyklem lub motorowerem niebędącym własnością pracodawcy. W sekcji 3 ustaw „Kilometrówka” na „tak”,", None),
    ("    przy odcinku wybierz pojazd i wpisz km – koszt = km × stawka za 1 km (arkusz „Parametry”, stawki maksymalne z rozporządzenia, do zmiany). Jazdy na miejscu (np. hotel – klient)", None),
    ("    wpisz w tabeli „Jazdy na miejscu” – trafiają do „Dojazdy udokumentowane”. Na druku przy środku lokomocji pojawia się liczba km i stawka. Przy kilometrówce ustaw w arkuszu", None),
    ("    „Ryczałty” podróż samochodem = „tak” (ryczałty za dojazdy nie przysługują, §17 ust. 4).", None),
    ("", None),
    ("Zasady obliczeń (rozporządzenie MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190)", f_bold),
    ("• Czas (§12): od przekroczenia granicy w drodze za granicę do przekroczenia jej w drodze powrotnej (samolot: start–lądowanie).", None),
    ("• Dieta (§13): za każdą pełną dobę 100%; niepełna doba: do 8 h – 1/3, 8–12 h – 50%, ponad 12 h – 100%. Liczona osobno dla każdego kraju (kolejne etapy z tym samym krajem – łącznie).", None),
    ("• Posiłki (§14): śniadanie –15%, obiad –30%, kolacja –30% diety.", None),
    ("• Szpital (§15): za każdą dobę pobytu w szpitalu lub innym zakładzie leczniczym 25% diety.", None),
    ("• Należność na wyżywienie od strony zagranicznej (§14 ust. 4): pomniejsza dietę, dieta nie spada poniżej zera.", None),
    ("• Kurs: średni kurs NBP (tabela A) – z ostatniego dnia roboczego przed datą przedłożenia rachunku albo z dnia tej daty (§20); przy dniu wolnym brany jest ostatni wcześniejszy kurs.", None),
    ("", None),
    ("Aktualizacja stawek: diety – arkusz „Kraje”, procenty za posiłki – arkusz „Parametry”.", f_bold),
    ("", None),
    ("Licencja MIT · Copyright (c) 2026 Krystian Rutkowski. Wolno używać, kopiować, zmieniać i rozpowszechniać, "
     "także komercyjnie, z zachowaniem tej informacji. Oprogramowanie dostarczane „tak jak jest”, bez żadnej gwarancji.", f_sub),
]
for i, (t, fnt) in enumerate(txt, start=1):
    ins[f"B{i}"] = t
    ins[f"B{i}"].font = fnt or f_norm

odblokuj_scalenia(wb)
wb._sheets = [kal, ryc, dele, rap, wyl, ins, kur, kra, par]
wb.active = 0
wb.save(OUT)
json.dump(F, open(os.path.join(HERE, "formulas.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
json.dump({"KRS0": KRS0, "KRS1": KRS1, "E0": E0, "RET": RET, "PR0": PR0, "PR1": PR1, "JM0": JM0, "KO0": KO0, "KT": KT,
           "NO0": NO0, "IN0": IN0, "ETAPY": ETAPY,
           "WYL": "Wyliczenia", "R0": R0, "RS": RS, "V0": V0, "VL": VL,   # wiersze w arkuszu „Wyliczenia”
           # pola wejściowe wg nazw – przenies_dane.ps1 kopiuje je też ze starszego układu (build/layout_<wersja>.json)
           "POLA": {**dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, MIEJ=MIEJ, SROD=SROD, WYJ=WYJ, POW=POW,
                           DKURS=DKURS, TRYB=TRYB, ZAL=ZAL, TERM=TERM, DOW=DOW),
                    "ETAPY": f"C{E0}:J{E1}", "SZPITAL": f"K{E0}:K{E1}", "NALEZ": f"L{E0}:L{E1}", "RET_D": f"D{RET}",
                    "KM_ON": KMON.replace("$", ""), "PRZ_SROD": f"E{PR0}:E{PR1-1}", "PRZ_POJKM": f"F{PR0}:G{PR1-1}", "PRZ_KW": f"H{PR0}:I{PR1-1}",
                    "PRZ_RET_SROD": f"E{PR1}", "PRZ_RET_POJKM": f"F{PR1}:G{PR1}", "PRZ_RET_KW": f"H{PR1}:I{PR1}",
                    "JAZDY_OPIS": f"C{JM0}:C{JM1}", "JAZDY_POJKM": f"F{JM0}:G{JM1}", "KM_STAWKI": KM_S.replace("$", ""),
                    "DOJ": f"C{KDOJ}:D{KDOJ}",
                    "NOC_OPIS": f"B{NO0}:B{NO1}", "NOC": f"C{NO0}:D{NO1}", "INNE_OPIS": f"B{IN0}:B{IN1}", "INNE": f"C{IN0}:D{IN1}",
                    "RY_SET": "Ryczałty!I5:I7", "RY_NOC": f"Ryczałty!I{RY0}:I{RY1}", "RY_DOJ": f"Ryczałty!K{RY0}:K{RY1}",
                    "KURS_R": f"Kursy NBP!F{KRS0}:H{KRS1}"},
           **{k: v for k, v in dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, MIEJ=MIEJ, SROD=SROD, WYJ=WYJ,
                                    POW=POW, DKURS=DKURS, TRYB=TRYB, ZAL=ZAL, TERM=TERM, DOW=DOW).items()}},
          open(os.path.join(HERE, "layout.json"), "w", encoding="utf-8"), indent=0)
print("ok", len(F), "formulas; R0", R0, "RS", RS, "V0", V0, "VL", VL)
