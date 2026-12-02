"""Kalkulator diety krajowej (§ 7 rozporządzenia MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190) z drukiem delegacji.
Budowa jak w build.py: openpyxl zapisuje strukturę → .xlsx, formuły trafiają do formulas_krajowa.json,
a apply.ps1 -Formuly formulas_krajowa.json wpisuje je przez Excel (Formula2)."""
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
OUT = ARGS[0] if ARGS else os.path.join(HERE, "..", "Kalkulator_delegacji_krajowej.xlsx")
WERSJA, WERSJA_DATA = "2.0", "02.12.2026"
DIETA_ZL = 45   # § 7 ust. 1 (od 01.01.2023)
F = {}  # formuły wpisywane później przez Excel (Formula2)
src_rozp = "Rozp. MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190"

wb = Workbook()
kal = wb.active
kal.title = "Kalkulator"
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
par["B1"] = "Parametry diety krajowej"
par["B1"].font = f_title
P = [
    (3, "Dieta za dobę podróży (zł)", DIETA_ZL, "#,##0.00", f"{src_rozp}, § 7 ust. 1 (od 01.01.2023)"),
    (4, "Potrącenie za śniadanie (% diety)", 0.25, "0%", f"{src_rozp}, § 7 ust. 4 pkt 1"),
    (5, "Potrącenie za obiad (% diety)", 0.50, "0%", f"{src_rozp}, § 7 ust. 4 pkt 2"),
    (6, "Potrącenie za kolację (% diety)", 0.25, "0%", f"{src_rozp}, § 7 ust. 4 pkt 3"),
    (7, "Ryczałt za nocleg bez rachunku (% diety)", 1.50, "0%", f"{src_rozp}, § 8 ust. 3"),
    (8, "Ryczałt na komunikację miejscową (% diety za rozpoczętą dobę)", 0.20, "0%", f"{src_rozp}, § 9 ust. 1"),
    (9, "Limit noclegu wg rachunku (krotność diety za dobę hotelową)", 20, "0", f"{src_rozp}, § 8 ust. 1"),
]
for r, l, v, fm_, s in P:
    par[f"B{r}"] = l
    inp(par[f"C{r}"], v, fm_)
    note(par, f"D{r}", "Źródło: " + s)
STAWKA = "Parametry!$C$3"
note(par, "B10", "Po zmianie rozporządzenia wystarczy poprawić stawkę w C3 – kalkulator przeliczy się sam.")
note(par, "B11", "Pracodawca spoza sfery budżetowej może w regulaminie ustalić wyższą dietę, ale nie niższą niż z rozporządzenia (art. 77⁵ § 5 KP).")
KM_N, KM_S = stawki_km(par, 14)   # kilometrówka: B15:C19
note(par, "B12", "Nadwyżka ponad stawkę z rozporządzenia nie korzysta ze zwolnienia z PIT (art. 21 ust. 1 pkt 16 lit. a ustawy o PIT).")

# ---------------- Kalkulator: stałe układu ----------------
# sekcja 1: dwie kolumny pól – lewa (B: etykieta, C:G wartość), prawa (I:J etykieta, K:L wartość)
PRAC, STAN, CEL, NR, DPOL, MIEJ, SROD = (f"C{r}" for r in range(5, 12))
WYJ, POW, ZAMIESZK, ZAL, TERM, DOW = (f"K{r}" for r in range(5, 11))
ETAPY = 8
E0 = 15                 # pierwszy wiersz miejscowości (dane)
E1 = E0 + ETAPY - 1
INFO = E1 + 1           # wiersz z dietą należną (odesłanie do arkusza „Wyliczenia”)
PS = INFO + 2           # sekcja 3: przejazdy (odcinki trasy, kilometrówka, jazdy na miejscu) – wspolne.sekcja_przejazdy()
# arkusz „Wyliczenia”
R0 = 6                  # wiersz wyliczenia diety
RN = R0 + 1             # opis zastosowanej reguły

widths = {"A": 2, "B": 31.6, "C": 22, "D": 17, "E": 17}
for c in "FGHIJKLMN":
    widths[c] = 13
widths["I"] = widths["J"] = 16.5
for k, v in widths.items():
    kal.column_dimensions[k].width = v
kal["B1"] = "Kalkulator diety krajowej"
kal["B1"].font = f_title
kal["B2"] = f"ver. {WERSJA} ({WERSJA_DATA}) · wg § 7 rozporządzenia MPiPS z 29.01.2013 (t.j. Dz.U. 2023 poz. 2190) · dieta {DIETA_ZL} zł za dobę"
kal["B2"].font = f_sub
kontrola_e1(kal)

sec(kal, 4, "1. Dane podróży i polecenia wyjazdu", "N")
dane = [  # (adres, etykieta, przykład, format, podpowiedź)
    (PRAC, "Pracownik (imię i nazwisko)", "Jan Kowalski", None, None),
    (STAN, "Stanowisko służbowe", "Serwisant", None, None),
    (CEL, "Cel podróży / zlecenie serwisowe", "Serwis linii pakującej – klient w Gdańsku", None, None),
    (NR, "Nr polecenia wyjazdu", "2/2026", None, None),
    (DPOL, "Data polecenia (z dnia)", dt.date(2026, 11, 2), D, None),
    (MIEJ, "Miejscowość wyjazdu i powrotu", "Poznań", None, None),
    (SROD, "Środki lokomocji", "samochód służbowy", None, "Domyślny środek lokomocji w tabeli przejazdów delegacji."),
    (WYJ, "Wyjazd – początek podróży", dt.datetime(2026, 11, 3, 6, 0), DT,
     "Wyjazd z miejscowości rozpoczęcia podróży (dom lub siedziba pracodawcy, zgodnie z poleceniem wyjazdu). Od tej chwili liczy się dieta (§ 7 ust. 2)."),
    (POW, "Powrót – koniec podróży", dt.datetime(2026, 11, 5, 19, 30), DT,
     "Przyjazd do miejscowości zakończenia podróży po wykonaniu zadania. Do tej chwili liczy się dieta."),
    (ZAMIESZK, "Do miejscowości zamieszkania?", "nie", None,
     "„tak” = delegowanie do miejscowości pobytu stałego lub czasowego pracownika – dieta nie przysługuje (§ 7 ust. 3 pkt 1)."),
    (ZAL, "Pobrana zaliczka (zł)", None, M2, "Tylko do druku delegacji: pomniejsza kwotę do wypłaty."),
    (TERM, "Termin rozliczenia zaliczki (dni)", None, "0", None),
    (DOW, "Liczba załączonych dowodów", None, "0", "Rachunki, bilety itp. – do pola „Załączam … dowodów”."),
]
if PUSTY:
    dane = [(a, l, v if a == ZAMIESZK else None, fm_, n) for a, l, v, fm_, n in dane]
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
    kal[a].alignment = Alignment(horizontal="left")
    if n:
        kal[a].comment = Comment(n, "Kalkulator")

# sekcja 2: miejscowości docelowe | zapewnione posiłki
GRUPY = [("B", "E", "2. Miejscowości docelowe – przyjazd i wyjazd (do druku delegacji)", "2E75B6"),
         ("F", "H", "Zapewnione posiłki (dieta)", "1F3864")]
for c0, c1, txt_, kol in GRUPY:
    kal[f"{c0}{E0-2}"] = txt_
    for c in kal[f"{c0}{E0-2}:{c1}{E0-2}"][0]:
        c.fill = PatternFill("solid", start_color=kol)
        c.font = f_sec
    kal[f"{c1}{E0-2}"].border = Border(right=Side(style="medium", color="FFFFFF"))
kal.row_dimensions[E0 - 2].height = 20
hdr(kal, E0 - 1, "BCDEFGH", ["Etap", "Miejscowość", "Przyjazd (data i godz.)", "Wyjazd (data i godz.)",
                             "Śniadania (szt.)", "Obiady (szt.)", "Kolacje (szt.)"], 32)
kal[f"B{E0-1}"].comment = Comment("Każda miejscowość docelowa to osobny wiersz (kolejny uaktywnia się po wpisaniu poprzedniej).\n"
                                  "Godziny przyjazdu i wyjazdu trafiają tylko do druku delegacji – dietę liczy się od wyjazdu do powrotu (sekcja 1).", "Kalkulator")
kal[f"F{E0-1}"].comment = Comment("Posiłki zapewnione bezpłatnie (np. śniadania w cenie hotelu) – pomniejszają dietę: "
                                  "śniadanie 25%, obiad 50%, kolacja 25% diety (§ 7 ust. 4–5).", "Kalkulator")
przyklad = {E0: ["Gdańsk", dt.datetime(2026, 11, 3, 11, 15), dt.datetime(2026, 11, 5, 14, 0), 2, 0, 0]}
if PUSTY:
    przyklad = {}
for i in range(ETAPY):
    r = E0 + i
    kal[f"B{r}"] = f"Etap {i+1}"
    kal[f"B{r}"].border = box
    kal[f"B{r}"].alignment = Alignment(horizontal="center")
    vals = przyklad.get(r, [None] * 6)
    for c, v, fm in zip("CDEFGH", vals, [None, DT, DT, "0", "0", "0"]):
        inp(kal[f"{c}{r}"], v, fm)
        kal[f"{c}{r}"].alignment = Alignment(horizontal="center")
SN, OB, KO_ = (f"SUM(Kalkulator!{c}{E0}:{c}{E1})" for c in "FGH")   # posiłki z całej podróży
DIETA = f"Wyliczenia!L{R0}"
# pod miejscowościami: dieta należna (szczegóły w arkuszu „Wyliczenia”)
kal.merge_cells(f"B{INFO}:H{INFO}")
kal[f"B{INFO}"].font = Font(name=FONT, size=9, italic=True, color="1F3864")
F[f"Kalkulator!B{INFO}"] = (f'=IF(Wyliczenia!E{R0}="","","Dieta należna: "&FIXED(N({DIETA}),2)&" zł'
                           f' – wyliczenie i zastosowana reguła: arkusz „Wyliczenia”")')

# sekcja 3: przejazdy – odcinki trasy (wiersz k = dojazd do miejscowości k, ostatni = powrót), kilometrówka, jazdy na miejscu
DOM_K = f'IF(${MIEJ[0]}${MIEJ[1:]}="","…",${MIEJ[0]}${MIEJ[1:]})'
N_ET_K = f'COUNTIF($C${E0}:$C${E1},"?*")'


def trasa(j):
    if j < ETAPY:
        k = E0 + j
        return f'IF($C${k}="","",{DOM_K if j == 0 else f"$C${k-1}"}&" → "&$C${k})'
    return f'IF({N_ET_K}=0,"",INDEX($C${E0}:$C${E1},{N_ET_K})&" → "&{DOM_K})'


PRZ = sekcja_przejazdy(kal, F, PS, ETAPY + 1, trasa, KM_N, KM_S, f"${SROD[0]}${SROD[1:]}", E0)
PR0, PR1, JM0, JM1, KMON = PRZ["PR0"], PRZ["PR1"], PRZ["JM0"], PRZ["JM1"], PRZ["ON"]
JS = PRZ["JS"]

# ---------------- Wyliczenia: dieta (§ 7 ust. 2–4) – tylko formuły ----------------
for k_, v_ in widths.items():
    wyl.column_dimensions[k_].width = v_
wyl["B1"] = "Wyliczenie diety (automatycznie)"
wyl["B1"].font = f_title
wyl["B2"] = "arkusz liczy się sam z danych w arkuszu „Kalkulator” · dieta wg § 7 rozporządzenia MPiPS z 29.01.2013"
wyl["B2"].font = f_sub
sec(wyl, R0 - 2, "1. Wyliczenie diety", "L")
hdr(wyl, R0 - 1, "BCDEFGHIJKL", ["Dieta za dobę (zł)", "Początek podróży", "Koniec podróży", "Czas (godz.)",
                                 "Pełne doby", "Niepełna doba (godz.)", "Liczba diet", "Dieta przed potrąceniem",
                                 "Posiłki: śniad. / obiady / kolacje", "Potrącenie za posiłki", "Dieta należna (zł)"], 42)
for c, f_ in zip("BCDEFGHIJKL", ["#,##0.00", DT, DT, "0.00", "0", "0.00", "0.0", M2, None, M2, M2]):
    out(wyl[f"{c}{R0}"], f_, bold=(c == "L"))
    wyl[f"{c}{R0}"].alignment = Alignment(horizontal="center", vertical="center")
wyl[f"L{R0}"].fill = fill_tot
wyl[f"L{R0}"].font = f_total
wyl.row_dimensions[R0].height = 22
h = f"E{R0}"
KW, KP, KZ = (f"Kalkulator!{a}" for a in (WYJ, POW, ZAMIESZK))
F[f"Wyliczenia!B{R0}"] = f"={STAWKA}"
F[f"Wyliczenia!C{R0}"] = f'=IF({KW}="","",{KW})'
F[f"Wyliczenia!D{R0}"] = f'=IF({KP}="","",{KP})'
# czas z uwzględnieniem zmiany czasu (daty czasem polskim) – czas_pl() w wspolne.py
F[f"Wyliczenia!E{R0}"] = f'=IF(OR(C{R0}="",D{R0}=""),"",IFERROR(MAX(0,ROUND(({czas_pl(f"C{R0}", f"D{R0}")})*1440,0)/60),""))'
F[f"Wyliczenia!F{R0}"] = f'=IF({h}="","",INT({h}/24))'
F[f"Wyliczenia!G{R0}"] = f'=IF({h}="","",{h}-24*F{R0})'
# § 7 ust. 2: do doby – < 8 h nic, 8–12 h 50%, > 12 h 100%; ponad dobę – pełne doby 100%, reszta ≤ 8 h 50%, > 8 h 100%
F[f"Wyliczenia!H{R0}"] = (f'=IF({h}="","",IF({h}<=24,IF({h}<8,0,IF({h}<=12,0.5,1)),'
                          f'F{R0}+IF(G{R0}=0,0,IF(G{R0}<=8,0.5,1))))')
F[f"Wyliczenia!I{R0}"] = f'=IF({h}="","",ROUND(B{R0}*H{R0},2))'
F[f"Wyliczenia!J{R0}"] = f'={SN}&" / "&{OB}&" / "&{KO_}'
# § 7 ust. 4: potrącenie od pełnej stawki diety (25% / 50% / 25%) za każdy zapewniony posiłek
F[f"Wyliczenia!K{R0}"] = f'=ROUND(B{R0}*({SN}*Parametry!$C$4+{OB}*Parametry!$C$5+{KO_}*Parametry!$C$6),2)'
F[f"Wyliczenia!L{R0}"] = f'=IF({h}="","",IF({KZ}="tak",0,MAX(0,ROUND(I{R0}-K{R0},2))))'
wyl.merge_cells(f"B{RN}:L{RN}")
wyl[f"B{RN}"].font = Font(name=FONT, size=9, italic=True, color="1F3864")
czas_txt = lambda x: f'LET(m,ROUND({x}*60,0),INT(m/60)&" h"&IF(MOD(m,60)>0," "&MOD(m,60)&" min",""))'
F[f"Wyliczenia!B{RN}"] = (
    f'=IF({h}="","",IF({KZ}="tak","Dieta nie przysługuje – podróż do miejscowości pobytu stałego lub czasowego pracownika (§ 7 ust. 3 pkt 1).",'
    f'IF({h}<=24,"Podróż do 1 doby: "&{czas_txt(h)}&" → "&IF({h}<8,"poniżej 8 h – dieta nie przysługuje",'
    f'IF({h}<=12,"od 8 do 12 h – 50% diety","ponad 12 h – 100% diety")),'
    f'"Podróż ponad dobę: "&F{R0}&" × pełna doba (100%) + niepełna doba "&{czas_txt(f"G{R0}")}&" → "'
    f'&IF(G{R0}=0,"brak",IF(G{R0}<=8,"do 8 h – 50% diety","ponad 8 h – 100% diety")))'
    f'&IF(K{R0}>0,"; potrącenie za zapewnione posiłki (§ 7 ust. 4)"&IF(I{R0}<K{R0}," – dieta nie spada poniżej zera",""),"")&"."))')
for r_, t_ in enumerate([
        "Czas: od wyjazdu (początek podróży) do powrotu (koniec podróży) z sekcji 1 Kalkulatora, z uwzględnieniem zmiany czasu letni/zimowy.",
        "Do 1 doby: poniżej 8 h – 0, od 8 do 12 h – 50%, ponad 12 h – 100% diety; ponad dobę: pełne doby 100%, reszta do 8 h 50%, ponad 8 h 100% (§ 7 ust. 2).",
        "Posiłki: śniadanie 25%, obiad 50%, kolacja 25% pełnej stawki diety za każdy posiłek (§ 7 ust. 4); dieta nie spada poniżej zera."],
        start=RN + 2):
    note(wyl, f"B{r_}", t_)
wyl.freeze_panes = "A4"
wyl.page_setup.orientation = "landscape"
wyl.page_setup.fitToWidth = 1
wyl.page_setup.fitToHeight = 0
wyl.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------- Ryczałty (§ 8 ust. 3–5, § 9) ----------------
RY0 = 10
RY1 = RY0 + ETAPY - 1
RYS = RY1 + 1           # suma ryczałtów za noclegi
RK = RYS + 3            # rozpoczęte doby podróży; RK + 1 = ryczałt na komunikację miejscową
RL = RK + 3             # sekcja 4: limit noclegów wg rachunków (RL + 3 = kwota do zwrotu)
RY_KOM, RY_ZGODA = "'Ryczałty'!$F$5", "'Ryczałty'!$F$6"
# sekcja 4 Kalkulatora: tabela noclegów wg rachunków, tabela innych wydatków, podsumowanie (KN = wiersz „Noclegi wg rachunków”)
S4 = PRZ["END"] + 2
N_NOC, N_INNE = 8, 8
NO0 = S4 + 2
NO1 = NO0 + N_NOC - 1
IN0 = NO1 + 3
IN1 = IN0 + N_INNE - 1
KO0 = IN1 + 3
KN = KO0 + DRUK_POZYCJE.index("Noclegi wg rachunków")
NOC_ZW = f"'Ryczałty'!$F${RL+3}"
RYCZ = {"Noclegi – ryczałt": f"$F${RYS}", "Ryczałty za dojazdy": f"$F${RK+1}"}
for c, w in {"A": 2, "B": 12, "C": 30, "D": 14, "E": 14, "F": 14, "G": 14}.items():
    ryc.column_dimensions[c].width = w
ryc["B1"] = "Ryczałty za noclegi i dojazdy"
ryc["B1"].font = f_title
ryc["B2"] = "wg § 8 i § 9 rozporządzenia MPiPS z 29.01.2013 · wynik trafia do sekcji 4 Kalkulatora"
ryc["B2"].font = f_sub
sec(ryc, 4, "1. Ustawienia", "G")
ryc["B5"] = "Ryczałt na komunikację miejscową (ponoszę koszty dojazdów na miejscu)?"
ryc["B5"].font = f_bold
inp(ryc["F5"], "nie")
ryc["F5"].alignment = Alignment(horizontal="center")
dv(ryc, '"tak,nie"', "F5 F6")
note(ryc, "G5", "§ 9 ust. 2: nie przysługuje, jeśli pracownik nie ponosi kosztów dojazdów (np. jeździ samochodem służbowym).")
ryc["B6"] = "Zgoda pracodawcy na zwrot noclegów wg rachunków ponad limit?"
ryc["B6"].font = f_bold
inp(ryc["F6"], "nie")
ryc["F6"].alignment = Alignment(horizontal="center")
note(ryc, "G6", "§ 8 ust. 1–2: nocleg wg rachunku – najwyżej 20-krotność diety za dobę hotelową (sekcja 4); ponad limit tylko za zgodą pracodawcy.")
sec(ryc, RY0 - 2, "2. Ryczałt za noclegi bez rachunku (§ 8 ust. 3–5) i limit noclegów z rachunkiem (§ 8 ust. 1)", "G")
hdr(ryc, RY0 - 1, "BCDEFG", ["Etap", "Miejscowość", "Noce w miejscowości", "Noclegi bez rachunku (szt.)", "Ryczałt (zł)",
                             "Limit noclegów z rachunkiem (zł)"], 42)
for i in range(ETAPY):
    r, k = RY0 + i, E0 + i
    on = f'Kalkulator!C{k}=""'
    przyj = f"Kalkulator!D{k}"
    pocz = f"Kalkulator!{WYJ}" if i == 0 else f'IF(Kalkulator!E{k-1}<>"",Kalkulator!E{k-1},Kalkulator!{WYJ})'
    kon = (f'IF(AND(Kalkulator!C{k+1}<>"",Kalkulator!D{k+1}<>""),Kalkulator!D{k+1},Kalkulator!{POW})'
           if i < ETAPY - 1 else f"Kalkulator!{POW}")
    ryc[f"B{r}"] = f"Etap {i+1}"
    ryc[f"B{r}"].border = box
    ryc[f"B{r}"].alignment = Alignment(horizontal="center")
    out(ryc[f"C{r}"])
    out(ryc[f"D{r}"], "0")
    inp(ryc[f"E{r}"], fmt="0")
    out(ryc[f"F{r}"], M2, bold=True)
    out(ryc[f"G{r}"], M2)
    for c in "CDE":
        ryc[f"{c}{r}"].alignment = Alignment(horizontal="center")
    F[f"'Ryczałty'!C{r}"] = f'=IF({on},"",Kalkulator!C{k})'
    # noce: od przyjazdu (puste = wyjazd z poprzedniej miejscowości / z domu) do wyjazdu (puste = przyjazd do kolejnej / powrót)
    F[f"'Ryczałty'!D{r}"] = (f'=IF({on},"",IFERROR(MAX(0,INT(IF(Kalkulator!E{k}<>"",Kalkulator!E{k},{kon}))'
                             f'-INT(IF({przyj}<>"",{przyj},{pocz}))),0))')
    F[f"'Ryczałty'!F{r}"] = f'=IF({on},"",ROUND(N(E{r})*{STAWKA}*Parametry!$C$7,2))'
    # § 8 ust. 1: noce z rachunkiem (noce − noclegi bez rachunku) × 20-krotność diety
    F[f"'Ryczałty'!G{r}"] = f'=IF({on},"",ROUND(MAX(0,N(D{r})-N(E{r}))*{STAWKA}*Parametry!$C$9,2))'
ryc[f"B{RYS}"] = "RAZEM (zł)"
for c in "BCDEFG":
    ryc[f"{c}{RYS}"].fill = fill_tot
    ryc[f"{c}{RYS}"].font = f_total
    ryc[f"{c}{RYS}"].border = box
for c in "FG":
    F[f"'Ryczałty'!{c}{RYS}"] = f"=SUM({c}{RY0}:{c}{RY1})"
    ryc[f"{c}{RYS}"].number_format = M2
sec(ryc, RK - 1, "3. Ryczałt na komunikację miejscową (§ 9)", "G")
ryc[f"B{RK}"] = "Rozpoczęte doby podróży (od wyjazdu do powrotu)"
ryc[f"B{RK+1}"] = "Ryczałt (zł)"
ryc[f"B{RK+1}"].font = f_bold
out(ryc[f"F{RK}"], "0")
out(ryc[f"F{RK+1}"], M2, bold=True)
ryc[f"F{RK+1}"].fill = fill_tot
F[f"'Ryczałty'!F{RK}"] = f'=IF(N(Wyliczenia!E{R0})=0,"",ROUNDUP(ROUND(Wyliczenia!E{R0}*60,0)/1440,0))'
F[f"'Ryczałty'!F{RK+1}"] = f'=IF(OR({RY_KOM}<>"tak",F{RK}=""),0,ROUND(F{RK}*{STAWKA}*Parametry!$C$8,2))'
vr = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    showErrorMessage=True, error="Wpisz liczbę całkowitą ≥ 0.")
ryc.add_data_validation(vr)
vr.add(f"E{RY0}:E{RY1}")
blad(ryc, f"E{RY0}:E{RY1}", f'N(E{RY0})>N(D{RY0})')
ryc.conditional_formatting.add(f"B{RY0}:G{RY1}", FormulaRule(formula=[f'$C{RY0}=""'], fill=p_off, font=f_off))
# sekcja 4: noclegi wg rachunków – zwrot w granicach limitu (§ 8 ust. 1), ponad limit za zgodą pracodawcy (§ 8 ust. 2)
sec(ryc, RL, "4. Noclegi wg rachunków – limit (§ 8 ust. 1–2)", "G")
for r, l in ((RL + 1, "Limit (noce z rachunkiem × 20-krotność diety, kolumna G)"),
             (RL + 2, "Noclegi wg rachunków (Kalkulator, sekcja 4)"),
             (RL + 3, "Do zwrotu (zł)")):
    ryc[f"B{r}"] = l
    out(ryc[f"F{r}"], M2, bold=(r == RL + 3))
ryc[f"B{RL+3}"].font = f_bold
ryc[f"F{RL+3}"].fill = fill_tot
F[f"'Ryczałty'!F{RL+1}"] = f"=G{RYS}"
F[f"'Ryczałty'!F{RL+2}"] = f"=N(Kalkulator!C{KN})"
F[f"'Ryczałty'!F{RL+3}"] = f'=IF(F{RL+2}=0,"",IF(AND({RY_ZGODA}<>"tak",F{RL+2}>F{RL+1}),F{RL+1},F{RL+2}))'
for r, t in enumerate([
        "Noce w miejscowości – liczone z dat przyjazdu i wyjazdu (Kalkulator, sekcja 2). Noclegi z rachunkiem wpisz w tabeli w sekcji 4 Kalkulatora –",
        "    zwrot najwyżej do limitu z sekcji 4 (20-krotność diety za każdą noc z rachunkiem, § 8 ust. 1); więcej tylko za zgodą pracodawcy (F6, § 8 ust. 2).",
        "Ryczałt za nocleg bez rachunku: 150% diety, gdy nocleg trwa co najmniej 6 godzin między 21:00 a 7:00 (§ 8 ust. 3–4); nie przysługuje za czas przejazdu",
        "    ani gdy pracodawca uzna, że pracownik może codziennie wracać do domu (§ 8 ust. 5), ani przy zapewnionym bezpłatnym noclegu.",
        "Komunikacja miejscowa: 20% diety za każdą rozpoczętą dobę pobytu w podróży (§ 9 ust. 1); nie przysługuje, gdy pracownik nie ponosi kosztów dojazdów (§ 9 ust. 2).",
        "Procenty i stawka diety: arkusz „Parametry”."], start=RL + 5):
    note(ryc, f"B{r}", t)
ryc.page_setup.orientation = "landscape"
ryc.page_setup.fitToWidth = 1
ryc.page_setup.fitToHeight = 0
ryc.sheet_properties.pageSetUpPr.fitToPage = True

# sekcja 4: pozostałe koszty podróży – tabele noclegów wg rachunków i innych wydatków + podsumowanie do druku Delegacji
sec(kal, S4, "4. Pozostałe koszty podróży (do rachunku kosztów w arkuszu „Delegacja”)", "L")
for r0, r1, tytul, przyk, uwaga in (
        (NO0, NO1, "Noclegi wg rachunków – hotel, miejscowość", [] if PUSTY else [("Hotel – Gdańsk", 480)],
         "Każdy rachunek w osobnym wierszu; zwrot najwyżej do limitu (§ 8 ust. 1) – zobacz podsumowanie poniżej."),
        (IN0, IN1, "Inne wydatki wg załączników – rodzaj (np. parking)", [], "Np. parking, opłaty drogowe – wg rachunków.")):
    hdr(kal, r0 - 1, "BC", [tytul, "Kwota (zł)"], 30)
    for i in range(r1 - r0 + 1):
        o, v = przyk[i] if i < len(przyk) else (None, None)
        inp(kal[f"B{r0+i}"], o)
        inp(kal[f"C{r0+i}"], v, M2)
    note(kal, f"D{r0}", uwaga)
hdr(kal, KO0 - 1, "BC", ["Podsumowanie (do druku delegacji)", "Kwota (zł)"], 30)
KO = {}
TABELE = {"Noclegi wg rachunków": (NO0, NO1), "Inne wydatki wg załączników": (IN0, IN1)}
UWAGI = {
    "Ryczałty za dojazdy": '="Liczone automatycznie w arkuszu „Ryczałty” (komunikacja miejscowa: 20% diety za rozpoczętą dobę, § 9)."',
    "Dojazdy udokumentowane": (f'=IF(N({JS})>0,"Plus jazdy na miejscu – kilometrówka: "&FIXED({JS},2)&" zł (sekcja 3).",'
                               '"Udokumentowane koszty dojazdów na miejscu – zamiast ryczałtu na komunikację miejscową (§ 9 ust. 3).")'),
    "Noclegi wg rachunków": (f'=IF(AND(N(C{KN})>0,ISNUMBER({NOC_ZW}),N(C{KN})>{NOC_ZW}),"Rachunki ponad limit – do zwrotu "&FIXED({NOC_ZW},2)&" zł (§ 8 ust. 1); zgoda na więcej: arkusz Ryczałty F6",'
                             f'IF(AND(N(C{KN})>\'Ryczałty\'!$F${RL+1},{RY_ZGODA}="tak"),"Ponad limit "&FIXED(\'Ryczałty\'!$F${RL+1},2)&" zł – zgoda pracodawcy (§ 8 ust. 2)",'
                             f'"Suma tabeli powyżej; limit: "&Parametry!$C$9&"-krotność diety ("&FIXED({STAWKA}*Parametry!$C$9,2)&" zł) za dobę hotelową."))'),
    "Noclegi – ryczałt": '="Liczone automatycznie w arkuszu „Ryczałty” (150% diety za nocleg bez rachunku, § 8 ust. 3)."',
    "Inne wydatki wg załączników": '="Suma tabeli „Inne wydatki wg załączników” powyżej."',
}
for i, l in enumerate(DRUK_POZYCJE):
    r = KO0 + i
    KO[l] = r
    kal[f"B{r}"] = l
    kal[f"B{r}"].border = box
    if l in RYCZ:
        out(kal[f"C{r}"], M2)
        F[f"Kalkulator!C{r}"] = f"=IF(N('Ryczałty'!{RYCZ[l]})=0,\"\",'Ryczałty'!{RYCZ[l]})"
    elif l in TABELE:
        a_, b_ = TABELE[l]
        out(kal[f"C{r}"], M2)
        F[f"Kalkulator!C{r}"] = f'=IF(SUM(C{a_}:C{b_})=0,"",SUM(C{a_}:C{b_}))'
    else:
        inp(kal[f"C{r}"], None, M2)
    if l in UWAGI:
        F[f"Kalkulator!D{r}"] = UWAGI[l]
        kal[f"D{r}"].font = f_note
KO1 = KO0 + len(DRUK_POZYCJE) - 1
assert KO["Noclegi wg rachunków"] == KN
KT = KO1 + 1
kal[f"B{KT}"] = "OGÓŁEM do rozliczenia (zł)"
note(kal, f"D{KT}", "dieta + przejazdy (sekcja 3) + pozostałe koszty (noclegi wg rachunków najwyżej do limitu)")
for c in "BC":
    kal[f"{c}{KT}"].fill = fill_tot
    kal[f"{c}{KT}"].font = f_total
    kal[f"{c}{KT}"].border = box
F[f"Kalkulator!C{KT}"] = f"=N({DIETA})+SUM(I{PR0}:I{PR1})+N({JS})+SUM(C{KO0}:C{KO1})-N(C{KN})+N({NOC_ZW})"
kal[f"C{KT}"].number_format = M2

# kontrola danych
# chwile w kolejności: wyjazd, przyjazd/wyjazd kolejnych miejscowości (wiersz po wierszu), powrót – nie mogą się cofać
# (bez wpisanych godzin TOCOL daje #CALC! – wtedy zostaje sam wyjazd)
CHRONO = (f'LET(t,VSTACK({WYJ},IFERROR(TOCOL(IF((C{E0}:C{E1}<>"")*(D{E0}:E{E1}<>""),D{E0}:E{E1},NA()),3),{WYJ}),{POW}),'
          f'SUM(--(DROP(t,1)<DROP(t,-1))))')
DOBY = f"MAX(1,ROUNDUP(N(Wyliczenia!$E${R0})/24,0))"   # rozpoczęte doby podróży
# kilometrówka (wspolne.sekcja_przejazdy) + jazdy na miejscu przy ryczałcie na komunikację miejscową
KM_W = PRZ["E1"] + [(f'AND({KMON}="tak",{PRZ["KMJ"]}>0,{RY_KOM}="tak")',
                     "Jazdy na miejscu kilometrówką, a ryczałt na komunikację miejscową włączony – wyłącz go w arkuszu Ryczałty (F5)")]
KM_CH = "".join(f'IF({w_},"{k_}",' for w_, k_ in KM_W)
F["Kalkulator!E1"] = (
    f'=IF(ISTEXT({WYJ})+ISTEXT({POW})+ISTEXT({DPOL})+SUMPRODUCT(--ISTEXT(D{E0}:E{E1}))>0,'
    f'"Niepoprawna data (wpisz np. 03.11.2026 06:00) – zobacz czerwone pole",'
    f'IF({WYJ}="","Uzupełnij wyjazd – początek podróży",'
    f'IF({POW}="","Uzupełnij powrót – koniec podróży",'
    f'IF({POW}<={WYJ},"Powrót musi być po wyjeździe",'
    f'IF(C{E0}="","Wpisz miejscowość docelową (etap 1)",'
    # pusty wiersz między miejscowościami – trasa w druku delegacji by się urwała
    f'IF(SUMPRODUCT((C{E0+1}:C{E1}<>"")*(C{E0}:C{E1-1}=""))>0,"Nie zostawiaj pustego wiersza między miejscowościami",'
    f'IF({CHRONO}>0,"Przyjazd i wyjazd muszą być w kolejności (między wyjazdem a powrotem) – zobacz czerwone pola",'
    # posiłków jednego rodzaju nie może być więcej niż rozpoczętych dób podróży
    f'IF(MAX({SN},{OB},{KO_})>{DOBY},"Więcej posiłków niż dni podróży – sprawdź śniadania, obiady i kolacje",'
    f'IF(SUM((IFERROR(--\'Ryczałty\'!E{RY0}:E{RY1},0)>IFERROR(--\'Ryczałty\'!D{RY0}:D{RY1},0))*1)>0,"Więcej noclegów bez rachunku niż nocy w miejscowości – arkusz Ryczałty",'
    # noclegi wg rachunków bez żadnej nocy z rachunkiem (limit = 0)
    f'IF(AND(N(C{KN})>0,N(\'Ryczałty\'!G{RYS})=0),"Noclegi wg rachunków, a brak nocy z rachunkiem – sprawdź daty przyjazdu i wyjazdu oraz noclegi bez rachunku (arkusz Ryczałty)",' + KM_CH + '"OK"))))))))))' + ")" * len(KM_W))
kontrola_e1_kolory(kal)

dv(kal, '"nie,tak"', ZAMIESZK)
vk = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                    showErrorMessage=True, error="Wpisz kwotę ≥ 0.")
kal.add_data_validation(vk)
vk.add(f"H{PR0}:H{PR1}")
vk.add(f"C{NO0}:C{NO1}")
vk.add(f"C{IN0}:C{IN1}")
vk.add(f"C{KO['Dojazdy udokumentowane']}")
vk.add(ZAL)
v = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                   showErrorMessage=True, error="Wpisz liczbę całkowitą ≥ 0.")
kal.add_data_validation(v)
v.add(f"F{E0}:H{E1}")
v.add(TERM)
v.add(DOW)
vd = DataValidation(type="decimal", operator="between", formula1="36526", formula2="73051", allow_blank=True,
                    showErrorMessage=True, errorTitle="Niepoprawna data",
                    error="Wpisz datę (i godzinę), np. 03.11.2026 06:00.")
kal.add_data_validation(vd)
for ref in (f"D{E0}:E{E1}", WYJ, POW, DPOL):
    vd.add(ref)

# kafelki z wynikiem (wiersze 1–2, kolumny I:N): do wypłaty dieta + ryczałty (wydatki bez rachunków);
# pozostałe wydatki (wg rachunków) – z zaliczki na wydatki
RYC_ZL = f"SUM(C{KO['Ryczałty za dojazdy']},C{KO['Noclegi – ryczałt']})"
kafelki(kal, F, [("I", "J", f'="Do wypłaty – dieta"&IF({RYC_ZL}>0," + ryczałty","")', f"=N({DIETA})+{RYC_ZL}"),
                 ("K", "L", '="Wydatki (z zaliczki na wydatki)"', f"=C{KT}-N({DIETA})-{RYC_ZL}"),
                 ("M", "N", '="Ogółem do rozliczenia"', f"=C{KT}")])

# pola wymagane (pomarańczowa ramka) i legenda kolorów
for ref in (f"{WYJ}:L{WYJ[1:]}", f"{POW}:L{POW[1:]}", f"C{E0}"):
    wymagane(kal, ref)
legenda(kal)

# podświetlenie komórek z błędem (czerwone; przed wyszarzaniem, więc mają pierwszeństwo)
for a in (WYJ, POW):
    blad(kal, f"{a}:L{a[1:]}", f'OR(ISTEXT(${a[0]}${a[1:]}),${a[0]}${a[1:]}="")')
blad(kal, f"{POW}:L{POW[1:]}", f'AND(ISNUMBER(${WYJ[0]}${WYJ[1:]}),ISNUMBER(${POW[0]}${POW[1:]}),${POW[0]}${POW[1:]}<=${WYJ[0]}${WYJ[1:]})')
blad(kal, f"{DPOL}:G{DPOL[1:]}", f'ISTEXT(${DPOL[0]}${DPOL[1:]})')
blad(kal, f"C{E0}", f'$C{E0}=""')
blad(kal, f"C{NO0}:C{NO1}", f"AND(N($C{NO0})>0,N('Ryczałty'!$G${RYS})=0)")   # rachunki za noclegi bez nocy z rachunkiem
blad(kal, f"C{E0+1}:C{E1-1}", f'AND($C{E0+1}="",COUNTIF($C{E0+2}:$C${E1},"?*")>0)')   # pusty wiersz między miejscowościami
blad(kal, f"D{E0}:E{E1}", f'ISTEXT(D{E0})')
# przyjazd: nie wcześniej niż wyjazd z sekcji 1 i chwile z wierszy wyżej, nie później niż powrót
# (MAX pomija tekst nagłówka w wierszu E0-1, więc zakres może zaczynać się od nagłówka)
blad(kal, f"D{E0}:D{E1}", f'AND($C{E0}<>"",ISNUMBER($D{E0}),OR($D{E0}<MAX(${WYJ[0]}${WYJ[1:]},$D${E0-1}:$E{E0-1}),'
                          f'AND(ISNUMBER(${POW[0]}${POW[1:]}),$D{E0}>${POW[0]}${POW[1:]})))')
blad(kal, f"E{E0}:E{E1}", f'AND($C{E0}<>"",ISNUMBER($E{E0}),OR($E{E0}<MAX(${WYJ[0]}${WYJ[1:]},$D${E0-1}:$E{E0-1},$D{E0}),'
                          f'AND(ISNUMBER(${POW[0]}${POW[1:]}),$E{E0}>${POW[0]}${POW[1:]})))')
blad(kal, f"F{E0}:H{E1}", f'AND(N(F{E0})>0,SUM(F${E0}:F${E1})>{DOBY})')   # więcej posiłków niż dób
for rng_, w_ in PRZ["podsw"]:
    blad(kal, rng_, w_)
blad(ryc, "F5", f'AND(Kalkulator!{KMON}="tak",SUM(Kalkulator!$G${JM0}:$G${JM1})>0,$F$5="tak")')

# wyszarzanie nieużywanych wierszy: kolejny uaktywnia się po wpisaniu miejscowości w poprzednim
kal.conditional_formatting.add(f"B{E0+1}:C{E1}", FormulaRule(formula=[f'$C{E0}=""'], fill=p_off, font=f_off))
kal.conditional_formatting.add(f"D{E0}:H{E1}", FormulaRule(formula=[f'$C{E0}=""'], fill=p_off, font=f_off))
for rng_, cf_ in PRZ["cf"]:   # kilometrówka wyłączona; odcinki do nieużywanych miejscowości
    kal.conditional_formatting.add(rng_, cf_)
kal.freeze_panes = "A4"
kal.page_setup.orientation = "landscape"
kal.page_setup.fitToWidth = 1
kal.page_setup.fitToHeight = 0
kal.sheet_properties.pageSetUpPr.fitToPage = True
kal.print_area = f"A1:N{KT}"

# ---------------- Raport (wydruk A4, jedna strona) ----------------
rap.column_dimensions["A"].width = 2
for c, w in zip("BCDEFGHIJK", [18, 15.5, 15.5, 19, 9, 8.5, 10.5, 10.5, 10.5, 7]):
    rap.column_dimensions[c].width = w
f_rl = Font(name=FONT, size=10, bold=True)
line = Border(bottom=Side(style="thin", color="D9D9D9"))


def r_sec(row, text):
    rap.merge_cells(f"B{row}:K{row}")
    rap[f"B{row}"] = text
    rap[f"B{row}"].font = f_rl
    rap[f"B{row}"].fill = fill_off
    rap[f"B{row}"].alignment = Alignment(horizontal="center", vertical="center")
    rap.row_dimensions[row].height = 22


def r_kv(row, label, formula, fmt=None, bold=False):
    rap.merge_cells(f"B{row}:D{row}")
    rap.merge_cells(f"E{row}:K{row}")
    rap[f"B{row}"] = label
    rap[f"B{row}"].font = f_rl
    rap[f"E{row}"].font = f_rl if bold else Font(name=FONT, size=10)
    rap[f"E{row}"].alignment = Alignment(horizontal="right", vertical="center")
    if fmt:
        rap[f"E{row}"].number_format = fmt
    for c in "BCDEFGHIJK":
        rap[f"{c}{row}"].border = line
    rap.row_dimensions[row].height = 20
    F[f"Raport!E{row}"] = formula


rap.merge_cells("B2:K2")
rap["B2"] = "Rozliczenie diety z tytułu krajowej podróży służbowej"
rap["B2"].font = Font(name=FONT, size=14, bold=True)
rap.merge_cells("B3:K3")
rap["B3"] = "wg § 7 rozporządzenia MPiPS z 29.01.2013 (t.j. Dz.U. 2023 poz. 2190)"
rap["B3"].font = f_sub
rap.merge_cells("B4:K4")
rap["B4"].font = Font(name=FONT, size=10, bold=True, color="C00000")
F["Raport!B4"] = '=IF(Kalkulator!E1="OK","","UWAGA: "&Kalkulator!E1)'
Kk = lambda a: f"Kalkulator!{a}"
miejsca = f"Kalkulator!C{E0}:C{E1}"
r_sec(6, "Dane podróży")
r_kv(7, "Pracownik:", f'=IF({Kk(PRAC)}="","",{Kk(PRAC)})')
r_kv(8, "Cel podróży:", f'=IF({Kk(CEL)}="","",{Kk(CEL)})')
r_kv(9, "Miejscowość docelowa:", f'=IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER({miejsca},{miejsca}<>""))),"")')
r_kv(10, "Data i godzina rozpoczęcia:", f'=IF({Kk(WYJ)}="","",{Kk(WYJ)})', DT)
r_kv(11, "Data i godzina zakończenia:", f'=IF({Kk(POW)}="","",{Kk(POW)})', DT)
r_kv(12, "Czas podróży:", (
    f'=IF(Wyliczenia!E{R0}="","",LET(m,ROUND(Wyliczenia!E{R0}*60,0),d,INT(m/1440),'
    f'h,INT(MOD(m,1440)/60),mi,MOD(m,60),d&IF(d=1," dzień "," dni ")&h&" godz. "&mi&" min"))'))
r_kv(13, "", f'=IF(Kalkulator!{KMON}<>"tak","",LET(km_,SUM(Kalkulator!G{PR0}:G{PR1},Kalkulator!G{JM0}:G{JM1}),FIXED(km_,IF(km_=INT(km_),0,1)))&" km – "'
                 f'&FIXED(SUMIFS(Kalkulator!I{PR0}:I{PR1},Kalkulator!G{PR0}:G{PR1},">0")+N(Kalkulator!{JS}),2)&" zł (w kosztach przejazdu i dojazdów)")')
F["Raport!B13"] = f'=IF(Kalkulator!{KMON}<>"tak","","Kilometrówka:")'
r_sec(14, "Dieta")
ZL = '#,##0.00 "zł"'
r_kv(15, "Dieta za dobę:", f"=Wyliczenia!B{R0}", ZL)
r_kv(16, "Liczba diet:", f'=IF(Wyliczenia!H{R0}="","",FIXED(Wyliczenia!H{R0},1))')
r_kv(17, "Wysokość diet:", f'=IF(Wyliczenia!I{R0}="","",Wyliczenia!I{R0})', ZL)
r_kv(18, "Zapewnione posiłki:", (
    f'=LET(s,{SN},o,{OB},k,{KO_},'
    f'IF(s+o+k=0,"brak","śniadania: "&s&", obiady: "&o&", kolacje: "&k))'))
r_kv(19, "Potrącenie za posiłki:", f"=Wyliczenia!K{R0}", ZL)
r_kv(20, "Należna dieta:", f'=IF(Wyliczenia!L{R0}="","",Wyliczenia!L{R0})', ZL, bold=True)
rap["B20"].font = Font(name=FONT, size=11, bold=True)
rap["E20"].font = Font(name=FONT, size=11, bold=True)
rap.merge_cells("B22:K23")
rap["B22"].font = f_note
rap["B22"].alignment = Alignment(wrap_text=True, vertical="top")
F["Raport!B22"] = f'=Wyliczenia!B{RN}'
rap.merge_cells("B24:K24")
F["Raport!B24"] = f'="Data sporządzenia: "&{dmy("TODAY()")}'
rap["B24"].font = f_note
rap.print_area = "A1:K24"
rap.page_setup.paperSize = rap.PAPERSIZE_A4
rap.page_setup.orientation = "portrait"
rap.page_setup.fitToWidth = 1
rap.page_setup.fitToHeight = 1
rap.sheet_properties.pageSetUpPr.fitToPage = True
rap.print_options.horizontalCentered = True
rap.page_margins.left = rap.page_margins.right = 0.5
rap.page_margins.top = rap.page_margins.bottom = 0.6

# ---------------- Delegacja (druk wspólny z kalkulatorem zagranicznym) ----------------
K = lambda a: f"Kalkulator!${a[0]}${a[1:]}"
druk = druk_delegacji(dele, F, dict(
    pole=K, pola=dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, SROD=SROD, ZAL=ZAL, TERM=TERM, DOW=DOW),
    uwaga='=IF(Kalkulator!E1<>"OK","UWAGA: "&Kalkulator!E1,"")',
    MIEJSCA=f"Kalkulator!$C${E0}:$C${E1}", AKTYWNE=f'Kalkulator!$C${E0}:$C${E1}<>""',
    N_ET=f'COUNTIF(Kalkulator!$C${E0}:$C${E1},"?*")',
    DOM=f'{K(MIEJ)}&""', START=K(WYJ), KONIEC=K(POW),
    # puste godziny przyjazdu/wyjazdu zostają puste w druku
    PRZYJ=f"Kalkulator!$D${E0}:$D${E1}", WYJAZ=f"Kalkulator!$E${E0}:$E${E1}",
    SRODKI=PRZ["SRODKI"], KOSZTY_PRZ=PRZ["KOSZTY"], POWROT_IDX=ETAPY + 1,
    DIETA=DIETA,
    KOSZTY={**{poz: (NOC_ZW if poz == "Noclegi wg rachunków" else f"Kalkulator!C{KO[poz]}") for poz in DRUK_POZYCJE},
            # dojazdy udokumentowane = wpisana kwota + kilometrówka za jazdy na miejscu
            "Dojazdy udokumentowane": (f"IF(N(Kalkulator!C{KO['Dojazdy udokumentowane']})+N(Kalkulator!{JS})=0,\"\","
                                       f"N(Kalkulator!C{KO['Dojazdy udokumentowane']})+N(Kalkulator!{JS}))")}))

# ---------------- Instrukcja ----------------
ins.column_dimensions["A"].width = 2
ins.column_dimensions["B"].width = 120
txt = [
    ("Jak korzystać z kalkulatora diety krajowej", f_title),
    (f"Wersja {WERSJA} z {WERSJA_DATA}: kilometrówka (opcja, stawki w arkuszu „Parametry”) i nowy układ – przejazdy w sekcji 3, wyliczenie diety w arkuszu „Wyliczenia”; zmiana czasu letni/zimowy w czasie podróży (25.10.2026 0:00–12:00 = 13 h); do 8 miejscowości; tabele noclegów wg rachunków i innych wydatków; limit noclegów wg rachunków (§ 8 ust. 1–2); dieta krajowa wg § 7 rozporządzenia, druk delegacji (polecenie wyjazdu + rachunek kosztów), "
     "koszty przejazdów i noclegów wpisywane kwotami, ryczałty za noclegi i komunikację miejscową liczone automatycznie, kontrola danych, ochrona arkuszy.", f_sub),
    ("", None),
    ("1. Arkusz „Kalkulator” – wypełniaj tylko żółte pola z niebieskim tekstem: sekcja 1 dane podróży, sekcja 2 miejscowości, sekcja 3 przejazdy, sekcja 4 pozostałe koszty.", None),
    ("    Wyliczenie diety i zastosowana reguła są w arkuszu „Wyliczenia” (tylko do podglądu).", None),
    ("2. Sekcja 1: wpisz wyjazd i powrót (data i godzina, np. 03.11.2026 06:00) – od wyjazdu do powrotu liczy się dieta.", None),
    ("    Wyjazd i powrót dotyczą miejscowości rozpoczęcia i zakończenia podróży wskazanej w poleceniu wyjazdu (dom albo siedziba pracodawcy).", None),
    ("3. Sekcja 2: miejscowości docelowe (każda w osobnym wierszu), godziny przyjazdu i wyjazdu (do druku), zapewnione posiłki. Sekcja 3: środek lokomocji i koszt każdego odcinka trasy (ostatni = powrót).", None),
    ("4. „Kontrola danych” (góra arkusza) pokazuje OK albo opis błędu w danych. Kafelki obok pokazują kwotę do wypłaty (dieta i ryczałty), wydatki wg rachunków i ogółem do rozliczenia.", None),
    ("    Arkusze są chronione bez hasła – można wpisywać tylko w żółte pola. Żeby zmienić coś innego: Recenzja → Nie chroń arkusza.", None),
    ("5. Wydruk: arkusz „Raport” (Ctrl+P albo Plik → Eksportuj → PDF) mieści się na jednej stronie A4.", None),
    ("6. Druk delegacji: arkusz „Delegacja” (polecenie wyjazdu + rachunek kosztów podróży, 2 strony A4) wypełnia się sam z Kalkulatora.", None),
    ("    Noclegi wg rachunków i inne wydatki wpisz w tabelach w sekcji 4 Kalkulatora – każdy rachunek w osobnym wierszu (opis i kwota); sumy trafiają do podsumowania i druku.", None),
    ("    Noclegi wg rachunków zwracane są najwyżej do limitu: 20-krotność diety za każdą noc z rachunkiem (§ 8 ust. 1). Gdy rachunki są wyższe, do ogółem i druku trafia limit,", None),
    ("    chyba że w arkuszu „Ryczałty” (F6) zaznaczysz zgodę pracodawcy na wyższy koszt (§ 8 ust. 2).", None),
    ("7. Ryczałty: arkusz „Ryczałty” liczy je sam i przenosi do sekcji 4. Wpisz liczbę noclegów bez rachunku w każdej miejscowości (150% diety, § 8 ust. 3)", None),
    ("    i zaznacz, czy przysługuje ryczałt na komunikację miejscową (20% diety za każdą rozpoczętą dobę, § 9 – nie przy jeździe samochodem bez kosztów dojazdów).", None),
    ("8. Kilometrówka (opcja – zwykle wyłączona): przejazd samochodem, motocyklem lub motorowerem niebędącym własnością pracodawcy. W sekcji 3 ustaw „Kilometrówka” na „tak”,", None),
    ("    przy odcinku wybierz pojazd i wpisz km – koszt = km × stawka za 1 km (arkusz „Parametry”, stawki maksymalne z rozporządzenia, do zmiany). Jazdy na miejscu (np. hotel – klient)", None),
    ("    wpisz w tabeli „Jazdy na miejscu” – trafiają do „Dojazdy udokumentowane” (wtedy bez ryczałtu na komunikację miejscową). Na druku przy środku lokomocji pojawia się liczba km i stawka.", None),
    ("", None),
    ("Zasady obliczeń (§ 7 rozporządzenia MPiPS z 29.01.2013, t.j. Dz.U. 2023 poz. 2190)", f_bold),
    (f"• Dieta: {DIETA_ZL} zł za dobę podróży, liczona od rozpoczęcia podróży (wyjazdu) do powrotu (przyjazdu) po wykonaniu zadania.", None),
    ("• Podróż do 1 doby: mniej niż 8 h – dieta nie przysługuje; od 8 do 12 h – 50% diety; ponad 12 h – 100% diety.", None),
    ("• Podróż ponad dobę: za każdą pełną dobę 100% diety; za niepełną, rozpoczętą dobę: do 8 h – 50%, ponad 8 h – 100% diety.", None),
    ("• Zapewnione bezpłatnie posiłki pomniejszają dietę o: śniadanie 25%, obiad 50%, kolacja 25% stawki diety; dieta nie spada poniżej zera.", None),
    ("• Dieta nie przysługuje za podróż do miejscowości pobytu stałego lub czasowego pracownika ani przy zapewnionym bezpłatnym całodziennym wyżywieniu.", None),
    ("", None),
    ("Aktualizacja stawek: arkusz „Parametry” (dieta za dobę i procenty za posiłki).", f_bold),
    ("", None),
    ("Licencja MIT · Copyright (c) 2026 Krystian Rutkowski. Wolno używać, kopiować, zmieniać i rozpowszechniać, "
     "także komercyjnie, z zachowaniem tej informacji. Oprogramowanie dostarczane „tak jak jest”, bez żadnej gwarancji.", f_sub),
]
for i, (t, fnt) in enumerate(txt, start=1):
    ins[f"B{i}"] = t
    ins[f"B{i}"].font = fnt or f_norm

odblokuj_scalenia(wb)
wb._sheets = [kal, ryc, dele, rap, wyl, ins, par]
wb.active = 0
wb.save(OUT)
json.dump(F, open(os.path.join(HERE, "formulas_krajowa.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
json.dump({"E0": E0, "PR0": PR0, "PR1": PR1, "JM0": JM0, "WYL": "Wyliczenia", "R0": R0, "RN": RN, "KO0": KO0, "KT": KT, "RYCZ": ["F5:F6", f"E{RY0}:E{RY1}"], "OG": druk["OG"],
           **dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, MIEJ=MIEJ, SROD=SROD, WYJ=WYJ, POW=POW,
                  ZAMIESZK=ZAMIESZK, ZAL=ZAL, TERM=TERM, DOW=DOW),
           # pola wejściowe do przeniesienia danych (przenies_dane.ps1)
           "NO0": NO0, "IN0": IN0, "ETAPY": ETAPY,
           # pola wejściowe wg nazw – przenies_dane.ps1 kopiuje je też ze starszego układu (build/layout_krajowa_<wersja>.json)
           "POLA": {**dict(PRAC=PRAC, STAN=STAN, CEL=CEL, NR=NR, DPOL=DPOL, MIEJ=MIEJ, SROD=SROD, WYJ=WYJ, POW=POW,
                           ZAMIESZK=ZAMIESZK, ZAL=ZAL, TERM=TERM, DOW=DOW),
                    "ETAPY": f"C{E0}:H{E1}", "KM_ON": KMON.replace("$", ""), "PRZ_SROD": f"E{PR0}:E{PR1-1}", "PRZ_POJKM": f"F{PR0}:G{PR1-1}", "PRZ_KW": f"H{PR0}:H{PR1-1}",
                    "PRZ_RET_SROD": f"E{PR1}", "PRZ_RET_POJKM": f"F{PR1}:G{PR1}", "PRZ_RET_KW": f"H{PR1}",
                    "JAZDY_OPIS": f"C{JM0}:C{JM1}", "JAZDY_POJKM": f"F{JM0}:G{JM1}", "KM_STAWKI": KM_S.replace("$", ""), "DOJ": f"C{KO['Dojazdy udokumentowane']}",
                    "NOC_OPIS": f"B{NO0}:B{NO1}", "NOC": f"C{NO0}:C{NO1}", "INNE_OPIS": f"B{IN0}:B{IN1}", "INNE": f"C{IN0}:C{IN1}",
                    "RY_SET": "Ryczałty!F5:F6", "RY_NOC": f"Ryczałty!E{RY0}:E{RY1}"}},
          open(os.path.join(HERE, "layout_krajowa.json"), "w", encoding="utf-8"), indent=0)
print("ok", len(F), "formulas; R0", R0, "KO0", KO0, "KT", KT)
