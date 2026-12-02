"""Wspólne elementy kalkulatorów delegacji (zagranicznej – build.py, krajowej – build_krajowa.py):
style, helpery komórek, kwota słownie i druk delegacji (polecenie wyjazdu + rachunek kosztów podróży)."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.pagebreak import Break

FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_title = Font(name=FONT, size=16, bold=True, color="1F3864")
f_sub = Font(name=FONT, size=9, italic=True, color="595959")
f_sec = Font(name=FONT, size=11, bold=True, color="FFFFFF")
f_hdr = Font(name=FONT, size=9, bold=True, color="1F3864")
f_in = Font(name=FONT, size=10, color="0000FF")
f_link = Font(name=FONT, size=10, color="008000")
f_note = Font(name=FONT, size=8, italic=True, color="7F7F7F")
f_total = Font(name=FONT, size=11, bold=True)
fill_sec = PatternFill("solid", start_color="1F3864")
fill_hdr = PatternFill("solid", start_color="D9E1F2")
fill_in = PatternFill("solid", start_color="FFF2CC")
fill_tot = PatternFill("solid", start_color="E2EFDA")
fill_off = PatternFill("solid", start_color="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
DT = "dd.mm.yyyy hh:mm"
D = "dd.mm.yyyy"
M2 = '#,##0.00;-#,##0.00;"-"'
M4 = '#,##0.0000##;-#,##0.0000##;"-"'
ORANGE = "ED7D31"
o_m = Side(style="medium", color=ORANGE)
o_t = Side(style="thin", color=ORANGE)
p_err = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
f_err = Font(name=FONT, bold=True, color="9C0006")
f_off = Font(name=FONT, color="BFBFBF")
p_off = PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")

# daty do URL / tekstu budowane z YEAR/MONTH/DAY – TEXT(data,"yyyy-mm-dd") zależy od ustawień regionalnych
ymd = lambda d: f'YEAR({d})&"-"&RIGHT("0"&MONTH({d}),2)&"-"&RIGHT("0"&DAY({d}),2)'
dmy = lambda d: f'RIGHT("0"&DAY({d}),2)&"."&RIGHT("0"&MONTH({d}),2)&"."&YEAR({d})'


def przygotuj_arkusze(wb):
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        for row in ws.iter_rows(min_row=1, max_row=120, max_col=22):
            for c in row:
                c.font = f_norm


def sec(ws, row, text, last="O"):
    ws[f"B{row}"] = text
    for c in ws[f"B{row}:{last}{row}"][0]:
        c.fill = fill_sec
        c.font = f_sec
    ws.row_dimensions[row].height = 20


def hdr(ws, row, cols, labels, height=42):
    for c, l in zip(cols, labels):
        x = ws[f"{c}{row}"]
        x.value = l
        x.font = f_hdr
        x.fill = fill_hdr
        x.alignment = wrap_c
        x.border = box
    ws.row_dimensions[row].height = height


def inp(cell, value=None, fmt=None):
    """Pole wejściowe: żółte, niebieski tekst, odblokowane przy ochronie arkusza."""
    if value is not None:
        cell.value = value
    cell.font = f_in
    cell.fill = fill_in
    cell.border = box
    cell.protection = Protection(locked=False)
    if fmt:
        cell.number_format = fmt


def out(cell, fmt=None, bold=False):
    cell.font = f_bold if bold else f_norm
    cell.border = box
    if fmt:
        cell.number_format = fmt


def note(ws, ref, text):
    ws[ref] = text
    ws[ref].font = f_note
    ws[ref].alignment = Alignment(vertical="center", wrap_text=False)


def dv(ws, formula, ref, prompt=None):
    v = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=True,
                       errorTitle="Niepoprawna wartość", error="Wybierz wartość z listy.")
    if prompt:
        v.promptTitle, v.prompt, v.showInputMessage = "Podpowiedź", prompt, True
    ws.add_data_validation(v)
    for x in ref.split():
        v.add(x)


def wymagane(ws, ref):
    """Gruba pomarańczowa ramka wokół pola (także scalonego)."""
    rows = list(ws[ref if ":" in ref else f"{ref}:{ref}"])
    for i, row in enumerate(rows):
        for j, c in enumerate(row):
            b = c.border
            c.border = Border(left=o_m if j == 0 else b.left, right=o_m if j == len(row) - 1 else b.right,
                              top=o_m if i == 0 else b.top, bottom=o_m if i == len(rows) - 1 else b.bottom)


def blad(ws, rng, formula):
    """Czerwone podświetlenie pola z błędem (reguły dodawane przed wyszarzaniem mają pierwszeństwo)."""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=p_err, font=f_err))


def legenda(ws):
    ws["B3"] = "Legenda:"
    ws["B3"].font = f_sub
    ws["B3"].alignment = Alignment(horizontal="right", vertical="center")
    for ref, txt_, styl in (("C3", "wymagane", "req"), ("D3", "do wpisania (opcjonalne)", "opt"), ("E3", "liczy się samo", "out"),
                            ("F3", "błąd w danych", "err")):
        c = ws[ref]
        c.value = txt_
        c.font = Font(name=FONT, size=8, color="0000FF" if styl in ("req", "opt") else ("9C0006" if styl == "err" else "000000"))
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.fill = {"req": fill_in, "opt": fill_in, "out": PatternFill(fill_type=None), "err": PatternFill("solid", start_color="FFC7CE")}[styl]
        c.border = Border(left=o_m, right=o_m, top=o_m, bottom=o_m) if styl == "req" else box
    ws.row_dimensions[3].height = 16


def kontrola_e1(ws):
    """Komórka E1:H1 z komunikatem kontroli danych (zielona przy OK, czerwona przy błędzie)."""
    ws["D1"] = "Kontrola danych:"
    ws["D1"].font = f_bold
    ws["D1"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("E1:H1")
    ws["E1"].font = f_bold
    ws["E1"].alignment = Alignment(vertical="center")


def kontrola_e1_kolory(ws):
    ws.conditional_formatting.add("E1:H1", FormulaRule(formula=['$E$1="OK"'], fill=PatternFill("solid", start_color="C6EFCE"), font=Font(name=FONT, bold=True, color="006100")))
    ws.conditional_formatting.add("E1:H1", FormulaRule(formula=['$E$1<>"OK"'], fill=PatternFill("solid", start_color="FFC7CE"), font=Font(name=FONT, bold=True, color="9C0006")))


def kafelki(ws, F, kafle):
    """Kafelki z wynikiem (wiersze 1–2): lista (kol_od, kol_do, formuła etykiety, formuła wartości).
    Przy błędnych danych (E1 ≠ OK) zamiast kwoty pokazują „—”."""
    for c0, c1, lab, wart in kafle:
        ws.merge_cells(f"{c0}1:{c1}1")
        ws.merge_cells(f"{c0}2:{c1}2")
        F[f"{ws.title}!{c0}1"] = lab
        F[f"{ws.title}!{c0}2"] = f'=IF($E$1<>"OK","—",{wart[1:]})'
        for c in ws[f"{c0}1:{c1}1"][0]:
            c.fill = fill_sec
            c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
        for c in ws[f"{c0}2:{c1}2"][0]:
            c.fill = fill_tot
            c.font = Font(name=FONT, size=15, bold=True, color="1F3864")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.number_format = '#,##0.00 "zł"'
        ws[f"{c0}1"].border = Border(left=Side(style="medium", color="FFFFFF"))
        ws[f"{c0}2"].border = Border(left=Side(style="medium", color="FFFFFF"))
    ws.row_dimensions[1].height = 18
    ws.row_dimensions[2].height = 30


def odblokuj_scalenia(wb):
    """Scalone pole wejściowe musi być odblokowane w całości, inaczej ochrona arkusza blokuje wpis."""
    for ws in wb.worksheets:
        for mr in ws.merged_cells.ranges:
            if not ws.cell(mr.min_row, mr.min_col).protection.locked:
                for row in ws.iter_rows(min_row=mr.min_row, max_row=mr.max_row, min_col=mr.min_col, max_col=mr.max_col):
                    for c in row:
                        c.protection = Protection(locked=False)


def czas_pl(a, b):
    """Czas od a do b w dniach (formuła Excela) z uwzględnieniem zmiany czasu w Polsce.
    Daty i godziny wpisuje się czasem polskim (zegarowym); obie chwile przeliczane są na czas uniwersalny:
    czas letni od ostatniej niedzieli marca 2:00 do ostatniej niedzieli października 3:00 (UE: 1:00 UTC).
    Przykład: 25.10.2026 0:00 → 12:00 = 13 h, 29.03.2026 0:00 → 12:00 = 11 h."""
    lato = ('LAMBDA(t,LET(rok,YEAR(t),mar,DATE(rok,3,31),paz,DATE(rok,10,31),'
            'AND(t>=mar-MOD(WEEKDAY(mar,2),7)+2/24,t<paz-MOD(WEEKDAY(paz,2),7)+3/24)))')
    return f'LET(lato_pl,{lato},od_,{a},do_,{b},do_-od_-(lato_pl(do_)-lato_pl(od_))/24)'


def slownie(x, jedn=""):
    """Kwota słownie po polsku, np. 930,46 → „dziewięćset trzydzieści 46/100”; jedn wstawiana przed groszami.
    jedn jako krotka (1, 2–4, 5+) odmienia jednostkę jak tysiące: („złoty i”, „złote i”, „złotych i”) →
    „jeden złoty i”, „dwa złote i”, „pięć / dwanaście / dwadzieścia jeden złotych i”.
    Nazwy w LET nie mogą wyglądać jak adres komórki (np. w3, c, r)."""
    J = '{"","jeden","dwa","trzy","cztery","pięć","sześć","siedem","osiem","dziewięć"}'
    N = ('{"dziesięć","jedenaście","dwanaście","trzynaście","czternaście","piętnaście","szesnaście",'
         '"siedemnaście","osiemnaście","dziewiętnaście"}')
    T = ('{"","","dwadzieścia","trzydzieści","czterdzieści","pięćdziesiąt","sześćdziesiąt","siedemdziesiąt",'
         '"osiemdziesiąt","dziewięćdziesiąt"}')
    S = '{"","sto","dwieście","trzysta","czterysta","pięćset","sześćset","siedemset","osiemset","dziewięćset"}'
    return ('LET(x,ROUND(ABS(' + x + '),2),z,INT(x),g,ROUND((x-z)*100,0),'
            'tri,LAMBDA(v,LET(h,INT(v/100),t,INT(MOD(v,100)/10),u,MOD(v,10),'
            'INDEX(' + S + ',h+1)&" "&IF(t=1,INDEX(' + N + ',u+1),INDEX(' + T + ',t+1)&" "&INDEX(' + J + ',u+1)))),'
            'grp,LAMBDA(v,jd,dw,wl,IF(v=0,"",IF(v=1,jd,tri(v)&" "&'
            'IF(AND(MOD(v,10)>=2,MOD(v,10)<=4,OR(MOD(v,100)<10,MOD(v,100)>20)),dw,wl)))),'
            's,TRIM(grp(INT(z/10^6),"jeden milion","miliony","milionów")&" "&'
            'grp(INT(MOD(z,10^6)/1000),"jeden tysiąc","tysiące","tysięcy")&" "&tri(MOD(z,1000))),'
            'IF(z=0,"zero",s)&" ' + (jedn + " " if isinstance(jedn, str) and jedn else "") + '"&'
            + ('IF(z=1,"' + jedn[0] + '",IF(AND(MOD(z,10)>=2,MOD(z,10)<=4,OR(MOD(z,100)<10,MOD(z,100)>20)),"'
               + jedn[1] + '","' + jedn[2] + '"))&" "&' if isinstance(jedn, tuple) else "")
            + 'RIGHT("0"&g,2)&"/100")')


# ---------------- druk delegacji ----------------
DRUK_POZYCJE = ["Ryczałty za dojazdy", "Dojazdy udokumentowane", "Noclegi wg rachunków", "Noclegi – ryczałt",
                "Inne wydatki wg załączników"]


def druk_delegacji(dele, F, p):
    """Arkusz „Delegacja”: str. 1 polecenie wyjazdu służbowego, str. 2 rachunek kosztów podróży (wzór DELEGACJA.pdf).
    p – źródła danych w Kalkulatorze (formuły w składni angielskiej):
      pole: funkcja adres pola sekcji 1 → odwołanie (np. "C8" → "Kalkulator!$C$8"); pola: słownik PRAC, STAN, CEL,
            NR, DPOL, SROD, ZAL, TERM, DOW → adres; opcjonalnie DPRZED (data przedłożenia rachunku – pod „Niniejszy rachunek przedkładam”);
      uwaga: formuła ostrzeżenia w B1 (drukuje się przy błędnych danych);
      MIEJSCA, PRZYJ, WYJAZ: tablice (miejscowości etapów, przyjazd do nich, wyjazd z nich); AKTYWNE: warunek tablicowy
            wiersza etapu (do listy „do …”); N_ET: liczba etapów; DOM, START, KONIEC: miejscowość i chwile wyjazdu/powrotu;
      SRODKI, KOSZTY_PRZ: zakresy etapy + wiersz „Powrót” (środek lokomocji, koszt przejazdu w PLN); POWROT_IDX: indeks wiersza „Powrót”;
      DIETA: odwołanie do diety razem; KOSZTY: słownik pozycja (DRUK_POZYCJE) → odwołanie do kwoty w PLN."""
    for c, w in zip("ABCDEFGHI", [1, 15, 11.5, 7.5, 15, 11.5, 7.5, 15, 14.5]):
        dele.column_dimensions[c].width = w
    blk = Side(style="thin", color="000000")
    f_d = Font(name=FONT, size=10)
    f_ds = Font(name=FONT, size=7)
    DOTS = lambda n: ". " * n
    K = lambda a: p["pole"](p["pola"][a])
    # wartość z Kalkulatora albo kropki, gdy puste
    val = lambda ref, n: f'IF({ref}="","{DOTS(n)}",{ref})'
    START, KONIEC, DOM, MIEJSCA = p["START"], p["KONIEC"], p["DOM"], p["MIEJSCA"]

    def dtxt(ref, text=None, font=f_d, h="left", v="center", wrap=False, merge=None, formula=None):
        if merge:
            dele.merge_cells(merge)
        c = dele[ref]
        if text is not None:
            c.value = text
        if formula:
            F[f"Delegacja!{ref}"] = formula
        c.font = font
        c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
        return c

    def frame(rng, inner=False):
        """Obramowanie zakresu: tylko obwódka albo (inner=True) siatka."""
        rows = list(dele[rng if ":" in rng else f"{rng}:{rng}"])
        for i, row in enumerate(rows):
            for j, c in enumerate(row):
                if inner:
                    c.border = Border(left=blk, right=blk, top=blk, bottom=blk)
                else:
                    c.border = Border(left=blk if j == 0 else c.border.left, right=blk if j == len(row) - 1 else c.border.right,
                                      top=blk if i == 0 else c.border.top, bottom=blk if i == len(rows) - 1 else c.border.bottom)

    def hgt(rows, h):
        for r in rows:
            dele.row_dimensions[r].height = h

    # ostrzeżenie (drukuje się tylko przy błędnych danych)
    dtxt("B1", font=Font(name=FONT, size=9, bold=True, color="C00000"), merge="B1:I1", formula=p["uwaga"])

    # ===== strona 1: polecenie wyjazdu =====
    dtxt("F2", "STWIERDZENIE POBYTU SŁUŻBOWEGO", Font(name=FONT, size=9), h="center", merge="F2:I2")
    frame("F2:I2")
    frame("F3:I21")
    dtxt("B5", "Pieczątka wysyłającego", f_ds, h="center", v="bottom", merge="B5:E5")
    hgt(range(2, 6), 24)
    dtxt("B6", "POLECENIE WYJAZDU", Font(name=FONT, size=15, bold=True), h="center", merge="B6:E6")
    dtxt("B7", font=Font(name=FONT, size=15, bold=True), h="center", merge="B7:E7",
         formula=f'="SŁUŻBOWEGO Nr "&{val(K("NR"), 8)}')
    hgt([6, 7], 26)
    dtxt("B8", h="center", merge="B8:E8",
         formula=f'="z dnia "&IF({K("DPOL")}="","{DOTS(14)}",{dmy(K("DPOL"))})')
    dtxt("B10", merge="B10:E10", formula=f'="dla "&{val(K("PRAC"), 40)}')
    dtxt("B11", "(imię i nazwisko)", f_ds, h="center", v="top", merge="B11:E11")
    dtxt("B12", merge="B12:E12", formula=f'={val(K("STAN"), 44)}')
    dtxt("B13", "(stanowisko służbowe)", f_ds, h="center", v="top", merge="B13:E13")
    dtxt("B14", wrap=True, merge="B14:E14", formula=(
        f'="do "&IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER({MIEJSCA},{p["AKTYWNE"]}))),"{DOTS(40)}")'))
    dtxt("B15", merge="B15:E15", formula=(
        f'="na czas od "&IF(OR({START}="",{START}=0),"{DOTS(10)}",{dmy(START)})'
        f'&" do "&IF(OR({KONIEC}="",{KONIEC}=0),"{DOTS(10)}",{dmy(KONIEC)})'))
    dtxt("B16", wrap=True, v="top", merge="B16:E16", formula=f'="w celu "&{val(K("CEL"), 40)}')
    hgt([9], 10)
    hgt([10, 12, 15], 22)
    hgt([11, 13], 12)
    hgt([14], 34)
    hgt([16], 48)
    dtxt("B17", "środki lokomocji", v="top", merge="B17:E17")
    dtxt("B18", merge="B18:E18", formula=f'={val(K("SROD"), 30)}')
    hgt([17, 18], 18)
    dtxt("B20", f"{DOTS(7)}", h="center", v="bottom")
    dtxt("C20", f"{DOTS(12)}", h="center", v="bottom", merge="C20:E20")
    dtxt("B21", "data", f_ds, h="center", v="top")
    dtxt("C21", "podpis wysyłającego", f_ds, h="center", v="top", merge="C21:E21")
    hgt([19, 20], 20)
    frame("B6:E16")
    frame("B17:E18")
    frame("B19:E21")
    # linia cięcia
    for c in "ABCDEFGHI":
        dele[f"{c}23"].border = Border(bottom=Side(style="dashed", color="000000"))
    ZAL_T = f'IF(N({K("ZAL")})=0,"{DOTS(8)}",FIXED({K("ZAL")},2))'
    ZAL_S = f'IF(N({K("ZAL")})=0,"{DOTS(30)}",{slownie(K("ZAL"))})'
    dtxt("B25", wrap=True, merge="B25:I25", formula=(
        f'="Proszę o wypłacenie zaliczki w kwocie zł "&{ZAL_T}&" słownie zł "&{ZAL_S}'))
    dtxt("B26", merge="B26:I26", formula=(
        f'="na pokrycie wydatków zgodnie z poleceniem wyjazdu służbowego nr "&{val(K("NR"), 10)}'))
    hgt([25], 30)
    hgt([26], 20)
    dtxt("H28", DOTS(12), h="center", v="bottom", merge="H28:I28")
    dtxt("H29", "Podpis delegowanego", f_ds, h="center", v="top", merge="H29:I29")
    dtxt("B31", f"Zatwierdzono na zł {DOTS(8)} słownie zł {DOTS(40)}", merge="B31:I31")
    dtxt("B32", f"do wypłaty z sum {DOTS(14)}", merge="B32:I32")
    hgt([31, 32], 22)
    for c, l in zip("BCDEF", ["Część", "Dział", "Rozdział", "§", "Poz."]):
        dtxt(f"{c}35", l, Font(name=FONT, size=8), h="center")
    frame("B35:F36", inner=True)
    dtxt("G34", "Konto", Font(name=FONT, size=8), h="center", merge="G34:H34")
    dtxt("G35", "Wn", Font(name=FONT, size=8), h="center")
    dtxt("H35", "Ma", Font(name=FONT, size=8), h="center")
    dtxt("I34", "Nr dowodu", Font(name=FONT, size=8), h="center", merge="I34:I35")
    frame("G34:I36", inner=True)
    hgt([34, 35, 36], 16)
    dtxt("F38", DOTS(7), h="center", v="bottom")
    dtxt("G38", DOTS(14), h="center", v="bottom", merge="G38:I38")
    dtxt("F39", "data", f_ds, h="center", v="top")
    dtxt("G39", "podpisy sprawdzających", f_ds, h="center", v="top", merge="G39:I39")
    dtxt("I40", "str. 1", Font(name=FONT, size=8), h="right")

    # ===== strona 2: rachunek kosztów podróży =====
    P2 = 41
    dtxt(f"B{P2}", "RACHUNEK KOSZTÓW PODRÓŻY", Font(name=FONT, size=13, bold=True), h="center", merge=f"B{P2}:I{P2}")
    hgt([P2], 30)
    H1, H2 = P2 + 2, P2 + 3
    f8 = Font(name=FONT, size=8)
    dtxt(f"B{H1}", "W Y J A Z D", f8, h="center", merge=f"B{H1}:D{H1}")
    dtxt(f"E{H1}", "P R Z Y J A Z D", f8, h="center", merge=f"E{H1}:G{H1}")
    dtxt(f"H{H1}", "Środki lokomocji*)", f8, h="center", merge=f"H{H1}:H{H2}")
    dtxt(f"I{H1}", "Koszty przejazdu", f8, h="center")
    for c, l in zip("BCDEFGI", ["miejscowość", "data", "godz.", "miejscowość", "data", "godz.", "zł i gr"]):
        dtxt(f"{c}{H2}", l, f8, h="center")
    NT = max(8, p["POWROT_IDX"])   # wiersze trasy: dom → miejscowości → dom (co najmniej 8, jak na wzorze druku)
    T0, T1 = H2 + 1, H2 + NT
    frame(f"B{H1}:I{T1}", inner=True)
    hgt(range(T0, T1 + 1), 17)
    for i in range(1, NT + 1):
        r = T0 + i - 1
        L = (f'LET(n,{p["N_ET"]},i,{i},p,{MIEJSCA},dom,{DOM},pocz,{START},kon,{KONIEC},puste,OR(n=0,i>n+1),'
             f'prz,{p["PRZYJ"]},wyj,{p["WYJAZ"]},')
        # trasa: dom → miejscowość 1 → … → miejscowość n → dom
        wyj_dt = 'IF(i=1,pocz,INDEX(wyj,i-1))'
        prz_dt = 'IF(i<=n,INDEX(prz,i),kon)'
        F[f"Delegacja!B{r}"] = f'={L}IF(puste,"",IF(i=1,dom,INDEX(p,i-1))))'
        F[f"Delegacja!E{r}"] = f'={L}IF(puste,"",IF(i<=n,INDEX(p,i),dom)))'
        for cd, ch, e in (("C", "D", wyj_dt), ("F", "G", prz_dt)):
            F[f"Delegacja!{cd}{r}"] = f'={L}v,IF(puste,0,N({e})),IF(v=0,"",INT(v)))'
            F[f"Delegacja!{ch}{r}"] = f'={L}v,IF(puste,0,N({e})),IF(v=0,"",MOD(v,1)))'
            dele[f"{cd}{r}"].number_format = "dd.mm.yyyy"
            dele[f"{ch}{r}"].number_format = "hh:mm"
        idx = f"IF(i<=n,i,{p['POWROT_IDX']})"
        F[f"Delegacja!H{r}"] = f'={L}s,IF(puste,"",INDEX({p["SRODKI"]},{idx})&""),IF(puste,"",IF(s="",{K("SROD")}&"",s)))'
        F[f"Delegacja!I{r}"] = f'={L}IF(puste,"",INDEX({p["KOSZTY_PRZ"]},{idx})))'
        dele[f"I{r}"].number_format = M2
        for c in "BCDEFGHI":
            dele[f"{c}{r}"].font = Font(name=FONT, size=8)
            dele[f"{c}{r}"].alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)

    # zestawienie kosztów (prawa strona) i pola sprawdzających (lewa strona)
    Z = T1 + 1
    pozycje = ["Ryczałty za dojazdy", "Dojazdy udokumentowane", "Razem przejazdy, dojazdy", "Diety",
               "Noclegi wg rachunków", "Noclegi – ryczałt", "Inne wydatki wg załączników"]
    for i, l in enumerate(pozycje):
        r = Z + i
        dtxt(f"F{r}", l, f8, merge=f"F{r}:H{r}")
        frame(f"F{r}:H{r}")
        dele[f"I{r}"].number_format = M2
        dele[f"I{r}"].font = f8
        frame(f"I{r}")
    hgt(range(Z, Z + 7), 15)
    RAZ, DIET, OG = Z + 2, Z + 3, Z + 7
    F[f"Delegacja!I{RAZ}"] = f"=SUM(I{T0}:I{T1},I{Z},I{Z+1})"
    F[f"Delegacja!I{DIET}"] = f"={p['DIETA']}"
    for r_, poz in ((Z, "Ryczałty za dojazdy"), (Z + 1, "Dojazdy udokumentowane"), (Z + 4, "Noclegi wg rachunków"),
                    (Z + 5, "Noclegi – ryczałt"), (Z + 6, "Inne wydatki wg załączników")):
        F[f"Delegacja!I{r_}"] = f'=IF({p["KOSZTY"][poz]}="","",{p["KOSZTY"][poz]})'
    dele[f"I{DIET}"].font = Font(name=FONT, size=8, bold=True)
    dtxt(f"B{Z}", "Rachunek sprawdzono pod względem", f8, h="center", merge=f"B{Z}:E{Z+1}")
    dtxt(f"B{Z+2}", "Merytorycznym", f8, h="center", merge=f"B{Z+2}:C{Z+3}")
    dtxt(f"D{Z+2}", "Formalnym\ni rachunkowym", f8, h="center", wrap=True, merge=f"D{Z+2}:E{Z+3}")
    for a, b in (("B", "C"), ("D", "E")):
        dtxt(f"{a}{Z+5}", f"{DOTS(5)}   {DOTS(6)}", f8, h="center", v="bottom", merge=f"{a}{Z+5}:{b}{Z+5}")
        dtxt(f"{a}{Z+6}", "Data            podpis", f_ds, h="center", v="top", merge=f"{a}{Z+6}:{b}{Z+6}")
        frame(f"{a}{Z+2}:{b}{Z+3}")
        frame(f"{a}{Z+4}:{b}{Z+6}")
    frame(f"B{Z}:E{Z+1}")
    # Ogółem + słownie
    dtxt(f"F{OG}", "Ogółem", Font(name=FONT, size=9, bold=True), h="right", merge=f"F{OG}:H{OG}")
    dtxt(f"F{OG+1}", "Słownie złotych:", f8, v="top", merge=f"F{OG+1}:H{OG+5}")
    dtxt(f"I{OG}", font=Font(name=FONT, size=10, bold=True), h="right", v="top",
         formula=f"=SUM(I{RAZ},I{DIET},I{DIET+1}:I{DIET+3})")
    dtxt(f"I{OG+1}", font=Font(name=FONT, size=10), h="center", v="top", wrap=True, merge=f"I{OG+1}:I{OG+5}",
         formula=f'=IF(N(I{OG})=0,"",{slownie(f"I{OG}", ("złoty i", "złote i", "złotych i"))})')   # puste przy 0 (pusty druk)
    dele[f"I{OG}"].number_format = M2
    frame(f"F{OG}:H{OG+5}")
    frame(f"I{OG}:I{OG+5}")
    dtxt(f"B{OG}", f"Zatwierdzono na zł {DOTS(10)}", f8, h="center", merge=f"B{OG}:E{OG}")
    dtxt(f"B{OG+1}", f"słownie {DOTS(32)}", f8, merge=f"B{OG+1}:E{OG+1}")
    dtxt(f"B{OG+2}", DOTS(40), f8, merge=f"B{OG+2}:E{OG+2}")
    dtxt(f"B{OG+4}", f"{DOTS(7)}        {DOTS(16)}", f8, h="center", v="bottom", merge=f"B{OG+4}:E{OG+4}")
    dtxt(f"B{OG+5}", "data                              podpisy zatwierdzających", f_ds, h="center", v="top", merge=f"B{OG+5}:E{OG+5}")
    frame(f"B{OG}:E{OG+5}")
    hgt(range(OG, OG + 6), 17)
    # zaliczka / do wypłaty
    ZW = OG + 6
    dtxt(f"F{ZW}", "Załączam", f8, v="top")
    dtxt(f"F{ZW+1}", font=f_ds, h="center", v="bottom", formula=f'=IF(N({K("DOW")})=0,"{DOTS(5)}",{K("DOW")})&" dowodów"')
    dtxt(f"G{ZW}", "Pobrano zaliczkę", f8, merge=f"G{ZW}:H{ZW}")
    dtxt(f"G{ZW+1}", "Do wypłaty - zwrotu", f8, merge=f"G{ZW+1}:H{ZW+1}")
    F[f"Delegacja!I{ZW}"] = f'=IF(N({K("ZAL")})=0,"",{K("ZAL")})'
    F[f"Delegacja!I{ZW+1}"] = f"=I{OG}-N(I{ZW})"
    for r in (ZW, ZW + 1):
        dele[f"I{r}"].number_format = M2
        dele[f"I{r}"].font = Font(name=FONT, size=9, bold=(r == ZW + 1))
        frame(f"G{r}:H{r}")
        frame(f"I{r}")
    frame(f"F{ZW}:F{ZW+1}")
    dtxt(f"F{ZW+2}", "Niniejszy rachunek przedkładam", f8, v="top", merge=f"F{ZW+2}:I{ZW+2}")
    # data przedłożenia rachunku (opcjonalnie: pole DPRZED w p["pola"]; brak/puste → kropki)
    dprz = K("DPRZED") if "DPRZED" in p["pola"] else None
    dtxt(f"F{ZW+4}", None if dprz else DOTS(10), f8, h="center", v="bottom", merge=f"F{ZW+4}:G{ZW+4}",
         formula=f'=IF({dprz}="","{DOTS(10)}",{dmy(dprz)})' if dprz else None)
    dtxt(f"H{ZW+4}", DOTS(12), f8, h="center", v="bottom", merge=f"H{ZW+4}:I{ZW+4}")
    dtxt(f"F{ZW+5}", "data", f_ds, h="center", v="top", merge=f"F{ZW+5}:G{ZW+5}")
    dtxt(f"H{ZW+5}", "podpis", f_ds, h="center", v="top", merge=f"H{ZW+5}:I{ZW+5}")
    frame(f"F{ZW+2}:I{ZW+5}")
    dtxt(f"B{ZW+1}", f"Kwituję odbiór zł {DOTS(12)}", f8, merge=f"B{ZW+1}:E{ZW+1}")
    dtxt(f"B{ZW+2}", f"Słownie zł {DOTS(30)}", f8, merge=f"B{ZW+2}:E{ZW+2}")
    dtxt(f"B{ZW+3}", DOTS(40), f8, merge=f"B{ZW+3}:E{ZW+3}")
    dtxt(f"B{ZW+4}", f"{DOTS(8)}        {DOTS(14)}", f8, h="center", v="bottom", merge=f"B{ZW+4}:E{ZW+4}")
    dtxt(f"B{ZW+5}", "data                              podpis", f_ds, h="center", v="top", merge=f"B{ZW+5}:E{ZW+5}")
    frame(f"B{ZW}:E{ZW+5}")
    hgt(range(ZW, ZW + 6), 17)
    # oświadczenie o zaliczce
    OS = ZW + 7
    dtxt(f"B{OS}", wrap=True, v="top", merge=f"B{OS}:I{OS+1}", formula=(
        f'="Zaliczkę w kwocie zł "&{ZAL_T}&"   słownie zł "&{ZAL_S}&"   otrzymałem i zobowiązuję się rozliczyć z niej '
        f'w terminie "&IF(N({K("TERM")})=0,". . . .",{K("TERM")})&" dni po zakończeniu podróży, upoważniając równocześnie '
        f'zakład pracy do potrącenia kwoty nierozliczonej zaliczki z najbliższej wypłaty wynagrodzenia."'))
    hgt([OS, OS + 1], 22)
    dtxt(f"B{OS+3}", h="center", v="bottom", merge=f"B{OS+3}:D{OS+3}", formula=f'={val(K("PRAC"), 24)}')
    dtxt(f"G{OS+3}", DOTS(22), h="center", v="bottom", merge=f"G{OS+3}:I{OS+3}")
    dtxt(f"B{OS+4}", "imię i nazwisko delegowanego", f_ds, h="center", v="top", merge=f"B{OS+4}:D{OS+4}")
    dtxt(f"G{OS+4}", "data i podpis delegowanego", f_ds, h="center", v="top", merge=f"G{OS+4}:I{OS+4}")
    hgt([OS + 3], 28)
    dtxt(f"B{OS+6}", ("*) Wymienić środek lokomocji, klasę, rodzaj biletu (bezpłatny, ulgowy, normalny). W podróżach przy użyciu "
                      "własnych środków lokomocji (samochód, motocykl, motorower) podać również ilość km i stawkę za 1 km."),
         f_ds, wrap=True, v="top", merge=f"B{OS+6}:I{OS+7}")
    DL = OS + 9
    dtxt(f"I{DL}", "str. 2", Font(name=FONT, size=8), h="right")

    dele.row_breaks.append(Break(id=P2 - 1))
    dele.print_area = f"A1:I{DL}"
    dele.page_setup.paperSize = dele.PAPERSIZE_A4
    dele.page_setup.orientation = "portrait"
    dele.page_setup.scale = 84
    dele.print_options.horizontalCentered = True
    dele.page_margins.left = dele.page_margins.right = 0.4
    dele.page_margins.top = 0.5
    dele.page_margins.bottom = 0.4
    return {"OG": OG}
