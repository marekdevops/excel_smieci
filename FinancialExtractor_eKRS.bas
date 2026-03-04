Attribute VB_Name = "FinancialExtractor_eKRS"
Option Explicit
'
' ═══════════════════════════════════════════════════════════════════════════════
'  FinancialExtractor_eKRS.bas
'  Ekstrakcja danych finansowych z pliku XML (format e-KRS / Ministerstwo Finansów)
'  Wypełnia arkusz "Tabele 3" wartościami w mln PLN
'
'  Wymagania:
'    - Excel 2010 lub nowszy (Windows)
'    - MSXML2 (wbudowany w Windows – zero dodatkowych instalacji)
'    - Plik sprawozdania pobrany z systemu e-KRS (format JednostkaInna / JednostkaMala)
'
'  Użycie:
'    Alt+F8 → WczytajEKRS → Uruchom
' ═══════════════════════════════════════════════════════════════════════════════

' ─── Stałe konfiguracyjne ────────────────────────────────────────────────────
Private Const SHEET_NAME  As String  = "Tabele 3"
Private Const COL_CURR    As Integer = 6        ' Kolumna F – rok bieżący
Private Const COL_PREV    As Integer = 5        ' Kolumna E – rok ubiegły
Private Const PLN_TO_MLN  As Double  = 0.000001 ' Przelicznik: PLN → mln PLN

' ─── Wiersze szablonu "Tabele 3" ─────────────────────────────────────────────
Private Const ROW_REVENUE        As Integer = 7
Private Const ROW_COGS           As Integer = 9
Private Const ROW_EBITDA         As Integer = 10  ' obliczone: EBIT + Amortyzacja
Private Const ROW_DEPRECIATION   As Integer = 12
Private Const ROW_EBIT           As Integer = 13
Private Const ROW_EBT            As Integer = 15
Private Const ROW_NET_PROFIT     As Integer = 17
Private Const ROW_FIXED_ASSETS   As Integer = 20
Private Const ROW_WNIP           As Integer = 21
Private Const ROW_PPE            As Integer = 22
Private Const ROW_LT_INVEST      As Integer = 23
Private Const ROW_CURRENT_ASSETS As Integer = 24
Private Const ROW_INVENTORIES    As Integer = 25
Private Const ROW_RECEIVABLES    As Integer = 26
Private Const ROW_CASH           As Integer = 27
Private Const ROW_TOTAL_ASSETS   As Integer = 29
Private Const ROW_EQUITY         As Integer = 32
Private Const ROW_LT_LIABILITIES As Integer = 33
Private Const ROW_DT_TAX         As Integer = 34
Private Const ROW_LT_FIN_LIAB    As Integer = 35
Private Const ROW_ST_LIABILITIES As Integer = 36
Private Const ROW_ST_FIN_LIAB    As Integer = 37
Private Const ROW_TRADE_PAY      As Integer = 38
Private Const ROW_NET_DEBT       As Integer = 40  ' obliczone: ZobFin_LT + ZobFin_ST - Gotówka
Private Const ROW_OCF            As Integer = 42
Private Const ROW_CFI            As Integer = 43
Private Const ROW_CFF            As Integer = 44


' ═══════════════════════════════════════════════════════════════════════════════
'  GŁÓWNA PROCEDURA
' ═══════════════════════════════════════════════════════════════════════════════

Public Sub WczytajEKRS()

    ' ── 1. Wybór pliku ─────────────────────────────────────────────────────────
    Dim xmlPath As String
    xmlPath = Application.GetOpenFilename( _
        "Pliki XML e-KRS (*.xml),*.xml", , _
        "Wybierz plik sprawozdania finansowego e-KRS")

    If xmlPath = "False" Then Exit Sub   ' Użytkownik kliknął Anuluj

    ' ── 2. Załaduj XML przez MSXML2 (wbudowany w Windows) ─────────────────────
    Dim xml As Object
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    xml.async = False
    xml.validateOnParse = False

    If Not xml.Load(xmlPath) Then
        MsgBox "Błąd wczytywania pliku XML:" & vbCrLf & vbCrLf & _
               xml.parseError.reason & vbCrLf & vbCrLf & _
               "Upewnij się, że plik pochodzi z systemu e-KRS MF.", _
               vbCritical, "Błąd ładowania XML"
        Exit Sub
    End If

    Dim root As Object
    Set root = xml.documentElement

    ' ── 3. Metadane: rok i nazwa spółki ────────────────────────────────────────
    Dim naglowek As Object
    Set naglowek = FindByPath(root, "Naglowek")

    Dim yearCurr As Integer, yearPrev As Integer
    Dim okresDo As String
    okresDo = NodeText(naglowek, "OkresDo")     ' np. "2024-12-31"
    If Len(okresDo) >= 4 Then
        yearCurr = CInt(Left(okresDo, 4))
    Else
        yearCurr = Year(Now)
    End If
    yearPrev = yearCurr - 1

    Dim companyName As String
    Dim wprow As Object
    Set wprow = FindByPath(root, "WprowadzenieDoSprawozdaniaFinansowego")
    companyName = NodeText(wprow, "P_1.P_1A.NazwaFirmy")

    ' ── 4. Pobierz arkusz docelowy ─────────────────────────────────────────────
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Nie znaleziono arkusza """ & SHEET_NAME & """ w tym skoroszycie." & vbCrLf & _
               "Upewnij się, że makro uruchamiasz z pliku szablonu EXCEL - TEMPLATE.xlsx.", _
               vbCritical, "Brak arkusza"
        Exit Sub
    End If

    ' ── 5. Inicjalizacja logu ──────────────────────────────────────────────────
    Dim logOK()  As String : ReDim logOK(0 To 60)
    Dim logMiss() As String : ReDim logMiss(0 To 60)
    Dim cntOK As Integer : cntOK = 0
    Dim cntMiss As Integer : cntMiss = 0

    ' Nazwa spółki w wierszu 1
    If Len(companyName) > 0 Then
        ws.Cells(1, 1).Value = "SPOLKA: " & companyName
    End If

    ' ── 6. BILANS – AKTYWA ─────────────────────────────────────────────────────
    Dim bilans As Object, aktywa As Object, pasywa As Object
    Set bilans = FindByPath(root, "Bilans")

    If Not bilans Is Nothing Then
        Set aktywa = FindByPath(bilans, "Aktywa")
        Set pasywa = FindByPath(bilans, "Pasywa")
    End If

    If Not aktywa Is Nothing Then
        '                        węzeł    ścieżka                                   wiersz               etykieta
        WP ws, aktywa, ".",                                    ROW_TOTAL_ASSETS,   "Aktywa razem",                   yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_A",                             ROW_FIXED_ASSETS,   "Aktywa trwale (razem)",          yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_A.Aktywa_A_I",                 ROW_WNIP,           "WNiP",                           yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_A.Aktywa_A_II",                ROW_PPE,            "Rzeczowe aktywa trwale",         yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_A.Aktywa_A_IV",                ROW_LT_INVEST,      "LT inwestycje finansowe",        yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_B",                             ROW_CURRENT_ASSETS, "Aktywa obrotowe (razem)",        yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_B.Aktywa_B_I",                 ROW_INVENTORIES,    "Zapasy",                         yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_B.Aktywa_B_II",                ROW_RECEIVABLES,    "Naleznosci handlowe",            yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, aktywa, "Aktywa_B.Aktywa_B_III.Aktywa_B_III_1.Aktywa_B_III_1_C", _
                                                               ROW_CASH,           "Srodki pieniezne",               yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
    Else
        logMiss(cntMiss) = "  Bilans/Aktywa – nie znaleziono sekcji"
        cntMiss = cntMiss + 1
    End If

    ' ── 7. BILANS – PASYWA ─────────────────────────────────────────────────────
    If Not pasywa Is Nothing Then
        WP ws, pasywa, "Pasywa_A",                                                 ROW_EQUITY,         "Kapital wlasny",                 yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_I.Pasywa_B_I_1",                        ROW_DT_TAX,         "Rezerwa odr. podatek doch.",     yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_II",                                     ROW_LT_LIABILITIES, "Zobowiazania dlugoterminowe",    yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_II",                                     ROW_LT_FIN_LIAB,    "Zobowiazania finansowe LT",      yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_III",                                    ROW_ST_LIABILITIES, "Zobowiazania krotkoterminowe",   yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_III.Pasywa_B_III_1",                    ROW_ST_FIN_LIAB,    "Zobowiazania finansowe ST",      yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        WP ws, pasywa, "Pasywa_B.Pasywa_B_III.Pasywa_B_III_3.Pasywa_B_III_3_D",  ROW_TRADE_PAY,      "Zobowiazania handlowe",          yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
    Else
        logMiss(cntMiss) = "  Bilans/Pasywa – nie znaleziono sekcji"
        cntMiss = cntMiss + 1
    End If

    ' ── 8. RACHUNEK ZYSKÓW I STRAT ─────────────────────────────────────────────
    Dim rzis As Object, rzisVar As Object, varName As String
    Set rzis = FindByPath(root, "RZiS")

    If Not rzis Is Nothing Then
        Set rzisVar = FindByPath(rzis, "RZiSPor")
        If Not rzisVar Is Nothing Then
            varName = "RZiSPor"
        Else
            Set rzisVar = FindByPath(rzis, "RZiSKalk")
            varName = "RZiSKalk"
        End If

        If Not rzisVar Is Nothing Then
            If varName = "RZiSPor" Then
                ' ── Wariant PORÓWNAWCZY ─────────────────────────────────────────
                WP ws, rzisVar, "A",     ROW_REVENUE,      "Przychody ze sprzedazy",         yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "B",     ROW_COGS,         "Koszty dzial. operacyjnej",      yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "B.B_I", ROW_DEPRECIATION, "Amortyzacja (z RZiS B.B_I)",    yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "F",     ROW_EBIT,         "EBIT",                           yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "I",     ROW_EBT,          "EBT",                            yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "L",     ROW_NET_PROFIT,   "Zysk netto",                     yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
            Else
                ' ── Wariant KALKULACYJNY ────────────────────────────────────────
                WP ws, rzisVar, "A",     ROW_REVENUE,      "Przychody ze sprzedazy",         yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "B",     ROW_COGS,         "Koszt wlasny sprzedazy",         yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "I",     ROW_EBIT,         "EBIT",                           yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "N",     ROW_EBT,          "EBT",                            yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                WP ws, rzisVar, "P",     ROW_NET_PROFIT,   "Zysk netto",                     yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
                ' Amortyzacja: w wariancie kalk. nie ma w RZiS – pobieramy z CF (poniżej)
            End If
        Else
            logMiss(cntMiss) = "  RZiS – nie znaleziono sekcji RZiSPor ani RZiSKalk"
            cntMiss = cntMiss + 1
        End If
    Else
        logMiss(cntMiss) = "  RZiS – nie znaleziono sekcji"
        cntMiss = cntMiss + 1
    End If

    ' ── 9. RACHUNEK PRZEPŁYWÓW PIENIĘŻNYCH ────────────────────────────────────
    Dim cf As Object, cfVar As Object
    Set cf = FindByPath(root, "RachPrzeplywow")

    If Not cf Is Nothing Then
        Set cfVar = FindByPath(cf, "PrzeplywyPosr")    ' metoda pośrednia
        If cfVar Is Nothing Then
            Set cfVar = FindByPath(cf, "PrzeplywyBezp") ' metoda bezpośrednia
        End If

        If Not cfVar Is Nothing Then
            ' Amortyzacja z CF – wymagana gdy wariant kalkulacyjny (brak w RZiS)
            If IsEmpty(ws.Cells(ROW_DEPRECIATION, COL_CURR)) Or _
               ws.Cells(ROW_DEPRECIATION, COL_CURR).Value = 0 Then
                WP ws, cfVar, "A.A_II.A_II_1", ROW_DEPRECIATION, "Amortyzacja (z CF)", yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
            End If

            WP ws, cfVar, "A.A_III", ROW_OCF, "OCF",  yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
            WP ws, cfVar, "B.B_III", ROW_CFI, "CFI",  yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
            WP ws, cfVar, "C.C_III", ROW_CFF, "CFF",  yearCurr, yearPrev, logOK, cntOK, logMiss, cntMiss
        Else
            logMiss(cntMiss) = "  Cash Flow – nie znaleziono PrzeplywyPosr ani PrzeplywyBezp"
            cntMiss = cntMiss + 1
        End If
    Else
        logMiss(cntMiss) = "  RachPrzeplywow – nie znaleziono sekcji"
        cntMiss = cntMiss + 1
    End If

    ' ── 10. WARTOŚCI OBLICZONE ─────────────────────────────────────────────────
    Dim ebitA  As Double, ebitB  As Double
    Dim deprA  As Double, deprB  As Double
    Dim ltFinA As Double, ltFinB As Double
    Dim stFinA As Double, stFinB As Double
    Dim cashA  As Double, cashB  As Double

    ebitA  = SafeVal(ws.Cells(ROW_EBIT,        COL_CURR))
    ebitB  = SafeVal(ws.Cells(ROW_EBIT,        COL_PREV))
    deprA  = SafeVal(ws.Cells(ROW_DEPRECIATION, COL_CURR))
    deprB  = SafeVal(ws.Cells(ROW_DEPRECIATION, COL_PREV))
    ltFinA = SafeVal(ws.Cells(ROW_LT_FIN_LIAB, COL_CURR))
    ltFinB = SafeVal(ws.Cells(ROW_LT_FIN_LIAB, COL_PREV))
    stFinA = SafeVal(ws.Cells(ROW_ST_FIN_LIAB, COL_CURR))
    stFinB = SafeVal(ws.Cells(ROW_ST_FIN_LIAB, COL_PREV))
    cashA  = SafeVal(ws.Cells(ROW_CASH,        COL_CURR))
    cashB  = SafeVal(ws.Cells(ROW_CASH,        COL_PREV))

    ' EBITDA = EBIT + Amortyzacja (wartość bezwzględna)
    If ebitA <> 0 Or deprA <> 0 Then
        ws.Cells(ROW_EBITDA, COL_CURR).Value = Round(ebitA + Abs(deprA), 3)
        ws.Cells(ROW_EBITDA, COL_PREV).Value = Round(ebitB + Abs(deprB), 3)
        logOK(cntOK) = "  EBITDA                  → obliczone (EBIT + Amortyzacja)"
        cntOK = cntOK + 1
    End If

    ' Dług netto = ZobFin_LT + ZobFin_ST - Gotówka
    If ltFinA <> 0 Or stFinA <> 0 Then
        ws.Cells(ROW_NET_DEBT, COL_CURR).Value = Round(ltFinA + stFinA - cashA, 3)
        ws.Cells(ROW_NET_DEBT, COL_PREV).Value = Round(ltFinB + stFinB - cashB, 3)
        logOK(cntOK) = "  Dlug netto              → obliczony (ZobFin_LT + ZobFin_ST - Gotowka)"
        cntOK = cntOK + 1
    End If

    ' ── 11. RAPORT KOŃCOWY ─────────────────────────────────────────────────────
    Dim msg As String
    msg = "Spolka : " & companyName & vbCrLf
    msg = msg & "Okres  : " & yearCurr & " / " & yearPrev & vbCrLf
    msg = msg & "Wariant: " & IIf(Len(varName) > 0, varName, "nieznany") & vbCrLf
    msg = msg & String(50, Chr(196)) & vbCrLf
    msg = msg & "UZUPELNIONE : " & cntOK & " pol" & vbCrLf
    msg = msg & "POMINIETE   : " & cntMiss & " pol" & vbCrLf

    If cntMiss > 0 Then
        msg = msg & vbCrLf & "Brakujace pozycje:" & vbCrLf
        Dim i As Integer
        For i = 0 To cntMiss - 1
            msg = msg & logMiss(i) & vbCrLf
        Next i
    End If

    Dim icon As Integer
    icon = IIf(cntMiss = 0, vbInformation, vbExclamation)
    MsgBox msg, icon, "Ekstrakcja e-KRS zakonczona"

End Sub


' ═══════════════════════════════════════════════════════════════════════════════
'  FUNKCJE POMOCNICZE (prywatne)
' ═══════════════════════════════════════════════════════════════════════════════

' WP = WritePair – zapisuje KwotaA i KwotaB na arkusz, konwertując PLN → mln PLN
Private Sub WP(ws As Worksheet, parent As Object, nodePath As String, _
               row As Integer, label As String, _
               yearCurr As Integer, yearPrev As Integer, _
               ByRef logOK() As String,   ByRef cntOK As Integer, _
               ByRef logMiss() As String, ByRef cntMiss As Integer)

    Dim node As Object
    Set node = FindByPath(parent, nodePath)

    If node Is Nothing Then
        If cntMiss <= UBound(logMiss) Then
            logMiss(cntMiss) = "  R" & row & " | " & label & " – brak wezla XML"
            cntMiss = cntMiss + 1
        End If
        Exit Sub
    End If

    Dim kwA As Variant, kwB As Variant
    kwA = GetKwota(node, "KwotaA")
    kwB = GetKwota(node, "KwotaB")

    Dim written As Boolean : written = False

    If Not IsNull(kwA) Then
        ws.Cells(row, COL_CURR).Value = Round(CDbl(kwA) * PLN_TO_MLN, 3)
        written = True
    End If
    If Not IsNull(kwB) Then
        ws.Cells(row, COL_PREV).Value = Round(CDbl(kwB) * PLN_TO_MLN, 3)
        written = True
    End If

    If written Then
        If cntOK <= UBound(logOK) Then
            logOK(cntOK) = "  R" & row & " | " & label
            cntOK = cntOK + 1
        End If
    Else
        If cntMiss <= UBound(logMiss) Then
            logMiss(cntMiss) = "  R" & row & " | " & label & " – brak KwotaA/KwotaB"
            cntMiss = cntMiss + 1
        End If
    End If
End Sub

' GetKwota – pobiera wartość KwotaA lub KwotaB z bezpośrednich dzieci węzła
Private Function GetKwota(parent As Object, kwotaName As String) As Variant
    If parent Is Nothing Then
        GetKwota = Null
        Exit Function
    End If

    Dim child As Object
    For Each child In parent.ChildNodes
        If GetLocalName(child.NodeName) = kwotaName Then
            On Error Resume Next
            Dim v As Double
            v = CDbl(Trim(child.Text))
            If Err.Number = 0 Then
                GetKwota = v
            Else
                GetKwota = Null
            End If
            On Error GoTo 0
            Exit Function
        End If
    Next child
    GetKwota = Null
End Function

' FindByPath – przechodzi ścieżkę "A.B.C" w drzewie XML po lokalnych nazwach tagów
Private Function FindByPath(parent As Object, nodePath As String) As Object
    If parent Is Nothing Then
        Set FindByPath = Nothing
        Exit Function
    End If

    If nodePath = "." Or nodePath = "" Then
        Set FindByPath = parent
        Exit Function
    End If

    Dim parts() As String
    parts = Split(nodePath, ".")

    Dim curr As Object
    Set curr = parent

    Dim i As Integer
    For i = 0 To UBound(parts)
        Set curr = FindChild(curr, parts(i))
        If curr Is Nothing Then
            Set FindByPath = Nothing
            Exit Function
        End If
    Next i

    Set FindByPath = curr
End Function

' FindChild – szuka bezpośredniego dziecka po lokalnej nazwie tagu
Private Function FindChild(parent As Object, localName As String) As Object
    If parent Is Nothing Then
        Set FindChild = Nothing
        Exit Function
    End If

    Dim child As Object
    For Each child In parent.ChildNodes
        If GetLocalName(child.NodeName) = localName Then
            Set FindChild = child
            Exit Function
        End If
    Next child
    Set FindChild = Nothing
End Function

' GetLocalName – zwraca lokalną nazwę tagu: "ns:Bilans" → "Bilans"
Private Function GetLocalName(fullName As String) As String
    Dim pos As Integer
    pos = InStr(fullName, ":")
    If pos > 0 Then
        GetLocalName = Mid(fullName, pos + 1)
    Else
        GetLocalName = fullName
    End If
End Function

' NodeText – pobiera tekst węzła ze ścieżki (pusta gdy nie istnieje)
Private Function NodeText(parent As Object, nodePath As String) As String
    Dim node As Object
    Set node = FindByPath(parent, nodePath)
    If node Is Nothing Then
        NodeText = ""
    Else
        NodeText = Trim(node.Text)
    End If
End Function

' SafeVal – bezpieczne odczytanie wartości liczbowej komórki (0 gdy pusta)
Private Function SafeVal(cell As Object) As Double
    If IsEmpty(cell.Value) Or IsNull(cell.Value) Then
        SafeVal = 0
    Else
        On Error Resume Next
        SafeVal = CDbl(cell.Value)
        If Err.Number <> 0 Then SafeVal = 0
        On Error GoTo 0
    End If
End Function
