'=============================================================================
' SAP GUI Scripting - Szablon pobierania danych do Excela
' Wymagania:
'   1. SAP GUI zainstalowany na komputerze
'   2. Wlaczone SAP GUI Scripting:
'      SAP GUI -> Opcje -> Dostepnosc i skrypty -> Skrypty
'      Zaznacz "Wlacz skryptowanie" i odznacz ostrzezenia
'   3. W VBA: Tools -> References -> "SAP GUI Scripting API"
'      (mozna uzyc tez Late Binding - nie wymaga referencji)
'=============================================================================

Option Explicit

'-----------------------------------------------------------------------------
' KONFIGURACJA - dostosuj do srodowiska
'-----------------------------------------------------------------------------
Const SAP_SERVER    As String = "twoj_serwer"   ' np. "sap-prod.firma.pl"
Const SAP_SYSTEM_NR As String = "00"            ' numer systemu (2 cyfry)
Const SAP_CLIENT    As String = "100"           ' mandant
Const SAP_USER      As String = ""              ' jesli puste - pytaj uzytkownika
Const SAP_PASSWORD  As String = ""              ' jesli puste - pytaj uzytkownika
Const SAP_LANGUAGE  As String = "PL"            ' jezyk logowania

'-----------------------------------------------------------------------------
' GLOWNA PROCEDURA
'-----------------------------------------------------------------------------
Sub PobierzDaneZSAP()

    Dim sapApp     As Object
    Dim sapConn    As Object
    Dim sapSession As Object
    Dim wsOutput   As Worksheet

    ' Przygotuj arkusz wynikowy
    Set wsOutput = PrzygotujArkuszWynikowy("Dane z SAP")

    ' Polacz z SAP
    If Not PolaczZSAP(sapApp, sapConn, sapSession) Then
        MsgBox "Nie udalo sie polaczyc z SAP. Sprawdz konfiguracje i sprobuj ponownie.", vbCritical
        Exit Sub
    End If

    ' -----------------------------------------------------------------------
    ' PRZYKLAD: Pobieranie danych z transakcji SE16 (przegladarka tabel)
    ' Zmien ponizszy kod pod swoja transakcje
    ' -----------------------------------------------------------------------
    PobierzDaneSE16 sapSession, wsOutput, "MARA", 100

    ' Alternatywne przyklady (odkomentuj ktory potrzebujesz):
    ' PobierzDaneME2M  sapSession, wsOutput   ' ME2M  - zamowienia
    ' PobierzDaneVA05  sapSession, wsOutput   ' VA05  - zlecenia sprzedazy
    ' PobierzPrzezEksportPliku sapSession, wsOutput   ' eksport do TXT

    MsgBox "Gotowe! Dane zostaly pobrane do arkusza '" & wsOutput.Name & "'.", vbInformation

End Sub

'-----------------------------------------------------------------------------
' POLACZENIE Z SAP GUI (Late Binding - nie wymaga referencji)
'-----------------------------------------------------------------------------
Private Function PolaczZSAP(ByRef sapApp As Object, _
                             ByRef sapConn As Object, _
                             ByRef sapSession As Object) As Boolean
    On Error GoTo BladPolaczenia

    ' Podlacz do juz otwartej instancji SAP GUI
    sapApp = GetObject("SAPGUI")
    sapApp = sapApp.GetScriptingEngine

    If sapApp.Connections.Count = 0 Then
        If Not ZalogujDoSAP(sapApp, sapConn) Then
            PolaczZSAP = False
            Exit Function
        End If
    Else
        Set sapConn = sapApp.Connections(0)
    End If

    Set sapSession = sapConn.Sessions(0)
    PolaczZSAP = True
    Exit Function

BladPolaczenia:
    MsgBox "Blad polaczenia z SAP GUI:" & vbNewLine & Err.Description, vbCritical
    PolaczZSAP = False
End Function

'-----------------------------------------------------------------------------
' LOGOWANIE DO SAP (gdy brak aktywnej sesji)
'-----------------------------------------------------------------------------
Private Function ZalogujDoSAP(sapApp As Object, ByRef sapConn As Object) As Boolean
    On Error GoTo BladLogowania

    Dim sUser As String
    Dim sPass As String

    sUser = SAP_USER
    sPass = SAP_PASSWORD

    If sUser = "" Then sUser = InputBox("Podaj login SAP:", "Logowanie do SAP")
    If sUser = "" Then ZalogujDoSAP = False: Exit Function

    If sPass = "" Then sPass = InputBox("Podaj haslo SAP:", "Logowanie do SAP")
    If sPass = "" Then ZalogujDoSAP = False: Exit Function

    Set sapConn = sapApp.OpenConnection( _
        "/H/" & SAP_SERVER & "/S/32" & SAP_SYSTEM_NR, True)

    Dim sapSession As Object
    Set sapSession = sapConn.Sessions(0)

    With sapSession
        .FindById("wnd[0]/usr/txtRSYST-MANDT").Text = SAP_CLIENT
        .FindById("wnd[0]/usr/txtRSYST-BNAME").Text = sUser
        .FindById("wnd[0]/usr/pwdRSYST-BCODE").Text = sPass
        .FindById("wnd[0]/usr/txtRSYST-LANGU").Text = SAP_LANGUAGE
        .FindById("wnd[0]").SendVKey 0   ' Enter
    End With

    ZalogujDoSAP = True
    Exit Function

BladLogowania:
    MsgBox "Blad logowania do SAP:" & vbNewLine & Err.Description, vbCritical
    ZalogujDoSAP = False
End Function

'-----------------------------------------------------------------------------
' PRZYKLAD: Pobieranie danych z transakcji SE16 (przegladarka tabel)
'   tableName - nazwa tabeli SAP np. "MARA", "EKPO", "VBAP", "MKPF"
'   maxRows   - maksymalna liczba wierszy
'-----------------------------------------------------------------------------
Private Sub PobierzDaneSE16(session As Object, ws As Worksheet, _
                             tableName As String, maxRows As Long)
    On Error GoTo BladSE16

    session.StartTransaction "SE16"

    session.FindById("wnd[0]/usr/ctxtDATABROWSE-TABLENAME").Text = tableName
    session.FindById("wnd[0]").SendVKey 0   ' Enter

    session.FindById("wnd[0]/usr/txtMAX_SEL").Text = CStr(maxRows)
    session.FindById("wnd[0]").SendVKey 8   ' F8 - Wykonaj

    ' Pobierz siatke wynikow
    Dim grid As Object
    On Error Resume Next
    Set grid = session.FindById("wnd[0]/usr/cntlGRID1/shellcont/shell")
    On Error GoTo BladSE16

    If grid Is Nothing Then
        MsgBox "Nie znaleziono danych. Tabela moze byc pusta lub filtry sa zbyt restrykcyjne.", vbExclamation
        Exit Sub
    End If

    ' Skopiuj naglowki kolumn
    Dim col     As Integer
    Dim colName As String
    Dim colCount As Integer
    colCount = grid.ColumnCount

    For col = 0 To colCount - 1
        colName = grid.GetColumnTitles(grid.ColumnOrder(col))
        ws.Cells(1, col + 1).Value = colName
        ws.Cells(1, col + 1).Font.Bold = True
    Next col

    ' Skopiuj wiersze danych
    Dim row     As Long
    Dim rowCount As Long
    rowCount = grid.RowCount

    For row = 0 To rowCount - 1
        For col = 0 To colCount - 1
            colName = grid.ColumnOrder(col)
            ws.Cells(row + 2, col + 1).Value = grid.GetCellValue(row, colName)
        Next col
    Next row

    ws.Columns.AutoFit

    ' Cofnij do menu glownego
    session.FindById("wnd[0]").SendVKey 3   ' F3 = Back
    Exit Sub

BladSE16:
    MsgBox "Blad podczas pobierania danych z SE16:" & vbNewLine & Err.Description, vbExclamation
End Sub

'-----------------------------------------------------------------------------
' PRZYKLAD: Eksport listy SAP do pliku TXT, a nastepnie wczytanie do Excela
' Bardziej niezawodna metoda dla duzych zbiorow danych (> 10 000 wierszy)
'-----------------------------------------------------------------------------
Private Sub PobierzPrzezEksportPliku(session As Object, ws As Worksheet)
    On Error GoTo BladEksportu

    Dim localFile As String
    localFile = Environ("TEMP") & "\sap_export_" & Format(Now, "yyyymmdd_hhmmss") & ".txt"

    ' Tutaj uruchom transakcje i ustaw filtry, np.:
    ' session.StartTransaction "ME2M"
    ' session.FindById("wnd[0]/usr/...").Text = "..."
    ' session.FindById("wnd[0]").SendVKey 8   ' F8 - Wykonaj

    ' Eksport listy do pliku lokalnego (Ctrl+Shift+F9 lub przez menu)
    session.FindById("wnd[0]").SendVKey 45   ' System -> Lista -> Zapisz -> Plik lokalny
    session.FindById("wnd[1]/tbar[0]/btn[0]").Press   ' Tablicowo (bez formatowania)
    session.FindById("wnd[1]/usr/ctxtDY_PATH").Text = _
        Left(localFile, InStrRev(localFile, "\") - 1)
    session.FindById("wnd[1]/usr/ctxtDY_FILENAME").Text = _
        Mid(localFile, InStrRev(localFile, "\") + 1)
    session.FindById("wnd[1]/tbar[0]/btn[0]").Press   ' Generuj

    ' Wczytaj plik do Excela
    If Dir(localFile) <> "" Then
        WczytajPlikTXT ws, localFile, "|"   ' Separator: "|" lub Chr(9) (tabulator)
        Kill localFile
    Else
        MsgBox "Nie znaleziono pliku eksportu: " & localFile, vbExclamation
    End If

    Exit Sub

BladEksportu:
    MsgBox "Blad eksportu:" & vbNewLine & Err.Description, vbExclamation
End Sub

'-----------------------------------------------------------------------------
' HELPER: Wczytaj plik TXT z danymi SAP do arkusza
'-----------------------------------------------------------------------------
Private Sub WczytajPlikTXT(ws As Worksheet, filePath As String, separator As String)
    Dim fileNo  As Integer
    Dim lineStr As String
    Dim rowNum  As Long
    Dim fields  As Variant
    Dim col     As Integer

    fileNo = FreeFile
    rowNum = 1

    Open filePath For Input As #fileNo
    Do While Not EOF(fileNo)
        Line Input #fileNo, lineStr
        lineStr = Trim(lineStr)
        If Len(lineStr) > 0 Then
            If separator <> "" Then
                fields = Split(lineStr, separator)
                For col = 0 To UBound(fields)
                    ws.Cells(rowNum, col + 1).Value = Trim(fields(col))
                Next col
            Else
                ws.Cells(rowNum, 1).Value = lineStr
            End If
            rowNum = rowNum + 1
        End If
    Loop
    Close #fileNo

    ws.Columns.AutoFit

    ' Pogrub wiersz naglowkow
    ws.Rows(1).Font.Bold = True
End Sub

'-----------------------------------------------------------------------------
' HELPER: Przygotuj czysty arkusz wynikowy
'-----------------------------------------------------------------------------
Private Function PrzygotujArkuszWynikowy(sheetName As String) As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook

    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Sheets(sheetName).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = sheetName

    Set PrzygotujArkuszWynikowy = ws
End Function

'=============================================================================
' INSTRUKCJA UZYCIA
' ============================================================================
'
' KROK 1 - Wlacz SAP GUI Scripting:
'   SAP GUI -> klawisz Alt+F12 -> Opcje
'   -> Dostepnosc i skrypty -> Skrypty
'   -> Zaznacz "Wlacz skryptowanie"
'   -> Odznacz "Wyswietl ostrzezenie po uruchomieniu skryptu"
'
' KROK 2 - Import do Excela:
'   Otworz Excel -> Alt+F11 (VBA Editor)
'   -> File -> Import File -> wybierz ten plik (.bas)
'
' KROK 3 - Dostosuj stale na gorze pliku:
'   SAP_SERVER, SAP_SYSTEM_NR, SAP_CLIENT, SAP_LANGUAGE
'
' KROK 4 - Dostosuj transakcje w PobierzDaneZSAP():
'   Zmien "MARA" na nazwe tabeli/transakcji ktorej potrzebujesz
'
' KROK 5 - Uruchom: Alt+F8 -> PobierzDaneZSAP -> Uruchom
'
' WSKAZOWKA - nagrywanie skryptow SAP:
'   SAP GUI -> przycisk z kluczem (prawy gorny rog) -> Skrypt -> Nagraj
'   Wykonaj operacje w SAP, zatrzymaj nagrywanie.
'   Skopiuj nagrany kod VBScript i dostosuj do VBA:
'   - zmien "Set session" na zmienna sesji z tego szablonu
'   - usun linijki CreateObject("WScript.Shell") itp.
'=============================================================================
