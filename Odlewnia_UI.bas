Attribute VB_Name = "Odlewnia_UI"
Option Compare Database
Option Explicit

' =============================================================================
' Modul VBA: Odlewnia_UI.bas
' Projekt:   Odlewnia - wytopy (Odlewnia_Wytopy.accdb)
'
' Cel:
'   Automatyczne utworzenie w bazie Microsoft Access:
'     1. Podformularzy:
'          - sfrm_Probki        (probki pobrane dla biezacego wytopu)
'          - sfrm_WynikiAnalizy (wyniki analizy chemicznej z zakresem normy)
'          - sfrm_Odlewy        (odlewy wykonane z biezacego wytopu)
'     2. Formularza glownego:
'          - frm_Wytopy_Glowny  (lista wytopow + szczegoly + dodawanie/edycja
'                                + podformularze + przyciski raportow Q1-Q4)
'     3. Czterech raportow powiazanych z zapisanymi kwerendami:
'          - rpt_Q1_Wytopy_Poza_Norma
'          - rpt_Q2_Suma_Ton_Wg_Gatunku
'          - rpt_Q3_Srednia_Temp_Na_Piecu
'          - rpt_Q4_Wytopy_Bez_Probki
'
' Sposob uzycia w Microsoft Access:
'   1. Otworz plik Odlewnia_Wytopy.accdb.
'   2. Nacisnij Alt + F11 (Edytor VBA).
'   3. Menu: Plik -> Importuj plik... -> wybierz Odlewnia_UI.bas.
'   4. Ustaw kursor w procedurze UtworzCalyInterfejsOdlewni i nacisnij F5
'      (lub w oknie Immediate Ctrl+G wpisz: UtworzCalyInterfejsOdlewni).
' =============================================================================

Private Const COLOR_HEADER_BG As Long = 2899536     ' Ciemny granat/grafit (#2C3E50 -> BGR)
Private Const COLOR_HEADER_FG As Long = 16777215    ' Bialy
Private Const COLOR_ACCENT_BG As Long = 14803425    ' Jasnoszary (#E1E1E1)
Private Const COLOR_TEXT_DARK As Long = 2105376     ' Ciemnoszary (#202020)
Private Const TWIPS_PER_CM As Long = 567


Public Sub UtworzCalyInterfejsOdlewni()
    On Error GoTo ErrHandler

    Application.Echo False

    ' 1. Podformularze
    UtworzPodformularzProbki
    UtworzPodformularzWyniki
    UtworzPodformularzOdlewy

    ' 2. Raporty (Q1 - Q4)
    UtworzRaportZKwerendy "rpt_Q1_Wytopy_Poza_Norma", "Q1_Wytopy_Poza_Norma", _
        "RAPORT Q1: Wytopy ze skladem chemicznym poza norma", True
    UtworzRaportZKwerendy "rpt_Q2_Suma_Ton_Wg_Gatunku", "Q2_Suma_Ton_Wg_Gatunku", _
        "RAPORT Q2: Zestawienie masy wytopionego stopu (tony) wg gatunku", False
    UtworzRaportZKwerendy "rpt_Q3_Srednia_Temp_Na_Piecu", "Q3_Srednia_Temp_Na_Piecu", _
        "RAPORT Q3: Srednia temperatura spustu na poszczegolnych piecach", True
    UtworzRaportZKwerendy "rpt_Q4_Wytopy_Bez_Probki", "Q4_Wytopy_Bez_Probki", _
        "RAPORT Q4: Wytopy bez pobranej probki laboratoryjnej", True

    ' 3. Formularz glowny master-detail
    UtworzFormularzGlownyWytopy

    Application.Echo True

    DoCmd.OpenForm "frm_Wytopy_Glowny", acNormal
    MsgBox "Interfejs odlewni (formularz glowny, 3 podformularze i 4 raporty) zostal utworzony pomyslnie!", _
           vbInformation, "Odlewnia - wytopy"
    Exit Sub

ErrHandler:
    Application.Echo True
    MsgBox "Blad podczas tworzenia interfejsu (" & Err.Number & "): " & Err.Description, _
           vbCritical, "Odlewnia - wytopy"
End Sub


Private Sub UsunObiektJesliIstnieje(ByVal objType As AcObjectType, ByVal objName As String)
    On Error Resume Next
    DoCmd.Close objType, objName, acSaveNo
    DoCmd.DeleteObject objType, objName
    Err.Clear
End Sub


' =============================================================================
' Podformularz 1: Probki
' =============================================================================
Private Sub UtworzPodformularzProbki()
    Dim frm As Form
    Dim ctl As Control
    Dim nazwa As String
    nazwa = "sfrm_Probki"

    UsunObiektJesliIstnieje acForm, nazwa
    Set frm = CreateForm
    frm.RecordSource = "Probki"
    frm.DefaultView = 2 ' Datasheet (Arkusz danych)
    frm.NavigationButtons = False
    frm.Caption = "Probki"

    DodajPoleArkusza frm, "kod_probki", "Kod probki", 0
    DodajPoleArkusza frm, "data_pobrania", "Data pobrania", 1
    DodajPoleArkusza frm, "typ_probki", "Typ probki", 2
    Set ctl = DodajPoleArkusza(frm, "id_wytopu", "ID wytopu", 3)
    ctl.ColumnHidden = True

    DoCmd.Save acForm, frm.Name
    DoCmd.Close acForm, frm.Name, acSaveYes
    DoCmd.Rename nazwa, acForm, frm.Name
End Sub


' =============================================================================
' Podformularz 2: Wyniki analizy chemicznej wraz z zakresem normy
' =============================================================================
Private Sub UtworzPodformularzWyniki()
    Dim frm As Form
    Dim ctl As Control
    Dim nazwa As String
    Dim sql As String
    nazwa = "sfrm_WynikiAnalizy"

    sql = "SELECT w.id AS id_wytopu, p.kod_probki, wa.pierwiastek, " & _
          "wa.zawartosc_procent, sn.min_procent, sn.max_procent, " & _
          "IIf(wa.zawartosc_procent < sn.min_procent, 'PONIZEJ MIN', " & _
          "IIf(wa.zawartosc_procent > sn.max_procent, 'POWYZEJ MAX', 'OK')) AS ocena " & _
          "FROM ((Wytopy AS w " & _
          "INNER JOIN Probki AS p ON p.id_wytopu = w.id) " & _
          "INNER JOIN WynikiAnalizy AS wa ON wa.id_probki = p.id) " & _
          "INNER JOIN SkladnikiNormy AS sn ON sn.id_gatunku = w.id_gatunku " & _
          "WHERE sn.pierwiastek = wa.pierwiastek " & _
          "ORDER BY p.kod_probki, wa.pierwiastek;"

    UsunObiektJesliIstnieje acForm, nazwa
    Set frm = CreateForm
    frm.RecordSource = sql
    frm.DefaultView = 2 ' Datasheet
    frm.AllowAdditions = False
    frm.AllowDeletions = False
    frm.AllowEdits = False
    frm.NavigationButtons = False
    frm.Caption = "Wyniki analizy chemicznej"

    Set ctl = DodajPoleArkusza(frm, "id_wytopu", "ID wytopu", 0)
    ctl.ColumnHidden = True
    DodajPoleArkusza frm, "kod_probki", "Kod probki", 1
    DodajPoleArkusza frm, "pierwiastek", "Pierwiastek", 2
    DodajPoleArkusza frm, "zawartosc_procent", "Wynik [%]", 3
    DodajPoleArkusza frm, "min_procent", "Norma min [%]", 4
    DodajPoleArkusza frm, "max_procent", "Norma max [%]", 5
    DodajPoleArkusza frm, "ocena", "Status", 6

    DoCmd.Save acForm, frm.Name
    DoCmd.Close acForm, frm.Name, acSaveYes
    DoCmd.Rename nazwa, acForm, frm.Name
End Sub


' =============================================================================
' Podformularz 3: Odlewy z wytopu
' =============================================================================
Private Sub UtworzPodformularzOdlewy()
    Dim frm As Form
    Dim ctl As Control
    Dim nazwa As String
    nazwa = "sfrm_Odlewy"

    UsunObiektJesliIstnieje acForm, nazwa
    Set frm = CreateForm
    frm.RecordSource = "Odlewy"
    frm.DefaultView = 2 ' Datasheet
    frm.NavigationButtons = False
    frm.Caption = "Odlewy z wytopu"

    DodajPoleArkusza frm, "nazwa_odlewu", "Nazwa odlewu", 0
    DodajPoleArkusza frm, "liczba_sztuk", "Liczba sztuk", 1
    DodajPoleArkusza frm, "masa_jednostkowa_kg", "Masa jedn. [kg]", 2
    DodajPoleArkusza frm, "status_kontroli", "Status kontroli", 3
    Set ctl = DodajPoleArkusza(frm, "id_wytopu", "ID wytopu", 4)
    ctl.ColumnHidden = True

    DoCmd.Save acForm, frm.Name
    DoCmd.Close acForm, frm.Name, acSaveYes
    DoCmd.Rename nazwa, acForm, frm.Name
End Sub


Private Function DodajPoleArkusza( _
    ByVal frm As Form, _
    ByVal fieldName As String, _
    ByVal captionText As String, _
    ByVal rowIdx As Integer _
) As Control
    Dim txt As Control
    Dim lbl As Control
    Set txt = CreateControl(frm.Name, acTextBox, acDetail, "", fieldName, 2500, rowIdx * 400, 2500, 320)
    txt.Name = "txt_" & fieldName
    Set lbl = CreateControl(frm.Name, acLabel, acDetail, txt.Name, captionText, 100, rowIdx * 400, 2200, 320)
    lbl.Name = "lbl_" & fieldName
    Set DodajPoleArkusza = txt
End Function


' =============================================================================
' Formularz glowny: frm_Wytopy_Glowny (lista + szczegoly + edycja + raporty)
' =============================================================================
Private Sub UtworzFormularzGlownyWytopy()
    Dim frm As Form
    Dim ctl As Control
    Dim lbl As Control
    Dim nazwa As String
    Dim tmpName As String
    Dim y As Long
    Dim xRight As Long
    Dim codeStr As String

    nazwa = "frm_Wytopy_Glowny"
    UsunObiektJesliIstnieje acForm, nazwa

    Set frm = CreateForm
    tmpName = frm.Name

    frm.RecordSource = "Wytopy"
    frm.Caption = "Odlewnia - Rejestr Wytopow"
    frm.DefaultView = 0 ' Single Form
    frm.ScrollBars = 3
    frm.RecordSelectors = True
    frm.NavigationButtons = True
    frm.Width = 23 * TWIPS_PER_CM
    frm.HasModule = True

    ' Wlacz naglowek i stopke formularza
    DoCmd.RunCommand acCmdFormHdrFtr

    ' --- Naglowek formularza ---
    frm.Section(acHeader).Height = 1.6 * TWIPS_PER_CM
    frm.Section(acHeader).BackColor = COLOR_HEADER_BG

    Set lbl = CreateControl(tmpName, acLabel, acHeader, "", _
        "ODLEWNIA - REJESTR WYTOPOW I KONTROLI SKLADU", 200, 180, 12500, 500)
    lbl.FontName = "Segoe UI"
    lbl.FontSize = 14
    lbl.FontBold = True
    lbl.ForeColor = COLOR_HEADER_FG

    ' Przyciski raportow Q1-Q4 w naglowku
    DodajPrzycisk tmpName, acHeader, "btn_Q1", "Q1: Poza norma", 13000, 180, 2350, 480
    DodajPrzycisk tmpName, acHeader, "btn_Q2", "Q2: Tony/gatunek", 15500, 180, 2450, 480
    DodajPrzycisk tmpName, acHeader, "btn_Q3", "Q3: Temp. piecow", 18100, 180, 2350, 480
    DodajPrzycisk tmpName, acHeader, "btn_Q4", "Q4: Bez probki", 20600, 180, 2250, 480

    ' --- Sekcja szczegolow ---
    frm.Section(acDetail).Height = 14.5 * TWIPS_PER_CM

    ' Lewa kolumna: lista wszystkich wytopow do szybkiego wyboru
    Set lbl = CreateControl(tmpName, acLabel, acDetail, "", _
        "Lista wytopow (kliknij, aby przejsc):", 200, 150, 7200, 320)
    lbl.FontBold = True
    lbl.FontName = "Segoe UI"

    Set ctl = CreateControl(tmpName, acListBox, acDetail, "", "", 200, 500, 7600, 7200)
    ctl.Name = "lst_Wytopy"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT w.id, w.numer_wytopu, Format(w.data_wytopu,'yyyy-mm-dd') AS data_w, " & _
                    "g.kod_gatunku, pc.symbol " & _
                    "FROM (Wytopy AS w INNER JOIN GatunkiStopow AS g ON w.id_gatunku = g.id) " & _
                    "INNER JOIN Piece AS pc ON w.id_pieca = pc.id " & _
                    "ORDER BY w.data_wytopu DESC, w.numer_wytopu DESC;"
    ctl.BoundColumn = 1
    ctl.ColumnCount = 5
    ctl.ColumnHeads = True
    ctl.ColumnWidths = "0cm;2.6cm;2.4cm;2.9cm;2.6cm"
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 9

    ' Prawa kolumna: szczegoly i edycja biezacego wytopu
    xRight = 8200
    y = 150

    Set lbl = CreateControl(tmpName, acLabel, acDetail, "", _
        "Szczegoly wytopu (dodawanie / edycja):", xRight, y, 6500, 340)
    lbl.FontBold = True
    lbl.FontName = "Segoe UI"
    lbl.FontSize = 11

    ' Przyciski CRUD dla wytopu
    DodajPrzycisk tmpName, acDetail, "btn_Nowy", "+ Nowy wytop", xRight + 6700, y, 2400, 420
    DodajPrzycisk tmpName, acDetail, "btn_Zapisz", "Zapisz", xRight + 9250, y, 1800, 420
    DodajPrzycisk tmpName, acDetail, "btn_Usun", "Usun", xRight + 11200, y, 1600, 420

    y = 700
    DodajPoleSzczegolow tmpName, "numer_wytopu", "Numer wytopu:", xRight, y, 3600
    DodajPoleSzczegolow tmpName, "data_wytopu", "Data i godz. spustu:", xRight + 6400, y, 3600
    frm.Controls("txt_data_wytopu").Format = "yyyy-mm-dd hh:nn"

    y = y + 520
    ' ComboBox: Gatunek stopu
    Set ctl = CreateControl(tmpName, acComboBox, acDetail, "", "id_gatunku", xRight + 2400, y, 3600, 340)
    ctl.Name = "cbo_id_gatunku"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT id, kod_gatunku, nazwa FROM GatunkiStopow ORDER BY kod_gatunku;"
    ctl.BoundColumn = 1
    ctl.ColumnCount = 3
    ctl.ColumnWidths = "0cm;2.8cm;5.0cm"
    ctl.LimitToList = True
    Set lbl = CreateControl(tmpName, acLabel, acDetail, ctl.Name, "Gatunek stopu:", xRight, y, 2300, 340)
    lbl.FontBold = True

    ' ComboBox: Piec
    Set ctl = CreateControl(tmpName, acComboBox, acDetail, "", "id_pieca", xRight + 8800, y, 3600, 340)
    ctl.Name = "cbo_id_pieca"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT id, symbol, nazwa, status FROM Piece ORDER BY symbol;"
    ctl.BoundColumn = 1
    ctl.ColumnCount = 4
    ctl.ColumnWidths = "0cm;2.6cm;4.5cm;2.0cm"
    ctl.LimitToList = True
    Set lbl = CreateControl(tmpName, acLabel, acDetail, ctl.Name, "Piec topielny:", xRight + 6400, y, 2300, 340)
    lbl.FontBold = True

    y = y + 520
    DodajPoleSzczegolow tmpName, "masa_kg", "Masa wytopu [kg]:", xRight, y, 3600
    DodajPoleSzczegolow tmpName, "temperatura_spustu", "Temp. spustu [C]:", xRight + 6400, y, 3600

    y = y + 520
    DodajPoleSzczegolow tmpName, "uwagi", "Uwagi technologiczne:", xRight, y, 10000

    ' Podformularz Probki (prawa czesc srodkowa)
    y = y + 600
    Set lbl = CreateControl(tmpName, acLabel, acDetail, "", "Probki pobrane z wytopu:", xRight, y, 4500, 300)
    lbl.FontBold = True
    Set ctl = CreateControl(tmpName, acSubform, acDetail, "", "", xRight, y + 320, 12400, 1850)
    ctl.Name = "sub_Probki"
    ctl.SourceObject = "Form.sfrm_Probki"
    ctl.LinkMasterFields = "id"
    ctl.LinkChildFields = "id_wytopu"

    ' Podformularz Wyniki analizy (prawa czesc pod probkami)
    y = y + 2300
    Set lbl = CreateControl(tmpName, acLabel, acDetail, "", "Wyniki analizy chemicznej (porownanie z norma):", xRight, y, 7000, 300)
    lbl.FontBold = True
    Set ctl = CreateControl(tmpName, acSubform, acDetail, "", "", xRight, y + 320, 12400, 2500)
    ctl.Name = "sub_Wyniki"
    ctl.SourceObject = "Form.sfrm_WynikiAnalizy"
    ctl.LinkMasterFields = "id"
    ctl.LinkChildFields = "id_wytopu"

    ' Podformularz Odlewy (dolna sekcja na pelna szerokosc)
    Set lbl = CreateControl(tmpName, acLabel, acDetail, "", "Odlewy wykonane z wytopu:", 200, 7900, 5000, 300)
    lbl.FontBold = True
    Set ctl = CreateControl(tmpName, acSubform, acDetail, "", "", 200, 8220, 20400, 2700)
    ctl.Name = "sub_Odlewy"
    ctl.SourceObject = "Form.sfrm_Odlewy"
    ctl.LinkMasterFields = "id"
    ctl.LinkChildFields = "id_wytopu"

    ' Kod obslugi zdarzen formularza
    codeStr = _
        "Option Compare Database" & vbCrLf & _
        "Option Explicit" & vbCrLf & vbCrLf & _
        "Private Sub lst_Wytopy_AfterUpdate()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    If Not IsNull(Me.lst_Wytopy) Then" & vbCrLf & _
        "        Me.RecordsetClone.FindFirst ""id = "" & CLng(Me.lst_Wytopy)" & vbCrLf & _
        "        If Not Me.RecordsetClone.NoMatch Then Me.Bookmark = Me.RecordsetClone.Bookmark" & vbCrLf & _
        "    End If" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub Form_Current()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    If Not IsNull(Me.id) Then Me.lst_Wytopy = Me.id" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub Form_AfterUpdate()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    Me.lst_Wytopy.Requery" & vbCrLf & _
        "    Me.sub_Wyniki.Requery" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub btn_Nowy_Click()" & vbCrLf & _
        "    On Error GoTo ErrH" & vbCrLf & _
        "    DoCmd.GoToRecord , , acNewRec" & vbCrLf & _
        "    Me.txt_numer_wytopu.SetFocus" & vbCrLf & _
        "    Exit Sub" & vbCrLf & _
        "ErrH: MsgBox Err.Description, vbExclamation" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub btn_Zapisz_Click()" & vbCrLf & _
        "    On Error GoTo ErrH" & vbCrLf & _
        "    If Me.Dirty Then Me.Dirty = False" & vbCrLf & _
        "    Me.lst_Wytopy.Requery" & vbCrLf & _
        "    MsgBox ""Zapisano dane wytopu."", vbInformation, ""Odlewnia""" & vbCrLf & _
        "    Exit Sub" & vbCrLf & _
        "ErrH: MsgBox ""Blad zapisu: "" & Err.Description, vbExclamation, ""Walidacja""" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub btn_Usun_Click()" & vbCrLf & _
        "    On Error GoTo ErrH" & vbCrLf & _
        "    If MsgBox(""Czy na pewno usunac biezacy wytop?"", vbYesNo + vbQuestion, ""Potwierdzenie"") = vbYes Then" & vbCrLf & _
        "        DoCmd.RunCommand acCmdDeleteRecord" & vbCrLf & _
        "        Me.lst_Wytopy.Requery" & vbCrLf & _
        "    End If" & vbCrLf & _
        "    Exit Sub" & vbCrLf & _
        "ErrH: MsgBox ""Nie mozna usunac wytopu (integralnosci referencyjna - istnieja powiazane probki lub odlewy): "" & Err.Description, vbExclamation" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub btn_Q1_Click(): DoCmd.OpenReport ""rpt_Q1_Wytopy_Poza_Norma"", acViewPreview: End Sub" & vbCrLf & _
        "Private Sub btn_Q2_Click(): DoCmd.OpenReport ""rpt_Q2_Suma_Ton_Wg_Gatunku"", acViewPreview: End Sub" & vbCrLf & _
        "Private Sub btn_Q3_Click(): DoCmd.OpenReport ""rpt_Q3_Srednia_Temp_Na_Piecu"", acViewPreview: End Sub" & vbCrLf & _
        "Private Sub btn_Q4_Click(): DoCmd.OpenReport ""rpt_Q4_Wytopy_Bez_Probki"", acViewPreview: End Sub"

    frm.Module.DeleteLines 1, frm.Module.CountOfLines
    frm.Module.InsertLines 1, codeStr

    ' Powiazanie zdarzen z procedurami w module formularza
    frm.OnCurrent = "[Event Procedure]"
    frm.AfterUpdate = "[Event Procedure]"
    frm.Controls("lst_Wytopy").AfterUpdate = "[Event Procedure]"
    frm.Controls("btn_Nowy").OnClick = "[Event Procedure]"
    frm.Controls("btn_Zapisz").OnClick = "[Event Procedure]"
    frm.Controls("btn_Usun").OnClick = "[Event Procedure]"
    frm.Controls("btn_Q1").OnClick = "[Event Procedure]"
    frm.Controls("btn_Q2").OnClick = "[Event Procedure]"
    frm.Controls("btn_Q3").OnClick = "[Event Procedure]"
    frm.Controls("btn_Q4").OnClick = "[Event Procedure]"

    DoCmd.Save acForm, tmpName
    DoCmd.Close acForm, tmpName, acSaveYes
    DoCmd.Rename nazwa, acForm, tmpName
End Sub


Private Sub DodajPoleSzczegolow( _
    ByVal formName As String, _
    ByVal fieldName As String, _
    ByVal labelText As String, _
    ByVal xLeft As Long, _
    ByVal yTop As Long, _
    ByVal fieldWidth As Long _
)
    Dim txt As Control
    Dim lbl As Control
    Set txt = CreateControl(formName, acTextBox, acDetail, "", fieldName, xLeft + 2400, yTop, fieldWidth, 340)
    txt.Name = "txt_" & fieldName
    txt.FontName = "Segoe UI"
    Set lbl = CreateControl(formName, acLabel, acDetail, txt.Name, labelText, xLeft, yTop, 2300, 340)
    lbl.FontName = "Segoe UI"
    lbl.FontBold = True
End Sub


Private Sub DodajPrzycisk( _
    ByVal formName As String, _
    ByVal sec As AcSection, _
    ByVal btnName As String, _
    ByVal captionText As String, _
    ByVal xLeft As Long, _
    ByVal yTop As Long, _
    ByVal w As Long, _
    ByVal h As Long _
)
    Dim btn As Control
    Set btn = CreateControl(formName, acCommandButton, sec, "", "", xLeft, yTop, w, h)
    btn.Name = btnName
    btn.Caption = captionText
    btn.FontName = "Segoe UI"
    btn.FontSize = 9
    btn.FontBold = True
End Sub


' =============================================================================
' Generator sformatowanych raportow Accessa dla kwerend Q1 - Q4
' =============================================================================
Private Sub UtworzRaportZKwerendy( _
    ByVal reportName As String, _
    ByVal queryName As String, _
    ByVal reportTitle As String, _
    ByVal landscape As Boolean _
)
    Dim rpt As Report
    Dim qdf As DAO.QueryDef
    Dim fld As DAO.Field
    Dim ctl As Control
    Dim tmpName As String
    Dim usableWidth As Long
    Dim colWidth As Long
    Dim xPos As Long
    Dim i As Integer

    UsunObiektJesliIstnieje acReport, reportName

    Set qdf = CurrentDb.QueryDefs(queryName)
    Set rpt = CreateReport
    tmpName = rpt.Name

    rpt.RecordSource = queryName
    rpt.Caption = reportTitle

    If landscape Then
        rpt.Printer.Orientation = acPRORLandscape
        usableWidth = 25 * TWIPS_PER_CM
    Else
        rpt.Printer.Orientation = acPRORPortrait
        usableWidth = 17.5 * TWIPS_PER_CM
    End If

    rpt.Width = usableWidth

    ' Wlacz naglowek/stopke raportu oraz strony
    DoCmd.RunCommand acCmdReportHdrFtr

    ' Naglowek raportu
    rpt.Section(acHeader).Height = 1.4 * TWIPS_PER_CM
    rpt.Section(acHeader).BackColor = COLOR_HEADER_BG
    Set ctl = CreateReportControl(tmpName, acLabel, acHeader, "", reportTitle, 150, 180, usableWidth - 4000, 460)
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 13
    ctl.FontBold = True
    ctl.ForeColor = COLOR_HEADER_FG

    Set ctl = CreateReportControl(tmpName, acTextBox, acHeader, "", "=Format(Now(),'yyyy-mm-dd hh:nn')", _
        usableWidth - 3600, 220, 3400, 340)
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 9
    ctl.ForeColor = COLOR_HEADER_FG
    ctl.BackStyle = 0
    ctl.BorderStyle = 0
    ctl.TextAlign = 3 ' Right

    ' Naglowek strony + kolumny w sekcji szczegolow
    rpt.Section(acPageHeader).Height = 0.7 * TWIPS_PER_CM
    rpt.Section(acPageHeader).BackColor = COLOR_ACCENT_BG
    rpt.Section(acDetail).Height = 0.58 * TWIPS_PER_CM
    rpt.Section(acPageFooter).Height = 0.65 * TWIPS_PER_CM

    colWidth = (usableWidth - 200) \ qdf.Fields.Count
    xPos = 100

    For i = 0 To qdf.Fields.Count - 1
        Set fld = qdf.Fields(i)

        ' Etykieta kolumny
        Set ctl = CreateReportControl(tmpName, acLabel, acPageHeader, "", fld.Name, xPos, 60, colWidth - 60, 300)
        ctl.FontName = "Segoe UI"
        ctl.FontSize = 9
        ctl.FontBold = True
        ctl.ForeColor = COLOR_TEXT_DARK

        ' Pole danych
        Set ctl = CreateReportControl(tmpName, acTextBox, acDetail, "", fld.Name, xPos, 40, colWidth - 60, 280)
        ctl.FontName = "Segoe UI"
        ctl.FontSize = 9
        ctl.BorderStyle = 0
        ctl.CanGrow = True

        xPos = xPos + colWidth
    Next i

    ' Stopka strony: numeracja
    Set ctl = CreateReportControl(tmpName, acTextBox, acPageFooter, "", _
        "=""Strona "" & [Page] & "" z "" & [Pages]", usableWidth - 3500, 60, 3300, 280)
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 8
    ctl.BorderStyle = 0
    ctl.TextAlign = 3

    DoCmd.Save acReport, tmpName
    DoCmd.Close acReport, tmpName, acSaveYes
    DoCmd.Rename reportName, acReport, tmpName
End Sub
