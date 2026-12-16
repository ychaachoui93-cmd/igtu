Attribute VB_Name = "InstallationMono"
Option Explicit
Public Sub InstallerMonabanq()
    Dim projet As Object, f As Object, m As Object, c As Object, sh As Worksheet
    On Error GoTo fail
    If ThisWorkbook.FileFormat <> 52 Then Err.Raise 5, , "Enregistrez le modèle au format .xlsm avant installation."
    Set sh = ThisWorkbook.Worksheets("Configuration")
    If sh.Range("H2").Value <> "Acceptation" Or ThisWorkbook.Worksheets.Count <> 5 Then Err.Raise 5, , "Utilisez le modèle MONABANQ fourni."
    Set projet = ThisWorkbook.VBProject
    For Each c In projet.VBComponents
        If c.Name <> "InstallationMono" And c.Type <> 100 Then Err.Raise 5, , "Utilisez une copie vierge du modèle fourni."
    Next
    If projet.VBComponents(ThisWorkbook.CodeName).CodeModule.CountOfLines > 1 Then Err.Raise 5, , "Le classeur contient déjà du code."
    Set f = projet.VBComponents.Add(3)
    f.Name = "frmMonabanqX"
    f.Properties("Caption") = "MONABANQ"
    Set c = f.Designer.Controls.Add("Forms.TextBox.1", "txtDossier", True)
    Set c = f.Designer.Controls.Add("Forms.TextBox.1", "txtCommentaire", True)
    Set c = f.Designer.Controls.Add("Forms.Label.1", "lblResume", True)
    Set c = f.Designer.Controls.Add("Forms.ComboBox.1", "cboTache", True)
    Set c = f.Designer.Controls.Add("Forms.ComboBox.1", "cboTypologie", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdAjouter", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdTerminer", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdModifier", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdSupprimer", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdEnregistrer", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdDashboard", True)
    Set c = f.Designer.Controls.Add("Forms.CommandButton.1", "cmdFermer", True)
    Set c = f.Designer.Controls.Add("Forms.ListBox.1", "lstRecap", True)
    Set c = f.Designer.Controls.Add("Forms.ListBox.1", "lstDMT", True)
    f.CodeModule.AddFromString CodeFormulaire()
    Set m = projet.VBComponents.Add(1)
    m.Name = "modMonabanqX"
    m.CodeModule.AddFromString CodeModuleMono()
    Set m = projet.VBComponents.Add(1)
    m.Name = "modDashboardMonabanq01"
    m.CodeModule.AddFromString CodeDashboard()
    projet.VBComponents(ThisWorkbook.CodeName).CodeModule.AddFromString CodeClasseur()
    ThisWorkbook.Worksheets("DATA_Temp").Visible = xlSheetVeryHidden
    ThisWorkbook.Save
    MsgBox "Installation terminée. Fermez puis rouvrez le classeur.", vbInformation
    Exit Sub
fail:
    MsgBox Err.Description & vbCrLf & "Vérifiez les droits VBA et repartez du modèle vierge.", vbExclamation
End Sub
Private Function BlocFormulaire0() As String
    Dim t As String
    t = t & "Option Explicit" & vbCrLf
    t = t & "Private ws As Worksheet, cfg As Worksheet, agent As String" & vbCrLf
    t = t & "Private act As Object, qty As Object, clockLabel As Object, info As Object" & vbCrLf
    t = t & "Private activeRow As Long, picked As Long, busy As Boolean, todayShown As Date" & vbCrLf
    t = t & "Private navy As Long, berry As Long" & vbCrLf
    t = t & "Private dayCount As Object, dayMean As Object" & vbCrLf
    t = t & "Private Sub Panel(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal shade As Long)" & vbCrLf
    t = t & "    Dim bg As Object" & vbCrLf
    t = t & "    Set bg = Me.Controls.Add(""Forms.Label.1"")" & vbCrLf
    t = t & "    bg.Caption = """": bg.BackStyle = 1: bg.BackColor = shade" & vbCrLf
    t = t & "    bg.Left = x: bg.Top = y: bg.Width = w: bg.Height = h" & vbCrLf
    t = t & "    bg.ZOrder 0" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub Place(ByVal obj As Object, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long)" & vbCrLf
    t = t & "    With obj" & vbCrLf
    t = t & "        .Visible = True" & vbCrLf
    t = t & "        .ZOrder 0" & vbCrLf
    t = t & "        .Font.Name = ""Segoe UI""" & vbCrLf
    t = t & "        .Font.Size = 10" & vbCrLf
    t = t & "        .ForeColor = navy" & vbCrLf
    t = t & "        .BackColor = vbWhite" & vbCrLf
    t = t & "        .Left = x: .Top = y: .Width = w: .Height = h" & vbCrLf
    t = t & "    End With" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Function LabelAt(ByVal title As String, ByVal x As Long, ByVal y As Long, ByVal w As Long, Optional ByVal sz As Long = 10) As Object" & vbCrLf
    t = t & "    Dim z As Object" & vbCrLf
    t = t & "    Set z = Me.Controls.Add(""Forms.Label.1"")" & vbCrLf
    t = t & "    Place z, x, y, w, sz + 9" & vbCrLf
    t = t & "    z.BackStyle = 0: z.Caption = title: z.Font.Size = sz: z.Font.Bold = True" & vbCrLf
    t = t & "    Set LabelAt = z" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Sub ButtonAt(ByVal z As Object, ByVal title As String, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal color As Long)" & vbCrLf
    t = t & "    Place z, x, y, w, 29" & vbCrLf
    t = t & "    z.Caption = title: z.Font.Bold = True: z.ForeColor = vbWhite: z.BackColor = color" & vbCrLf
    t = t & "    If color = berry Then z.ForeColor = RGB(37, 42, 28)" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub UserForm_Initialize()" & vbCrLf
    t = t & "    Dim z As Object, i As Long, ww As Long, hh As Long, ratio As Long" & vbCrLf
    t = t & "    busy = True" & vbCrLf
    t = t & "    agent = Environ$(""USERNAME"")" & vbCrLf
    t = t & "    Set ws = ThisWorkbook.Sheets(""DATA_Temp"")" & vbCrLf
    t = t & "    Set cfg = ThisWorkbook.Sheets(""Configuration"")" & vbCrLf
    t = t & "    navy = RGB(66, 66, 66): berry = RGB(186, 214, 6)" & vbCrLf
    t = t & "    For Each z In Me.Controls" & vbCrLf
    t = t & "        z.Visible = False" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    Me.Caption = ""MONABANQ   /   Suivi des traitements""" & vbCrLf
    t = t & "    Me.BackColor = RGB(242, 244, 240)" & vbCrLf
    t = t & "    Me.Zoom = 100: Me.Width = 1010: Me.Height = 570" & vbCrLf
    t = t & "    Panel 0, 0, 1000, 50, navy" & vbCrLf
    t = t & "    Panel 0, 50, 1000, 3, berry" & vbCrLf
    t = t & "    AfficherLogo" & vbCrLf
    t = t & "    Set info = LabelAt("""", 200, 16, 430, 11): info.ForeColor = vbWhite" & vbCrLf
    t = t & "    Set z = LabelAt(""CHRONOMÈTRE"", 730, 17, 116, 10): z.ForeColor = vbWhite" & vbCrLf
    t = t & "    Set clockLabel = LabelAt(""00:00:00"", 849, 9, 132, 18): clockLabel.ForeColor = berry" & vbCrLf
    t = t & "    Panel 14, 66, 287, 385, vbWhite" & vbCrLf
    t = t & "    Panel 315, 66, 667, 190, vbWhite" & vbCrLf
    t = t & "    Panel 315, 268, 667, 183, vbWhite" & vbCrLf
    t = t & "    Panel 14, 66, 287, 4, berry" & vbCrLf
    t = t & "    Panel 315, 66, 667, 4, berry" & vbCrLf
    t = t & "    Panel 315, 268, 667, 4, berry" & vbCrLf
    t = t & "    LabelAt ""Saisie du dossier"", 28, 78, 250, 13" & vbCrLf
    t = t & "    LabelAt ""N° de dossier"", 28, 112, 166" & vbCrLf
    t = t & "    LabelAt ""Nombre"", 212, 112, 72" & vbCrLf
    t = t & "    LabelAt ""Activité"", 28, 168, 220" & vbCrLf
    t = t & "    LabelAt ""Typologie"", 28, 224, 220" & vbCrLf
    t = t & "    LabelAt ""Action"", 28, 280, 220" & vbCrLf
    t = t & "    LabelAt ""Commentaire obligatoire"", 28, 336, 250" & vbCrLf
    t = t & "    Set act = Me.Controls.Add(""Forms.ComboBox.1"", ""cboAction"")" & vbCrLf
    t = t & "    Set qty = Me.Controls.Add(""Forms.ComboBox.1"", ""cboQuantite"")" & vbCrLf
    BlocFormulaire0 = t
End Function
Private Function BlocFormulaire70() As String
    Dim t As String
    t = t & "    Place txtDossier, 28, 131, 174, 24" & vbCrLf
    t = t & "    Place qty, 212, 131, 75, 24" & vbCrLf
    t = t & "    Place cboTache, 28, 187, 259, 24" & vbCrLf
    t = t & "    Place cboTypologie, 28, 243, 259, 24" & vbCrLf
    t = t & "    Place act, 28, 299, 259, 24" & vbCrLf
    t = t & "    Place txtCommentaire, 28, 355, 259, 81" & vbCrLf
    t = t & "    cboTypologie.ListWidth = 314" & vbCrLf
    t = t & "    cboTache.Style = 2: cboTypologie.Style = 2: act.Style = 2: qty.Style = 2" & vbCrLf
    t = t & "    cboTypologie.ListRows = 14" & vbCrLf
    t = t & "    For i = 1 To 100" & vbCrLf
    t = t & "        qty.AddItem CStr(i)" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    qty.ListIndex = 0: qty.Enabled = False" & vbCrLf
    t = t & "    For i = 2 To 4" & vbCrLf
    t = t & "        cboTache.AddItem Trim$(cfg.Cells(i, 8).Value)" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    FillList act, 12" & vbCrLf
    t = t & "    txtCommentaire.MultiLine = True: txtCommentaire.ScrollBars = 2" & vbCrLf
    t = t & "    txtCommentaire.MaxLength = 32767: txtDossier.MaxLength = 32767" & vbCrLf
    t = t & "    txtDossier.TabIndex = 0: qty.TabIndex = 1: cboTache.TabIndex = 2: cboTypologie.TabIndex = 3" & vbCrLf
    t = t & "    act.TabIndex = 4: txtCommentaire.TabIndex = 5" & vbCrLf
    t = t & "    LabelAt ""Réalisations du jour"", 328, 78, 214, 13" & vbCrLf
    t = t & "    Set dayCount = LabelAt("""", 558, 80, 177, 11)" & vbCrLf
    t = t & "    Set dayMean = LabelAt("""", 748, 80, 224, 11)" & vbCrLf
    t = t & "    Panel 327, 107, 643, 22, RGB(235, 242, 210)" & vbCrLf
    t = t & "    LabelAt ""Activité"", 331, 110, 121, 9" & vbCrLf
    t = t & "    LabelAt ""Typologie"", 454, 110, 260, 9" & vbCrLf
    t = t & "    LabelAt ""Dossiers"", 736, 110, 86, 9" & vbCrLf
    t = t & "    LabelAt ""DMT moyenne"", 828, 110, 135, 9" & vbCrLf
    t = t & "    lstRecap.IntegralHeight = False: lstDMT.IntegralHeight = False" & vbCrLf
    t = t & "    Place lstDMT, 327, 129, 643, 115" & vbCrLf
    t = t & "    lstDMT.ColumnCount = 4: lstDMT.ColumnWidths = ""123;282;92;119""" & vbCrLf
    t = t & "    lstDMT.Font.Size = 10" & vbCrLf
    t = t & "    LabelAt ""Récapitulatif"", 328, 280, 135, 12" & vbCrLf
    t = t & "    Place lblResume, 468, 282, 503, 20" & vbCrLf
    t = t & "    lblResume.BackStyle = 0: lblResume.Font.Bold = True: lblResume.Font.Size = 9: lblResume.TextAlign = 1" & vbCrLf
    t = t & "    Panel 327, 308, 643, 21, RGB(235, 242, 210)" & vbCrLf
    t = t & "    Dim titles, sizes, xpos As Long" & vbCrLf
    t = t & "    titles = Array(""Dossier"", ""Nb"", ""Début"", ""Activité"", ""Typologie"", ""Action"", ""DMT"", ""État"")" & vbCrLf
    t = t & "    sizes = Array(74, 26, 85, 78, 141, 77, 60, 78)" & vbCrLf
    t = t & "    xpos = 330" & vbCrLf
    t = t & "    For i = 0 To 7" & vbCrLf
    t = t & "        LabelAt titles(i), xpos, 311, sizes(i), 9" & vbCrLf
    t = t & "        xpos = xpos + sizes(i)" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    Place lstRecap, 327, 329, 643, 111" & vbCrLf
    t = t & "    lstRecap.ColumnCount = 10: lstRecap.ColumnWidths = ""0;74;26;85;78;141;77;60;78;0""" & vbCrLf
    t = t & "    lstRecap.Font.Size = 9: lstRecap.MultiSelect = 0" & vbCrLf
    t = t & "    ButtonAt cmdAjouter, ""Ajouter"", 14, 471, 135, berry" & vbCrLf
    t = t & "    ButtonAt cmdTerminer, ""Terminer"", 159, 471, 142, navy" & vbCrLf
    t = t & "    ButtonAt cmdModifier, ""Modifier"", 315, 471, 112, navy" & vbCrLf
    t = t & "    ButtonAt cmdSupprimer, ""Supprimer"", 437, 471, 117, RGB(125, 54, 54)" & vbCrLf
    t = t & "    ButtonAt cmdEnregistrer, ""Enregistrer"", 564, 471, 157, berry" & vbCrLf
    t = t & "    ButtonAt cmdDashboard, ""Dashboard"", 731, 471, 130, navy" & vbCrLf
    t = t & "    ButtonAt cmdFermer, ""Fermer"", 871, 471, 111, navy" & vbCrLf
    t = t & "    ratio = Int(Application.Min(100, (Application.UsableWidth - 25) / 10, (Application.UsableHeight - 41) / 5.17))" & vbCrLf
    t = t & "    ratio = Application.Max(60, ratio)" & vbCrLf
    t = t & "    Me.Zoom = ratio: Me.Width = 9.98 * ratio + 12: Me.Height = 5.17 * ratio + 33" & vbCrLf
    t = t & "    If Me.InsideWidth < 9.93 * ratio Or Me.InsideHeight < 5.1 * ratio Then" & vbCrLf
    t = t & "        Me.ScrollBars = 3: Me.ScrollWidth = 1000: Me.ScrollHeight = 525" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "    For i = 2 To LastRow(ws)" & vbCrLf
    t = t & "        If ws.Cells(i, 1).Value = agent Then" & vbCrLf
    t = t & "            If ws.Cells(i, 12).Value = ""En cours"" Or (ws.Cells(i, 12).Value = ""Ajoutée"" And ws.Cells(i, 10).Value2 <= 0) Then ws.Cells(i, 12) = ""Interrompue""" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    With ThisWorkbook.Sheets(""Dashboard"")" & vbCrLf
    t = t & "        .Range(""B2"") = agent" & vbCrLf
    t = t & "    End With" & vbCrLf
    t = t & "    RefreshList" & vbCrLf
    BlocFormulaire70 = t
End Function
Private Function BlocFormulaire140() As String
    Dim t As String
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub FillList(ByVal box As Object, ByVal col As Long)" & vbCrLf
    t = t & "    Dim i As Long, t As String" & vbCrLf
    t = t & "    box.Clear" & vbCrLf
    t = t & "    For i = 2 To cfg.Cells(cfg.Rows.Count, col).End(xlUp).Row" & vbCrLf
    t = t & "        t = Trim$(cfg.Cells(i, col).Value)" & vbCrLf
    t = t & "        If Len(t) Then box.AddItem t" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cboTache_Change()" & vbCrLf
    t = t & "    cboTypologie.Clear" & vbCrLf
    t = t & "    If cboTache.ListIndex >= 0 Then FillList cboTypologie, 9 + cboTache.ListIndex" & vbCrLf
    t = t & "    cboTypologie_Change" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cboTypologie_Change()" & vbCrLf
    t = t & "    If qty Is Nothing Then Exit Sub" & vbCrLf
    t = t & "    qty.ListIndex = 0: qty.Enabled = MultiOK(cboTypologie.Value) And activeRow = 0" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Function MultiOK(ByVal t As String) As Boolean" & vbCrLf
    t = t & "    Dim a" & vbCrLf
    t = t & "    If Len(t) = 0 Then Exit Function" & vbCrLf
    t = t & "    For Each a In Split(Replace(cfg.Range(""B17"").Value, "","", "";""), "";"")" & vbCrLf
    t = t & "        If Norm(a) = Norm(t) Then MultiOK = True" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Public Sub Tick()" & vbCrLf
    t = t & "    If Date <> todayShown Then RefreshList: Exit Sub" & vbCrLf
    t = t & "    info.Caption = agent & ""     /     "" & Format$(Now, ""dd/mm/yyyy     hh:nn:ss"")" & vbCrLf
    t = t & "    If activeRow > 0 Then clockLabel.Caption = FormaterDuree(Now - ws.Cells(activeRow, 4).Value2)" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub RefreshList()" & vbCrLf
    t = t & "    Dim a, r As Long, n As Long, total As Long, pending As Long, done As Long, removed As Long" & vbCrLf
    t = t & "    Dim k, sums As Object, counts As Object, st As String, isToday As Boolean" & vbCrLf
    t = t & "    Dim amount As Object, dayDuration As Double, treatments As Long" & vbCrLf
    t = t & "    Set amount = CreateObject(""Scripting.Dictionary"")" & vbCrLf
    t = t & "    Set sums = CreateObject(""Scripting.Dictionary""): Set counts = CreateObject(""Scripting.Dictionary"")" & vbCrLf
    t = t & "    busy = True: picked = 0: todayShown = Date" & vbCrLf
    t = t & "    lstRecap.Clear: lstDMT.Clear" & vbCrLf
    t = t & "    a = ws.Range(""A1:L"" & LastRow(ws)).Value2" & vbCrLf
    t = t & "    For r = UBound(a) To 2 Step -1" & vbCrLf
    t = t & "        If a(r, 1) = agent Then" & vbCrLf
    t = t & "            st = a(r, 12): isToday = Int(a(r, 4)) = CLng(Date)" & vbCrLf
    t = t & "            If st = ""Supprimée"" Then" & vbCrLf
    t = t & "                If isToday Then removed = removed + 1" & vbCrLf
    t = t & "            ElseIf isToday Or st <> ""Enregistrée"" Then" & vbCrLf
    t = t & "                If st = ""Ajoutée"" Then pending = pending + 1" & vbCrLf
    t = t & "                If st = ""Enregistrée"" Then done = done + 1" & vbCrLf
    t = t & "                With lstRecap" & vbCrLf
    t = t & "                    n = .ListCount: .AddItem CStr(r)" & vbCrLf
    t = t & "                    .List(n, 1) = a(r, 2): .List(n, 2) = a(r, 3): .List(n, 3) = Format$(a(r, 4), ""dd/mm hh:nn:ss"")" & vbCrLf
    t = t & "                    .List(n, 4) = a(r, 5): .List(n, 5) = a(r, 6): .List(n, 6) = a(r, 7)" & vbCrLf
    t = t & "                    If a(r, 10) > 0 Then .List(n, 7) = FormaterDuree(CDbl(a(r, 10)))" & vbCrLf
    t = t & "                    .List(n, 8) = st: .List(n, 9) = Left$(a(r, 8), 120)" & vbCrLf
    t = t & "                End With" & vbCrLf
    t = t & "                If isToday And a(r, 10) > 0 Then" & vbCrLf
    t = t & "                    total = total + a(r, 3): k = a(r, 5) & vbTab & a(r, 6)" & vbCrLf
    t = t & "                    dayDuration = dayDuration + a(r, 10): treatments = treatments + 1" & vbCrLf
    t = t & "                    amount(k) = amount(k) + a(r, 3)" & vbCrLf
    t = t & "                    sums(k) = sums(k) + a(r, 10): counts(k) = counts(k) + 1" & vbCrLf
    t = t & "                End If" & vbCrLf
    t = t & "            End If" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    For Each k In sums.Keys" & vbCrLf
    t = t & "        n = lstDMT.ListCount: lstDMT.AddItem Split(k, vbTab)(0)" & vbCrLf
    t = t & "        lstDMT.List(n, 1) = Split(k, vbTab)(1): lstDMT.List(n, 2) = amount(k): lstDMT.List(n, 3) = FormaterDuree(sums(k) / counts(k))" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    dayCount.Caption = total & "" dossiers terminés""" & vbCrLf
    t = t & "    dayMean.Caption = ""DMT moyenne    --:--:--""" & vbCrLf
    t = t & "    If treatments > 0 Then dayMean.Caption = ""DMT moyenne    "" & FormaterDuree(dayDuration / treatments)" & vbCrLf
    BlocFormulaire140 = t
End Function
Private Function BlocFormulaire210() As String
    Dim t As String
    t = t & "    lblResume.Caption = done & "" enregistrées et "" & removed & "" supprimées ce jour      /      "" & pending & "" en attente toutes dates""" & vbCrLf
    t = t & "    cmdTerminer.Enabled = activeRow > 0: cmdAjouter.Enabled = activeRow = 0" & vbCrLf
    t = t & "    cmdSupprimer.Enabled = activeRow = 0: cmdModifier.Enabled = activeRow = 0: cmdEnregistrer.Enabled = activeRow = 0" & vbCrLf
    t = t & "    txtDossier.Enabled = activeRow = 0: cboTache.Enabled = activeRow = 0: cboTypologie.Enabled = activeRow = 0" & vbCrLf
    t = t & "    act.Enabled = activeRow = 0: txtCommentaire.Enabled = activeRow = 0" & vbCrLf
    t = t & "    qty.Enabled = activeRow = 0 And MultiOK(cboTypologie.Value)" & vbCrLf
    t = t & "    busy = False: Tick" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub lstRecap_Click()" & vbCrLf
    t = t & "    If busy Or activeRow > 0 Or lstRecap.ListIndex < 0 Then Exit Sub" & vbCrLf
    t = t & "    picked = CLng(lstRecap.List(lstRecap.ListIndex, 0))" & vbCrLf
    t = t & "    With ws" & vbCrLf
    t = t & "        txtDossier.Value = .Cells(picked, 2).Value2" & vbCrLf
    t = t & "        cboTache.ListIndex = -1: act.ListIndex = -1" & vbCrLf
    t = t & "        On Error Resume Next" & vbCrLf
    t = t & "        cboTache.Value = .Cells(picked, 5).Value2" & vbCrLf
    t = t & "        cboTypologie.Value = .Cells(picked, 6).Value2" & vbCrLf
    t = t & "        act.Value = .Cells(picked, 7).Value2" & vbCrLf
    t = t & "        If qty.Enabled Then qty.ListIndex = .Cells(picked, 3).Value2 - 1" & vbCrLf
    t = t & "        On Error GoTo 0" & vbCrLf
    t = t & "        txtCommentaire.Value = .Cells(picked, 8).Value2" & vbCrLf
    t = t & "    End With" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub ResetFields()" & vbCrLf
    t = t & "    txtDossier.Value = """": txtCommentaire.Value = """": cboTache.ListIndex = -1: act.ListIndex = -1" & vbCrLf
    t = t & "    RefreshList" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Function LogoJpeg() As String" & vbCrLf
    t = t & "    Dim t As String" & vbCrLf
    t = t & "    t = t & ""/9j/4AAQSkZJRgABAQIAJQAlAAD/2wBDAAMCAgICAgMCAgIDAwMDBAYEBAQEBAgGBgUGCQgKCgkICQkKDA8MCgsOCwkJDRENDg8QEBEQCgwSExIQEw8QEBD/2wBDAQMDAwQDBAgEBAgQCwkLEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBD/wAARCADwAtADAREAAhEBAxEB/8QAHgABAAICAwEBAQAAAAAAAAAAAAgJBQcEBgoDAgH/xABXEAABAwMDAQUCCgILDAgHAAAAAQIDBAUGBwgREgkTITFBUWEUFSIyOHF2gZG0UnQWGCM3QmJ1gqG10xklMzZDV3KSlZaysxc1c6bBw8TUNFhjlKSx0f/EABoBAQADAQEBAAAAAAAAAAAAAAADBAUCAQb/xAAwEQEAAgECBAQFBAMBAQEAAAAAAQIDBBESITEyEzNB""" & vbCrLf
    t = t & "    t = t & ""cQUiUWGBFFKRsUKh0cEV4f/aAAwDAQACEQMRAD8AtTAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADh3W8WixUbrhe7rR2+lYvDp6qdsUaL73OVEQ8mYrG8ubWrSN7Ts4dhzHEcq6/2MZVZ7x3Scv+AV0VR0p7+hy8Hlb1t2zu8pkpk7JifZmDp2AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAHwnrIKfwe7l36KeZxa8V6uLZK06uBLdZneETUYn4qRTlmeiC2aZ6OM+pqH/ADpnr95HNpn1Rze09ZfhVVfNVPHL+tkkb817k+pRvMPd5h9o6+qj/wAqrk9jvE7jJaHcZbR6uZDdY3cNnZ0L7U8UJK5Ynqlrmiermtc17UcxyKi+qEsTv0TRMTzh+j16AAOHeLrR2K0V17uL1ZS2+mlqp3InzY42q5y/ginkzFY3lza0UrNp9FV2rOrOVavZVU5FkVbL3HW5KGhR69zRw8/JYxvlzxxy7zcviphZctstt5fJ6jUX1F+Kzq9jvt5xq6098x+51Nvr6R6SQ1FPIrHscnsVP6U8l8lOK2ms7wire1J4qztKzzb1qjLq7pfbcrrmMZco3Pori2NOG/CI+OXInojmqx/Hp1ceht6fL4tItPV9To8/6jFF56+rZJMt""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAP4qoicqvCIBjau5KqrHTrwnq/wBv1EF8vpVWvm9Kseqqq8qQoAAAAAAAH1gqZad3VG7w9UXyU6raa9HVbzToy9LVR1LeW+Dk82+ws1vFlul4vD7nTsAw+Y2H9lWI3zGO9SL44ttTQda/we9iczn7uo5vXirNfq4yU8Sk0+sKkr7Y7rjV5rcfvlFJSV9vmfT1EMicKx7V4VP/AOL6p4mBas1naXx1qzS01t1hwTl4sl2eYLdcF0Woo71Tvp6u91ct3dBInDo2SNYyNFT0VWRtdx6dXtNrSUmmLn6vpvh2KcWCOL15t3FlfAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAYq4""" & vbCrLf
    t = t & "    t = t & ""ViyOWCJfkJ85U9VK+S+/KFbLk3+WHBIkAAAAAAAAAA/Ucj4npJGvCoexMxO8PYmazvDN01Q2piR7fBfJyexS1W3FG65S8Xjd9jp2Aa21R296X6uytrsrsj47kxqRtuNFJ3NR0p5NcvCteienU1ePTghy6emXnaOarn0eLUc7xz+rrWC7PNFsFusV5jtlfe6unckkDrvUNmZG5F8HJGxjGOVPTqRePrOKaTFSd+qLF8OwYp4tt/du4sr4AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAADiXCp7iHpavy3+Ce5PUjyW4Y5Ist+GNoYcrKgAAAAOu5LqNp7hj+7zDPMdsTlRF6bldIKVePbxI5DqKWt0h5NojrLH2XWnRzJahtHjurOG3Wd68Nior9SzvVfcjHqp7OO8dYl5F6z0l3I4dAADGX3""" & vbCrLf
    t = t & "    t = t & ""J8axel+G5NkNstFOvP7tX1cdOzw8/lPVEPYrNujyZiOrrls3E6DrXNpqbW3AZpXL0rFHklG56/cknPJLSmSk77T/AA6x5q1t1bRoLhQXSkjr7ZXU9ZSzJ1RzQStkjentRzVVFJ16JiecOQHoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQY7QbeHrFtsznFsf01ksraS72mSsqfh9D37u8bMrE6V6k4ThPInxY63jeWfrNTfBaIq0tt57RzcdqZrhhGAZNNjK2q/wB5p6GsSntaxyd093Dul3WvC+/gkvhrWszCDDrct8kVn1WoFRrgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABhK6bvqlyovg35KfcVck8VlPJbis45wjdB3AXK42bQbUi8We4VNDX0OI3ippaqmldFNBMyilcyRj2qjmua5EVHIqKioiod4oib1ifrDjJO1JmFKP""" & vbCrLf
    t = t & "    t = t & ""7ZLcV/n81G/3prv7U2fBx/tj+Gb4l/rLc+zncpqRHuKxep1V1yy2oxSmgutTc47xkNXPSd3Hbal6K+OSRWu4e1qtThV6kbwnPBDnw18OeGvP/wDUmHJbjjinkzG53tF9SNULlV4zpFca3D8RY50Tainf3Vyr2/pvlb4wtX0YxUXhV6nO54TnDpK0535y9yai1uVeUIe1FTUVk8lVVzyTzSuV8kkjlc57l81VV8VX3ltXfM9G89Bd5Gtugdwpo7LklRecejciT2G6TOmpXR+qRKvLoHceSs4TnjlHJ4EGXT0y9Y5paZrY+i3LRncRpvrXpf8A9Kdhu8VBb6SN63eKtlbG+1SRt6pGzrzw1Eb8pH+StVF9qJlZMVsduGWhTJW9eKEEtz3aZ5PfLhWYdt6lWz2eJzoZMilhRayr4XhVgY9OIY19HKiyL4L8hfAvYdHEc8irk1MzyogzkGSZFllzlvWUX64Xi4Tr""" & vbCrLf
    t = t & "    t = t & ""zLVV9S+eZ6+971VV/EuxEVjaFWZmecsaevHc9M9ZdUtHLwy+aZ5xdbBUI9HvZTTr3E/HpLC7mOVPc9qoc2rFurumS+Od6Tstr2R77bRuSgXBM3pqSzagUUCy91CqtprrC1PlSwIqqrXtTxfFyvh8pqqnUjKmXFwc46NnS6uM/wAtuqXBCuAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACqnthP31cC+z035lxb0/SWR8R76+yMezj6U2l32mo/wDjJcnZKrpvOr7r8jPfQgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAD8TP7uJ8n6LVU8mdo3eWnaN3XymoAGudyX0ddU/sVfPyMxJh8yvvDjJ2T7KEjcZQB2fTzTLPtWMijxTTrFa++3SROpYaWPlI2c8dcj14ZGzlUTqeqN8U8Ti960je0uq1m87Qk3beyy3MV1vbWVVfhVvmVqOWkqb""" & vbCrLf
    t = t & "    t = t & ""rM6VF9irFA9nP87j3ledbjj6po012i9aNtusWgNXBDqXiUtFS1b1ZS3GCRs9HUORFXpbKzlEdwir0O6XcJzxwTY8tMvbKK+O2PuhrElcM1ac0yuw2C9YtZsgraO05E2Fl1o4ZVbFWNier40kT16XKqp9ZzNYmYmfR7FpiNoY+2Wu5Xq4U1os1vqa+urJGw09NTROllmkcvDWMY1FVzlXyRE5PZmI5y8iN+UJR4X2Z25/LbbFcq+24/jCTNR7Ib1clbN0qnKdTIGSqxf4ruFT1RCtbWYqzt1Txpry6lrHsZ3D6KWafJshximu1kpG9dTcbJU/Co6dqebpGK1srWp6vVnSnqqHePU48k7RPNzfBekbyj+TomcwjM8h07y+z5zile6ju9jrI62kmb6SMXnhU9Wr4o5vkqKqL4KeTETG0uq2mlotHo9B+lOoNs1W02xrUizt6KXIrZBXtj55WFz2Ir4lX1Vj+pi+""" & vbCrLf
    t = t & "    t = t & ""9qmdaOGdn0eO8ZKxaPV2s8dgAAAAAVF5v2n+6DGs0v8AjlM3EO5tV0qqKPrtL1d0xSuYnK974rw0uRgpMbsa2uy1tMckptpW9+4Z1oNnmsWv9xtVBBhtySJ0lvpViR8L4WLHG1iuXrlfIrmtTlOVc1PDzIcmLa0Vqt6fVTfHa+T0RK1d7VLcDl16qG6XOt+D2Rr1SmYyjhra17OfBZZJ2vZ1L7GMbxzxy7jlZq4Kx1U8mvyWn5OUMHgPaf7qcUusNTk+RWvMLe16d9RXG2QQK5nqjZaZkbmu48lXqRF80XyPZwUno5prs1Z5zutE0a3Naaax6Lu1tobky0Wi3wzOvcdZInVapYWI+aOVU80Rqo5HInymuavCKvCVbUmtuFrY89MlPE9FfGvHat6p3+/Vds0Io6PF7BA9zKe41lGyquFUieHeK2RHRRIvmjOhyp6u9EsVwRHczcuvvM7Y+UNX432l276w3GOs""" & vbCrLf
    t = t & "    t = t & ""r9QqG+wMd1Po7jZKNIpPcroI45ET6nodzhpPoirrc0TzndZptC3cYrupw6prqahbZsosqsZeLQsvWjOrnonhcvCuidwvmnLVRWrz8lzquTHOOWrp9RGor92/iNYaW3Kbs9K9sNjirM0rJa69V7HPttioVa6qqUTw615XiKJF8Fe72KjUcqcHdMc3nkgz6imCPm6q5tQ+1d3F5NWSpgtBj2G0HUvctipErqlG/wAeSdFY5fekTfqLMYKx1Zl/iGW3bya/g7RreVBOk66xOl8eVZJYrarV93Hwfw+7g68Gn0R/rc/7v6bo0m7XDU6zV8FHrFhdpyO1q5Gy1lqYtHXRp6u6VVYpOPRvEfP6SHFtPE9qfH8QvHfG6yfSTWDT/XDDKXPNN79Fc7XUqrH+HRNTTIidUM0a+Mcicpyi+aKioqoqKta1ZrO0tTHkrlrxVlnMwuNdaMSvd2tfd/DKK3VNRT943qb3rInO""" & vbCrLf
    t = t & "    t = t & ""ZynqnKJ4HkdXtp2rMwqH/urW6f8AQw3/AGQ/+1LfgUY36/N9k3tGd61u/ah0+4rXWupIKtldWUD6e2wdDq2oZK9IYIInOXl7mInPLuERHOVURFVIbY/n4ar+LUx4Pi5EJtUO1R3HZddZ10+ktOD2pHqlPDT0UVbU9Hp3stQ1zXO97I2J7vUmrgrHVQya/Lafl5Ov4j2m+7bG7jFVXfM7Zk1KxyK+judmpmMenqnXTsikT6+o9nBSXNddmrPOd1mm07dphe6jEKi52mkdZ8itHQy8WWWVJHQK7npljfwneRO4VEdwioqKiongq1smOcctXT6iuorvHVvYjWETN2XaEaf7c7jNg2O2z9lubRsRZ6KOfu6W3dSIrfhEqIq9aoqKkbU54+crOU5mx4Zvznop6jWVwzwxzlA/Ku1A3a5BVPns+U2TGoXOVWwW2y08jWp7Oapsrvv5J4wUhn212aek7MbZe0r3h2mp""" & vbCrLf
    t = t & "    t = t & ""ZNValUl1iYvKwVtioeh3uVYomP8Awch7OGk+jyNbmj1TR2odpnjmsN/odOtXrJR4tktxe2CguFJI74urp18GxKj1V0D3L4NRXOa5fDqRVaiwZMM1jeF7T66Mk8N+UpyEC+qp7YT99XAvs9N+ZcW9P0lkfEe+vsjLs0jWTdRpe1PTJKV34O5/8CTJ2Sq6bzq+6cG6btSkw3Iq7Advtqtt2qLfI6mrMir0dLS961eHNpomqneI1fDvHL0qqLw1zeHLBTBvG9l/Pr+GeHH/ACijN2kG8mWt+GN1bbG3nlIGWG292iezhYFVU+tefeTeDT6Kf63P+7+kmNsfap193yGiwvcZbrbTU9dI2CDJaCNYWQPVeEWqi5VqMVV8ZGdKN8OW8cuSK+DaN6rWDXzM8OX+VkjHskY2SN7XseiOa5q8oqL5KilZqOqapap4NozhVfn+od7jtlnt7U6nuTqkmkX5kUTE8XyOVOEa""" & vbCrLf
    t = t & "    t = t & ""nvVeERVT2tZtO0OMmSuKvFborQ1a7W/VC9XGej0cw61Y5amuVIau6x/DK6Rvo5Wo5Io+fPp4fx+kparp4/yZeT4heZ+SNmmpO0d3lyVCVCaw9HHkxtgtnQiezj4P4/f4nfg0+iD9bn/d/qG0NKu1k1vxu4wQaqWKzZhalciTyQQJQVzW+rmOj/cl48+lY058upvmc2wVnolx/EMlZ+fms70d1iwPXXBKLUPTu7fDbZWcxvY9vRPSztROuCZnK9EjeU5TlUVFRUVWqirVtWaztLVx5K5a8VTW/K73gejWc5xjfcfGmO47cbrR9/H1x97BTvlb1N5TlOWeKcoKxvaIky2mlJtHpCqb+6tbp/0MN/2Q/wDtS14FGR+vzfZOew72sexLaFie4TV2WGW85BBNFT2y2sSN9wrY55Y1ZE1yr0NTu+XOVVRqe1Va1YJxTN5rDQjVRXDGS/WUD9RO1H3QZbc5psQutpwu""" & vbCrLf
    t = t & "    t = t & ""3K5e5paC3Q1UiM9EfLUserne1WtYnuQsRgpHVn31+W0/LycfBu1B3V4tc4anJMjtOXULXIklHcrVBB1M9emSmZG5HceSr1J7UXyE4KT0eU12as853Wh7Zty2DbnsATMcSbJRVtG9tNd7TO9HTUFQqcoiqnHXG5OVZIiIjkRfBHNc1Kt6TSdpa2DPXPXiht04TIW7w+0XsGgl5qdNtMrTR5LmdMnTXTVL3fALW9U5SN6MVHTS8ccsa5qN58XcorSfHh4+c9FHU6yMU8NecoK3XtId4lzrnVkOqsdvYq8tp6SyUCRM9ydcLnL/ADnKTxhp9GfOtzz6tuaG9rBqjYb1S23XS1UOT2OZ6MqLjQUrKW4U6L5yIxnEMqJ+h0sVf0vQ4tgie1Ni+IXidsnOG0N5vaE6g6VZ9jVt0LuGN3LG75i1JfWVtVRuqO+dPNOiK1Ue3pTojZ4KnKKqovCpwcY8MWj5k2p1lsdo""" & vbCrLf
    t = t & "    t = t & ""jH0mGD2g9oFuA1w3E4lphmTcZSzXla5apaO2uim4hop5m9LlkXj5cTefDy5PcmKta7w50+syZcsUt0WWFZqAAAAAAAAAAAAAAAAAAAAcevXikkX3In9Jxk7ZR5eyWEKqmAa53JfR11T+xV8/IzEmHzK+8OMnZPsoSNxlPrTU09ZUxUlLC6Wad7Y442py57nLwiIntVVPBejtf2+47t20ttuI26jgdeqmKOpv1e1qK+rrVb8v5XmsbFVWsb5I1OfNXKuLmyzltv6NTHjjHXZt0iSOo6taZ47rDp3fNOsopmS0V5pHwo9zeXU83HMUzPY5j0a5PensOsd5x2i0Ob1i8bSoGvNqrLFd66x3GPoq7dUy0k7f0ZI3K1yfiim7E7xuyZjadnDPRad2ZG3SyY1p4zXnILdFUZDkjpo7S+VqKtDQMesauYi/NfK9r1V36CMROEc7nM1mWZtwR0he02OIjjlOUpLT8SxR""" & vbCrLf
    t = t & "    t = t & ""TxPgniZJHI1WPY9qK1zVThUVF80UCjzeXpHbtFdw2T4hYqdILNPJHc7ZE3yip6hqP7tP4rHq9ie5iG1p7zkxxMszNTgvMQ0kTIlzfZa5LPftqFBbZpFemPXy4WyPlfmtVzanj8alSlnja7c0Ft8O30S7IVwAAAAADzva2sSPWfPo2+TMnurU+6rkNGvbD5vL3295dz264PqLuBvVv204pcUobNeLsl/us6sVzKdkESxrPIiKnUjGPcjW+HU+VqKqcoqc3mKfNLvDW2afCjp1WOXHsodts+Hvsdtr8opb2kCtivb69JH99x4OfD0pGrefNqI1ePBHIviV/Htu05+H4uHaN91TuomC3zTLOr9p9kkbGXPHrhNb6noVVY90blTraq+bXIiORfVFQtxPFG8Me9Jpaaz6OzaY5ZqhdbBcdu+AzPlp9SrvbIp6NqqizzQvekTOeeGsV0jXPXj/ACTOV4apzaI34p9H""" & vbCrLf
    t = t & "    t = t & ""eO15jwq+qzPBuyg2/WvDYLbnlwv98yKWFPhdypq5aaOKZU8e4iRqojUXy7zrVfNfPhK057b8mpT4fjiu1ucq4N02gFy216xXPTarrn19CkUdfaq17Ea6popeehzkTwRzXNex3Hh1RuVPBULNL8dd2ZqMM4L8LvnZ0agVuCbr8SghqFZR5N39hrmJ/lGTRq6JPunjhX7lOc0b0lJo78GaPuuX1Nz+zaV6e5DqNkCr8Ax23TV8rGrw6Xoaqtjbz/Ce7panvchSrHFO0Nu94x1m0+jz+6raoZbrLn941Gza4OqrpeKh0rk5Xogj8mQxovzY2N4a1PYnqvKmhWsVjaHzuTJbLabWSs2EbEbVuDt9TqlqpNWw4dSVLqOhoaWRYZbpMzjvHOk45bC1VRvLflOd1Iit6V5iy5eDlHVb0mkjNHHfondduzv2gXSzvtDNI4aHlitZVUlyrGVEa/pI9ZV6l/0kcntRSv41""" & vbCrLf
    t = t & "    t = t & ""/q0J0eGY24VV28Pa/c9rep6Yu2vmuePXeBa6x3CVqJJJCjul8UvCI3vY14R3HgqOY7hOrpS3jvxxuydTgnBfb0Z3YTuGuehGu1opaq4PbiuXVENnvdO537m3vHdMNTx5I6J7kVV8+hZE9TzLTiq60macWSPpK6zLmJLid6jd5Pt1S1fvicUo6t23SXnANJ8wkHtw0q1M3bXfHdBrbd/i7E8UdV3esq1jV8dEyd7O9lVvKJJK/pjYxvKeSr4Ij1I72jH8yzhx31ExjjpCw1nZU7Wm4/8AFDmZY6u7vp+NVuyJUdXHzujo7n7ujgrePfdpfoMW23NWLua0Bvm2zVu5aaXisSvgjjZW2yvSPoSsopOe7k6fHpcitexyeKI5juFVOFW1S8XjdlZ8M4L8Eu89ntqHXafbrcM7ipfHR5HM/H66NF8JmVDeI2r9U6Qu/mnOaN6Sk0d5pmj78l0GqF/yDFtOcmyLErHU""" & vbCrLf
    t = t & "    t = t & ""3m+W61VM9st9PC6WSqq2xu7mNGN8V5f0ovHpyUqxEztLbyTNazNeqifJNve6K4XauvuTaI6lVVfX1ElVV1c2N1sjppnuVz3uekaoqqqqqrz6l+L09JYFsOWZ3ms/wnP2fWxjBblp/U6ma96czV18ra+Wmt9ovtLJFHSU0XDVkfTv46nvf1/PRURrW8ccrzBmyzvtWV/R6Ws148kc3a99eyDRduh+QalaZYPb8WyHE6f4yVLXH3EFXSsVO+jkib8jlGK56OREdyxEVeFU5xZbcW0u9XpcfhzakbTCphj3xvbJG9WuaqK1yLwqKnqhcY6/baRqVcdXdt+B59eZnT3GutnwetmcvLpqimkfTyyL73Phc5f9Iz8leG0w+i095yYq2lAfthP31cC+z035lxY0/SWd8R76+yB9hvd5x26w3fH6yakuESPZDND/AIRivYrFVq+juHLwqeKL4p4k8xv1Z9Zms7wtY2x9""" & vbCrLf
    t = t & "    t = t & ""mNpPY8GtuQ692OfI8qucDKme3SVc0FLbOpEVIemJzXSSNReHq5Vb1coieHUtS+eZn5Wvg0NIrvk5yxG73s2NLYtN7xn+g1lqLBfcfpZK+W0sqpaimuEEbeqVrUlc57JUaiq3pXpcqdPTy5HJ7jzTvtZ5qNFThm2PlMKri2yF0vZo6x12qm3Cks18rHVF2wirdYpJJHcvkpWsa+mcv1Md3Sf9iUs1eGzc0WScmLafRH7tPcb3C6salWbEcH0szO94fjVvbUNmtdnqamCor5uVkfzG1UcrI0jYnq1Vk/SUkwTWsbzPNX11cuS0VrE7Qi1oRtB1V1D1mxbA8801zTGrJca3m511bZKmkbFTRsdLIiSSxo1jnNjVjVX+E5vgvkS2yRFd4lTxae97xW0TELZ4tke1CKwfsbTQzGXUvdd13roHOqlTjjn4Sru+6v43XyVPFvvvu2f0uHbbhU97ttE6Tb7r1kmm1pnm""" & vbCrLf
    t = t & "    t = t & ""ntFM+Kstcky8yLSzxtkY1y+qsVzmKvr0c+pcx2467sTUYvByTWOiQnZMam3TH9cLvpk+pe605XaZahIFd8ltZS8PZIien7kszV48/k8/NQiz13rus/D8kxkmnpKyzccxJdvWqEbvJ+GXtq/fQzFandDVzeXb2l57TRfNpPbYNDdRN6N5x7Tu5X2W14NppbpIZ62OPq+Dx1NXNULHG1V6VqJXyPTqXwRkSKvPQjXRXtGPn6ytYMVtTMVnpCeFz7Kja9VY8+0279lVDcO66Y7ql07ybr48HOjczunJz5ojW8+PCp5pX8e+7RnQYtto3VW656P5DoPqnftLcmkZPVWadGx1MbVayqp3tR8UzUXyRzHNVU5XheW88oW62i0bwyMuOcV5pKQPZdah12IboaHFW1L20GZ26rt1RFz8hZYonVET1T9JFhc1F/8AqOT1I88b03WdDea5dvqtJ3N6tLofoRmOpkCs+G2q""" & vbCrLf
    t = t & "    t = t & ""3qy3o9OUWtmc2Gn5T1RJJGKqexFKtK8VohrZ8nhY5uoBuFwrrtX1N0udXNVVlZM+oqJ5nq+SWV7lc57nL4q5VVVVV81UvvnZned5T92A7BsN1bw5utGtVHU11mrZ5IbJZmTvgZUsjcrX1Ez2Kj1b1tc1rWubz0OVeUVEIMuWazw1aGk0lclePJ0Sh1X7NTbTnWLVVvw3E0wy+tid8BudvqZntZIifJSWGR7mSMVeOfBHcc8ORSGua0TzW8mixXjasbSp7z/HsrwvKa/T/Mu9ZcsUqJrQ+B71c2Du5nuc2Pn+Ar3veip4L18+pdiYmN4Yt4ms8NvRv3s1Y0fvHwly+ccF1cn+zqhP/EjzdkrOi8+Pz/S7cot0AAAAAAAAAAAAAAAAAAADj16c0kie5F/pOMnbKPL2SwhVUwDXO5L6Ouqf2Kvn5GYkw+ZX3hxk7J9lCRuMpsDb1SQ1+vumlBUNR0VTmFmhkRfV""" & vbCrLf
    t = t & "    t = t & ""rq2JFT8FI8vLHb2l3j7491+ZhtUAAUH7ioGU24LU6miThkWZXpjU9yV0yIbmLnjr7QysnfPu14SOF822GkhotuGl0MDUa12H2iZUT9J9JG9y/i5TDzc8lvdq4+yPZs0jdgFTfauwMi3G2KRieM2G0b3fX8MrW/8A6ahqaLy591DVd/4QwList27IlVXbZkiKvlnFYif/AGFAU9R3Nn4d5U+//E4CBfAAAAAA88GuP79eoH2puv5uU0a9sPm8vmW95Tg7HLH6OpyjU/KpImrVW+gtlvifx4pHUSTvenPvWmj/AAQg1E8ohf8Ahsc7Ss/KrVUjdpLb4KDeJmzqdiMSritlQ5E8upaCBFX71bz9al7D2QwtbG2eXP7MjHqS+7t8eqquJsiWa3XG4RtcnKd4kDomrx7u95T2KiL6HmadqGhjfNC6opN1Vh2w9vgj1H08urWIk1RZKune71Vsc6Oan4yu/Et6fpLJ""" & vbCrLf
    t = t & "    t = t & ""+JR81ZRR2lPdHue0rcxeFXLbY37lqGIv9CkuTtlT0/m191oPamZFU2PajW26nkVjb9fbfbpeF+cxHPqOPxp2lXBG92tr7bYdvqplLrDX57OcbpMU2taX2ujibGybGqO4uRqcfulWxKl6/Wr5nKZ+Sd7y+h01eHDWPs3GcJ0Be2Cx6lqdH8Hyt8bVqbdkr7fG/jxRlRSySOTn3rSs/AsaefmmGd8Rr8kT91UjXOY5HscrXNXlFReFRS2yHoesN9mynRO3ZNUu6prvi0NfIvtdLSI9f6XGdMbW2fSRPFj3+zzwGi+bWu9j/jNDS6O5tmLIWpWXLJUtsknHisVNSxSMTn2dVVJ+JU1E/NENf4dX5Jt90+Su0VXHbF2ynizbTa8tYiT1VquFK93qrIponNT7lmf+Ja0/SWT8Sj5qyh5the+PcnpQ5jlRf2b2Nv3LXQov9Ck1+2VLB5tfeHoKM99GjDrn2iG3nRG6""" & vbCrLf
    t = t & "    t = t & ""VWMPulblmQUb1iqKCxRtlZTyJ5tlne5saKioqK1quc1fBWoS0w2tzVMusxYp26yjrcu2SibK5lo2+vfGi/JkqcnRrlT3tbSrwv8AOUk/T/dWn4l9K/7dG1T7Vm86macZTp27ROht0WTWirtLqr49fM6Bs8To+tG9w3qVvVzxynPB1XBwzvujya+b1mvD1QKLDPXa9mkqrs6wxFVVRKm6onu/vhOUc3fLd0PkR+USu2E/fVwL7PTfmXE2n6Sp/Ee+vsihtcxqky/cbprj1fE2Wlqsnt7qiNycpJEyZr3sX3K1qp95Lknasyp4K8WWsT9XoFM99G/Mkcc0bopWNex6K1zXJyjkXzRUA85GeWWHG84yLHadOIrXdquiZ/oxTOYn9DTSid43fM3jhtMLA+xwu0rLrqlY1kVYpae01bWL6OY6paqp9aPTn6kK+o9Gj8NnnaPZYDqxrNpnohjLst1PyykslvVyxw97""" & vbCrLf
    t = t & "    t = t & ""y+apk456IYmor5He5qLwnivCeJXrWbTtDRyZaYo4ryhhmPbB6cW6rkgwXSK/32Fjlak9wuEVuR6J6o1rZl4X38L7k8iaNPPrKlb4jWO2u7psvbI3ZVXuNv1Izx/hZM53h91Kh1+n+6P/AOlP7f8AaHW5/cDV7l9UX6mVuLw2CV9BBQfBIqpahOIurh3WrW+K9Xlx6E1KcEbKWfN49+PbZsbs03Km8bC0RVRHU91Rff8A3vqDnN2Sl0Pnx+Vue4n6P2p32NvX5KUp07obOby7e0vPWaL5tcX2UuM0Nn2wyXyGFqVV/wAgraieTj5TkjRkLG8+xO7cqJ7XO9pSzzvZtaCu2Lf6ymWQryovtc7ZT0m4nHbjCxGvrsQplm4/hPZV1TUcv83pT7kLmn7WN8RjbLE/ZpfYhI+Pdzpo5jlRVur2/ctPKi/0Kd5eyUGk86qwbtabvNbts1qoIZFal0y2ip5W8/OjbTVU""" & vbCrLf
    t = t & "    t = t & ""v/FGwr6ePmaXxCdsW33U/lxivQhtxx+mxXQDTmwUkbWMpMWtiO4TjqkWmY6R31uernL71M6872l9Hhjhx1j7NjHKVS12n2OUth3aXqtpYmx/Hlqt9xkRqcIr+67lV+/uOV96qXcE70Yeurtmn7uB2aX0xcM/Vrr/AFfOe5uyXmi8+Pz/AEu0KLdAAAAAAAAAAAAAAAAAAAA/EzO8ifH+k1UPJjeNnlo3jZ18pqABrncl9HXVP7FXz8jMSYfMr7w4ydk+yhI3GU2Ptt+kVpZ9tbH+ehI83l29pd4++PdfYYbVAAFCe5L6RWqf21vn56Y3MPl19oZWTvn3a4JHC+3bb9HXSz7FWP8AIwmHm8y3vLVx9kezYxG7AKn+1h+kVjv2KpPz1cami8uff/ihqu+PZCwuKy3bsiPo25J9uKz8hQFPUdzZ+HeVPv8A+QnAQL4AAAAAHng1x/fr1A+1N1/NymjXth83l8y3""" & vbCrLf
    t = t & "    t = t & ""vKe3Y1fM1e+uwf8AryvqPRofDf8AL8f+rKSs1FKHaafTByv9Stf5KIu4Oxha7zp/DN9lX9KuL7O3D/yxn7HWg878LlCk21XXbF/456afyXcP+bEWtP0lk/Eu6qI2036Tulf2vtX5lhNk7ZU9P5tfdZ52qdiqLvtUmuEDFcyyZDb66ZUT5rHd5T8r/OqGp95VwTtdq6+N8O/0lTWXWIv52i36myPa/pbcaSRHsjxW30TlRef3SnhbA9PrR8TkM/JG15fRaeeLFWfs26cJkCe2Av1NTaMYTi7pESouGTrXxs58VZT0kzHLx7lqWfiWNPHzTLO+Iz8kR91UCIqqiInKqW2Q9DeOWKoxfQ+141VMVs9pxSChkavmj4qNGKn4tM6Z3tu+krHDjiPs88Zovm1u/ZFfRryL7b1n5GhKeo7mz8O8qff/AIm+QL6sTtkP+v8ASz9Tu/8Ax0pa0/SWV8S61/KF+2T6SWlH""" & vbCrLf
    t = t & "    t = t & ""24sX5+Emv2yo4PNr7x/a2jtGdbr5ott2qlxSulor3lldHYaaqhcrZKaJ7HyTysVPJ3dxqxFTxRZEVPFOSphrxW5tjW5ZxYuXWVJqqqryq8qpeYS1bbn2XOkLtPbJlGtT7tfb/eKKKunoIK11LSUSSMR7Yk7riR72oqI53Xwq88JwnK1L5532q18OgpwxOTnLsu4fYttE010Gz/N7Jpc2gulmx2tqLfVvvlxk7qrSJyQO6X1CscveKzwVqovlx6HlMt7WiN3WbS4aY7WiPT7qgy4xl2nZo/Q6w39Zuv5+co5u+W7ofIj8ol9sJ++rgX2em/MuJtP0lT+I99fZFnaVfKbHNzWmN1rJEjgbk9BBI9V4RiSypF1KvoidfK+4lyRvWVTTzw5az91/hnvon8c5rGq5zkRqJyqqvgiAecnUG8w5FnuS5BTO6obnd6ysjXnzbJM96L+DjSiNo2fM3nitMrAOxwtcr7xq""" & vbCrLf
    t = t & "    t = t & ""leljXu4aa00qP9Fc99S5UT/UT8UK+ono0fhsc7T7Io7y9b77rnr5k18r66WS0WiuntNjpVcvd09HDIrGua30dIrVkcvny7jnhE4lx14a7KmpyzlyTM9HY9jm0yn3U55daTIbzVWzGMZp4ai6SUfT8JmfM5yQwxq5Fazq7uRVcqO4RnHHK8p5lyeHDrS6fx7Tv0hZBa+zR2dUFO2Gr00rLk9qIizVV/r2vcvtXupmN5+pCt41/q040OCPT/atffxplpno/uGrsB0qsbLRaKC10L5qRtXNUdFRIxXuVXzPe/lWujXjnjxLOK02rvLL1dKY8vDRlOzU+mPhX6vdf6vqBm7JdaHz4/K3TcT9H7U77G3r8lKU6d0NnN5dvaXnrNF82ul7MD6I1i/lW5/mHFLP3tzQ+TCWJCuKl+19/f4xD7Ix/nKkt6ftlj/EfMj2aJ2KfS300/lZ3/IlJMvZKvpPOqsC7W+2y1m2""" & vbCrLf
    t = t & "    t = t & ""yx10Uau+AZhRySL+ix1JVs5/1nMQr6fuaPxCN8UT91QpcYz0L7f71T5FoTp3fKWRHx1uLWuXwXnhy0sfU1fei8ovvRTOvG1pfSYZ4sdZ+0O/nKRS72od/pr1uzu9FTyI9bLaLdb5eF54esXfKn4ToXcEbUYeunfNLG9ml9MXDP1a6/1fOe5uyXmi8+Pz/S7Qot0AAAAAAAAAAAAAAAAAAAABhK6HualyIng75SfeVckcNlPJXhs45wja53JfR11T+xV8/IzEmHzK+8OMnZPsoSNxlNj7bfpFaWfbWx/noSPN5dvaXePvj3X2GG1QABQnuS+kVqn9tb5+emNzD5dfaGVk7592uCRwvt22/R10s+xVj/IwmHm8y3vLVx9kezYxG7AKo+1niWLcTjPPm/CKN3/59eaujjbGpayvDePb/qFBbVFu3ZEfRtyT7cVn5CgKeo7mz8O8qff/AMhOAgXwAAAAAPPBrj+/""" & vbCrLf
    t = t & "    t = t & ""XqB9qbr+blNGvbD5vL5lveU9uxq+Zq99dg/9eV9R6ND4b/l+P/VlJWailDtNPpg5X+pWv8lEXcHYwtd50/hm+yr+lXF9nbh/5Yz9jrQed+FyhSbarrti/wDHPTT+S7h/zYi1p+ksn4l3VRG2m/Sd0r+19q/MsJsnbKnp/Nr7rzNY9NbZrDpbk+mV3ekdPkVulo0lVvV3EqpzFLx6qyRGPRPa0oVnhndv5KRkpNJ9Xn5zvCMl02zC74JmFtkoLzZKp9JVwPTye1fBzV/hNcnDmuTwc1UVPBTRiYtG8PnL0mlprbqnL2de+LDtJ8dl0S1iujrZZW1UlXY7u9jnw0qyr1S08yNRVYxX8va/hURz39SonCpBmxTaeKq/o9VXHHh36J7X/d3tgxuzvvlw14wmanYzr6KG8Q1k7k/iwwOfI5fcjSvGO0+jRnUYqxvxQqM3s7o37odU473aKWoosVsEDqGx01RwkrmO""" & vbCrLf
    t = t & "    t = t & ""d1SVEiJyjXyKjfkoq8NYxPNFVbmKnBDG1Wfx77x0h9diW325a9a8WaOege/GcXqIrxfZ3N/c+7jd1RU6r5K6V7Ubx59PeOT5p5lvwVNJhnLkj6Qu2yr/ABXvH6hUf8txSjq3rdJeb40nzC3fsivo15F9t6z8jQlPUdzZ+HeVPv8A8TfIF9WJ2yH/AF/pZ+p3f/jpS1p+ksr4l1r+UL9sn0ktKPtxYvz8JNftlRwebX3j+1jva8Y9cK/Q7FMhpY3PprTkrY6np/gNmp5Ua9fd1MRvPtentK2nn5pafxGJnHE/dUuXGOvA0M3xbdc00rsV2v8AqnjuN3elt0EN0tl2rmUk0NSyNGyIxsip3rFVFVrmc8oqc8LyiUbYrRPKG9i1WK1ImZ2lEfftviseuFqg2/6DOq7vbLlWwNudyige34ylbIiw0lPGqI9ze96HK5UTqc1qN5TlXS4sXD81lPV6qMseHjV/19DV""" & vbCrLf
    t = t & "    t = t & ""2uuqbZcIHQVVJK+CeJ3zo5GKrXNX3oqKhYZsxtO0rdOzK1i07Ztko8PuuZ2a3XXGrlXMqaWtrY4JGxSzLMyVGvVFVi94qdXly1yehUz1ni3bOhyV8LhmejQHbAysk1VwFY3I5Fx2VyKi8oqLUu4VCTT9JV/iPfX2QKoFrmVcc9t75KmBe/jdCi9bFYnX1px4p0o1Xc+nHJYZ8b+i57bL2gmi+q2DW2HUbObNiGZUlOyG6U94qWUdPUStREWeCWRUjVr1+V0co5qqqcKiI5aN8Vqzy6NvBrKZK/NO0us7zN/ek+HaZXrC9Jc2tuUZff6SW3wz2eobU01ujkarXzvnZzGr0aruhrVVerhVRETx6x4pmd5c6nV0rSa0neZU/lxirnezH0grdMtuMGRXqkdBc85rXXvoe3h7KPobHTIvuc1rpU90yFLPbits3NDj4MW8+qonU/HrhiepOV4vdY3MrLTeq2ina7z6""" & vbCrLf
    t = t & "    t = t & ""453tVffzxzz6lus7xEsbJE1tMSld2Y+5DT3Q7NssxjUq8RWW25hT0a09znRe4hqaZ03SyRyfMa9tQ/5S/JRWJyqc8kWak2iJhb0OauK0xb1Tw1g3/wC2vSzGqm6W3UG1Zjdu7X4FarBVsq3TycfJR8sfVHC3njlzl5ROeGuXwWCuK1p6NDJq8WON4nf2U4apZLneqWR3XW3MaOV37K7tUotW1ipTrPG2NzqeNV9Io5IWonPKNVpcrEVjhhi5LWyTOS3q2JsVz3HtNd1WCZTll0gttobUVVHU1VQ9GRQ/CKSaBjnuXwa1JJGcuXwROVXwOcsTakxCTS3imaJnouH1wyfGsj2/appj2Q2y6LT4Zd1mSiq45+7R9DN0q7oVeOeleOfPhfYU6xMWjdtZbRbHbafSXn+NB86ul7MD6I1i/lW5/mHFLP3tzQ+TCWJCuKl+19/f4xD7Ix/nKkt6ftlj/EfMj2aJ2KfS""" & vbCrLf
    t = t & "    t = t & ""300/lZ3/ACJSTL2Sr6Tzqred4Wk9VrTtyzTBbXTrPdZKJK+2ManLn1dM9s0cbfe/oWP+eU8duG0S2dTj8XFNYUHua5jlY9qtc1eFRU4VF9hoPnll/Z3b5NPcW0+ptDdZMjgsEllkk+I7tWu6aWWmker1glk8o3Mc53S56o1WqicorU6qubFMzxVamj1Va18O87JR6v76tt+lOKVV9ptS7BldySFy0NpsFxirZqmXj5LXOiVzYmqvHL3qnCc8I5eGrFXFa09FvJqsWON99/ZSjqPmGTai5rd9RctR63HKKua6Pf0K1juuRycR8/wGq1WJx5dHHoXqxFY2hh3tN7TafVv3s0vpi4Z+rXX+r5yPN2SsaLz4/P8AS7Qot0AAAAAAAAAAAAAAAAAAAABxLhTd/D1NT5bPFPenqR5K8UIstOKN4YcrKjjXK226826qs94t9NXUFdA+mqqWpibLDPC9qtfG9jkVrmua""" & vbCrLf
    t = t & "    t = t & ""qorVRUVFVFETMTvBMb8pdC/a27df8wenP+61D/ZEnjZP3T/Ljw6fSHItu3/QazXGlvFn0SwGhr6GdlTS1VNjdHFNBMxyOZIx7Y0c1zXIio5FRUVEVDyct5jabT/JGOkc4h344dgADoNy2/6DXm41V4vGiWA11fXTvqaqqqcbo5Zp5nuVz5HvdGrnOc5VVXKqqqqqqdxlvEbRaf5cTjpPOYcf9rbt1/zB6c/7rUP9ke+Nk/dP8nh0+kO+22226zW6ls9nt9NQ0FDAympaWmibFDBCxqNZGxjURrWtaiIjUREREREI5mZneXcRtyhyQPvR061EyNVPkt8XfUdUrxS7x045YzL9HtI9QblFec90sxDJLhBA2liq7vY6WsmZCjnOSNr5WOcjEc96o1F45c5fVS5FpjpK1bHS872iJYP9rJtt/wDl700/3ToP7I947fVz4GL9sfxDt+IYLhGn1tls2BYdY8at807q""" & vbCrLf
    t = t & "    t = t & ""qSktFuho4XzK1rVkcyJrWq9WsYiuVOeGtT0Q8mZnq7rStI2rGzOHjoAAAAACmfVXs+t3mSaoZhkVl0j+EW+6X+4VtJN8f2xneQy1D3sd0uqUcnLXIvCoipz4ohdrlpERG7EyaPNa8zFfX6wlz2Z+3DWfb63UZNXsN+IVvy2j4v8A740lV33cfDO9/wDh5X9PHfR/O456vDnheIc16322XNDhvh4uONt9k3yBfVeb59mG5XWPcjkGfacabfG9hrqWgjgq/jigp+t0dLGx6dE07Hpw5qp4tTnjw8C1iyVrXaZZOq02XJlm1Y5fhlNgGz3cZoluAjzfU7Tv4lsrbNWUi1XxvQ1P7q/o6G9EEz3+PSvjxwMuStq7RLrSabLiycV45LLyq1EC+0o2x646/wCTYPcNJMI+Pqez0FZDWv8AjKjpe6fJJGrE4qJWK7lGr83ny8SxhvWkTuz9bgyZpiaRujpt62FbscG1""" & vbCrLf
    t = t & "    t = t & ""2wDMsp0p+BWeyZHQV9fU/Httk7mCOdrnv6GVDnu4airw1FVfRCS+Wk1mIlVw6TNTJW0xy3+y38ptpHPdhsm063RUMd1qKhcezKih7qjvlPCj+8YnikNTHynesRVXheUc3nwXjlqyY8k09lbUaWufn0lWrqH2b263BK2VlDg0OVULFVGVtirI5kenp+4vVkyLx/E496lqM1JZd9Fmp0jd0Kl2dbpquoSmi0FzNr1XjmW2SRs/1nojf6TrxKfVH+mzT/jLemj3ZVa85lXwVWqNTb8Fs/Ujpmvnjra97fYyOJyxtVU9XyIqc/NXyI7Z6x0T49BktPz8oWhaK6IaeaAYRT4HpxZ/gdFE7vaieVUfU1s6oiOmnk4TrevCeiIiIiNRERESra03neWtixVw14au25BSz11huVFSs65qikmijbyidTnMVETlfBPFTyHc84Un/wBzg3n/AOZr/vFav/dF3xqfVhfos/7f""" & vbCrLf
    BlocFormulaire210 = t
End Function
Private Function BlocFormulaire280() As String
    Dim t As String
    t = t & "    t = t & ""9wsZ7OfRTU3QfRC9YhqtjPxHd6vKam5Q0/w2nqeqnfSUkbX9UEj2py6KROFXn5Plwqc1s1ovbeGno8V8WOa3jad0pyJbQT7SzbRrbuAu+A1WkeFfH0VkprjHXO+MqSl7l0roFYnFRKzq5Rjvm88cePHgWMN6033Z+twZM014I3Ri0L2CbtcN1t09y/JNJ/gdpseVWm5V9R8e2yTuaaGriklf0sqFc7hjXLw1FVeOERVJLZaTWYiVXFpM1clbTHKJj6LYdTtN8V1dwK9acZrRLVWe+Uy09Q1q9L2LyjmSMX0ex7WvavjwrU8F8ipWZrO8NfJSMlZrbpKojWbsz9xmnN5qVwmwpndg61WmrbZIxtSjOfkpLTPcj0f7ejrb7/QuVzVnryY2XQ5aT8vOGuLDsj3X5HXtt1DobktPI53T118DaKJPesk7mt4+86nLSPVHGlzWnbhWDbLuzpo9ELzS6pau1tDeswpk""" & vbCrLf
    t = t & "    t = t & ""67bQUvL6O1vVP8IrnInezIi8IvCNYvKp1L0uSvkzcXKvRo6bR+FPHfq0bvJ7ObVmq1RvmpOiFhiyKx5JVyXKotsNTFDVUFTK5XTIjJHNSSNXqrm9CqqdXT08NRyyY80bbWV9To78c2xxvEtB2Ds+93mQVbaaHR2uomqvDpq+tpaaNie1euRFX+air7juctI9VeNHmn/FLntCNqO4TXDPMLuGl2AJfLdZcXioKqdLrRUyMqu+kVzOmeZjl4b0LyicePnzyRYslaxO8rms0+TLaJpG/JqzansI3JYVuDw3KtT9LIqDF7bVTTXGeW726pYjPg8qNa6KOd73o56tbwjV+d4+HKnWTLWazESi0+ky1yRN45fhldznZaZ1aMgrsr26xQXuw1cjp0sE1SyGsoFXxVkT5FRk0aePTy5HonDeHqnUqmeNtrPc+gtE74ucfRGJuzXdQ6u+L00GzDverp6lt7ki5/7Rfkce""" & vbCrLf
    t = t & "    t = t & ""/ngk8Sn1Vf02bpwylZtb7LXLajIKHMtyEVLbrRRSNnZjUFQyeorXIvKNqJI1VkcXly1rnOcnKL0eZFfPHSq3g0E78WX+FoMEENNDHTU0LIoomoyONjUa1jUThERE8ERE9Cq1kF98nZ6V2tuQz6u6O1VFS5VUxtbdbVVv7qG5OY3pbLHJ5RzdKNaqO4Y7hFVWqiq6fFm4Y2sz9Vo/Fnjp1V/3XZXuss1a631mhOVyStd0q6kpEqo+fdJCrmKnv54LHiU+rOnS5o/xlt3RHswNfNQbvTVOpdDHgePI9HVEtXLHNXSs9WxQMcvS5fLmVWonnw7jheLZ6x05psWhyXn5+UJy7hti+HagbbrVotpbBSWGsw+VK2wS1CqrZZ1aqTNqHoiuXvupVc/jnrRq8cJwQUyzFuKWhm0tb4opTlt0VqXPYJu7tdxfbZdFrpO9rlaktNVU00Lk9qPbIreF9/C+3gteLT6sudJm""" & vbCrLf
    t = t & "    t = t & ""iduFMvZxtP110r0H11xzOcOjt14z3HlobJQfGNNJJNMlJWxo17mSKyPl1RGidTk81544IMmStrRMei9ptPkx47xaOcx/1Ej+5wbz/wDM1/3itX/uibxqfVS/RZ/2/wC4Wd7ENKs90Z26WnBNSrD8T3ymr66eWl+FQ1HSySZXMXrhe9i8ovPg76yrltFrbw1dJjtixRW0c0hSNZV49o9tS19161axzJ9J8C+PbZQY4ygqJ/jSipeidKmd6s6Z5mOX5L2ryiKnj588lnDkrSNpZut0+TLeJpG/Jqfadsa3S6abicGzvNtLvi2x2e4unrar47t03dM7p7eeiKoc93i5PBrVXxOsmWlqzESh0+lzUyxa0cvwtmKjYV2bzOzTuuc5PcNVdvyULLhdJHVV0xyolbTsmqHLy+amkdwxqvVeXRvVreVcqOTnpSzjzbRtZm6nRTeePH/CEdZsz3U0Nc63zaD5e6Vq9Kuh""" & vbCrLf
    t = t & "    t = t & ""oHSxc+6RnLFT38k3iU+qhOmzRy4Zbr0M7LnXPO7xS1mrFPHguONej6jvZ457hPH6tiiYrmsVfLqlVOnnnpd5LxbPWOifFoMl5+flDrXaRYZjOnGudiwDDbXHbrJj+HW6io6dnj0sSWocrlXzc5znOc5y+LnOVV8VPcMzau8udbWKZIrXpEOJ2aX0xcM/Vrr/AFfOe5uyXmi8+Pz/AEu0KLdAAAAAAAAAAAAAAAAAAAAAAMVcKNY3LPEnyF+cieilfJTbnCtlx7fNDgkSAAAAAAAAAAfqON8r0jYnKqexEzO0PYibTtDN01O2miRjfFfNy+1S1WvDGy5SkUjZ9jp2AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAU4dq19Kdv2at/wDxzFzB2MTX+d+HWuzS+mLhn6tdf6vnOs3ZLnRefH5/pdoUW6AAAAAAAAAAAAAA""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAfxURU4VPADG1dtVFWSnTlPVns+ogvi9aq18PrVj1RUXhUIUAAAAAAAD6wU0tQ7pjb4eqr5IdVrNujqtJv0ZempY6ZvDfFy+bvaWa0iq3SkUh9zp2AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAKou0u0X1izzckl9wfSfMsitv7HqGH4ZabFVVcHeNfL1M7yJjm9ScpynPKcoW8NqxXnLI12K98u9YmeTr3Z76Ha14XutxPIsx0fzew2qmp7k2avueP1dLTxq6hma1HSSRo1OXKiJyviqoh7ltWaTES40eLJXNE2rMfhb8U20AAAAAAAAAAAAAAAAAAAAAAAAHwno4Kjxe3h36SeZxakW6uLY626uBLapm+MTken4KRTimOiC2GY6OM+mqGfOhen3Ec1mPRHNLR1h+FRU80U8cv62OR3zWOX6kG0y92mX""" & vbCrLf
    t = t & "    t = t & ""2joKqT/JK1Pa7wO4x2l3GK0+jmQ2qNvjO/rX2J4ISVxRHVLXDEdzmta1jUaxqIieiEsRt0TRERyh+j16AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA""" & vbCrLf
    t = t & "    t = t & ""AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAD//2Q==""" & vbCrLf
    t = t & "    LogoJpeg = t" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Sub AfficherLogo()" & vbCrLf
    t = t & "    Dim fso As Object, xml As Object, buf As Object, pic As Object, nom As String, z As Object" & vbCrLf
    t = t & "    On Error GoTo repli" & vbCrLf
    t = t & "    Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf
    t = t & "    nom = fso.BuildPath(fso.GetSpecialFolder(2).Path, fso.GetTempName & "".jpg"")" & vbCrLf
    t = t & "    Set xml = CreateObject(""MSXML2.DOMDocument.6.0"").createElement(""image"")" & vbCrLf
    t = t & "    xml.DataType = ""bin.base64""" & vbCrLf
    t = t & "    xml.Text = LogoJpeg()" & vbCrLf
    t = t & "    Set buf = CreateObject(""ADODB.Stream"")" & vbCrLf
    t = t & "    buf.Type = 1: buf.Open" & vbCrLf
    t = t & "    buf.Write xml.nodeTypedValue" & vbCrLf
    t = t & "    buf.SaveToFile nom, 1: buf.Close" & vbCrLf
    t = t & "    Set pic = Me.Controls.Add(""Forms.Image.1"", ""imgMarqueMono"", True)" & vbCrLf
    t = t & "    With pic" & vbCrLf
    t = t & "        .Left = 12: .Top = 2: .Width = 138: .Height = 46" & vbCrLf
    t = t & "        .BorderStyle = 0: .PictureSizeMode = 3: .BackColor = vbWhite" & vbCrLf
    t = t & "        Set .Picture = LoadPicture(nom)" & vbCrLf
    t = t & "        .ZOrder 0" & vbCrLf
    t = t & "    End With" & vbCrLf
    t = t & "    On Error Resume Next" & vbCrLf
    t = t & "    fso.DeleteFile nom" & vbCrLf
    t = t & "    Exit Sub" & vbCrLf
    t = t & "repli:" & vbCrLf
    t = t & "    On Error Resume Next" & vbCrLf
    t = t & "    If Not pic Is Nothing Then pic.Visible = False" & vbCrLf
    t = t & "    If Len(nom) > 0 Then fso.DeleteFile nom" & vbCrLf
    t = t & "    Set z = LabelAt(""monabanq"", 20, 8, 155, 21): z.ForeColor = berry" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Function Norm(ByVal x As Variant) As String" & vbCrLf
    t = t & "    Norm = UCase$(Trim$(Replace(Replace(Replace(Replace(CStr(x), ChrW(160), "" ""), vbCr, "" ""), vbLf, "" ""), vbTab, "" "")))" & vbCrLf
    t = t & "    Do While InStr(Norm, ""  "") > 0" & vbCrLf
    t = t & "        Norm = Replace(Norm, ""  "", "" "")" & vbCrLf
    t = t & "    Loop" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Function IdKey(ByRef a As Variant, ByVal r As Long) As String" & vbCrLf
    t = t & "    Dim j As Long, t As String" & vbCrLf
    t = t & "    For j = 1 To 8" & vbCrLf
    t = t & "        If j = 4 Then t = CStr(Int(a(r, j))) Else t = Norm(a(r, j))" & vbCrLf
    t = t & "        IdKey = IdKey & Len(t) & ""#"" & t" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Function InList(ByVal v As Variant, ByVal col As Long) As Long" & vbCrLf
    t = t & "    Dim r As Long" & vbCrLf
    t = t & "    If Norm(v) = """" Then Exit Function" & vbCrLf
    t = t & "    For r = 2 To cfg.Cells(cfg.Rows.Count, col).End(xlUp).Row" & vbCrLf
    t = t & "        If Norm(cfg.Cells(r, col).Value2) = Norm(v) Then InList = r: Exit Function" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Sub ValidateLine(ByRef a As Variant, ByVal r As Long)" & vbCrLf
    t = t & "    Dim idx As Long" & vbCrLf
    t = t & "    If Norm(a(r, 2)) = """" Or Norm(a(r, 8)) = """" Then Err.Raise 5, , ""Le numéro de dossier et le commentaire sont obligatoires.""" & vbCrLf
    t = t & "    idx = InList(a(r, 5), 8)" & vbCrLf
    t = t & "    If idx < 2 Or idx > 4 Then Err.Raise 5, , ""Choisissez une activité.""" & vbCrLf
    t = t & "    If InList(a(r, 6), 7 + idx) = 0 Then Err.Raise 5, , ""Choisissez une typologie associée à cette activité.""" & vbCrLf
    t = t & "    If InList(a(r, 7), 12) = 0 Then Err.Raise 5, , ""Choisissez une action.""" & vbCrLf
    t = t & "    If a(r, 3) < 1 Or a(r, 3) > 100 Or a(r, 3) <> Int(a(r, 3)) Or (a(r, 3) <> 1 And Not MultiOK(a(r, 6))) Then Err.Raise 5, , ""Quantité non autorisée.""" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Function Known(ByVal skip As Long, ByVal exporting As Boolean) As Object" & vbCrLf
    t = t & "    Dim dict As Object, sh As Worksheet, a, r As Long, i As Long" & vbCrLf
    BlocFormulaire280 = t
End Function
Private Function BlocFormulaire350() As String
    Dim t As String
    t = t & "    Set dict = CreateObject(""Scripting.Dictionary"")" & vbCrLf
    t = t & "    For i = 1 To 2" & vbCrLf
    t = t & "        If i = 1 Then Set sh = ThisWorkbook.Sheets(""HistoriqueF"") Else Set sh = ws" & vbCrLf
    t = t & "        a = sh.Range(""A1:L"" & LastRow(sh)).Value2" & vbCrLf
    t = t & "        For r = 2 To UBound(a)" & vbCrLf
    t = t & "            If Norm(a(r, 1)) = Norm(agent) Then" & vbCrLf
    t = t & "                If i = 1 Or (r <> skip And a(r, 12) <> ""Supprimée"" And a(r, 12) <> ""Interrompue"" And Not (exporting And a(r, 12) = ""Ajoutée"")) Then dict(IdKey(a, r)) = True" & vbCrLf
    t = t & "            End If" & vbCrLf
    t = t & "        Next" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    Set Known = dict" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Sub Submit(ByVal editMode As Boolean)" & vbCrLf
    t = t & "    Dim a, r As Long, dict As Object" & vbCrLf
    t = t & "    On Error GoTo fail" & vbCrLf
    t = t & "    If activeRow > 0 Then Exit Sub" & vbCrLf
    t = t & "    If editMode Then" & vbCrLf
    t = t & "        r = picked" & vbCrLf
    t = t & "        If r < 2 Then Err.Raise 5, , ""Sélectionnez une ligne à modifier.""" & vbCrLf
    t = t & "        If ws.Cells(r, 12) <> ""Ajoutée"" Then Err.Raise 5, , ""Seules les lignes ajoutées en attente sont modifiables.""" & vbCrLf
    t = t & "    Else" & vbCrLf
    t = t & "        r = LastRow(ws) + 1" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "    a = ws.Cells(r, 1).Resize(1, 12).Value2" & vbCrLf
    t = t & "    a(1, 1) = agent: a(1, 2) = Trim$(txtDossier.Value): a(1, 3) = qty.ListIndex + 1" & vbCrLf
    t = t & "    If Not editMode Then a(1, 4) = CDbl(Now): a(1, 11) = r - 1: a(1, 12) = ""En cours""" & vbCrLf
    t = t & "    a(1, 5) = cboTache.Value: a(1, 6) = cboTypologie.Value: a(1, 7) = act.Value: a(1, 8) = Trim$(txtCommentaire.Value)" & vbCrLf
    t = t & "    ValidateLine a, 1" & vbCrLf
    t = t & "    Set dict = Known(r, False)" & vbCrLf
    t = t & "    If dict.Exists(IdKey(a, 1)) Then Err.Raise 5, , ""Ce dossier a déjà été saisi à cette date avec les mêmes informations.""" & vbCrLf
    t = t & "    If editMode Then" & vbCrLf
    t = t & "        If MsgBox(""Confirmer la modification du dossier "" & a(1, 2) & "" ?"", vbYesNo + vbQuestion) <> vbYes Then Exit Sub" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "    FormatLine ws, r" & vbCrLf
    t = t & "    ws.Cells(r, 1).Resize(1, 12).Value2 = a" & vbCrLf
    t = t & "    If Not editMode Then activeRow = r: clockLabel.Caption = ""00:00:00""" & vbCrLf
    t = t & "    ResetFields" & vbCrLf
    t = t & "    If editMode Then MsgBox ""Modification enregistrée dans la liste."", vbInformation" & vbCrLf
    t = t & "    Exit Sub" & vbCrLf
    t = t & "fail:" & vbCrLf
    t = t & "    MsgBox Err.Description, vbExclamation, ""MONABANQ""" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdAjouter_Click()" & vbCrLf
    t = t & "    Submit False" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdModifier_Click()" & vbCrLf
    t = t & "    Submit True" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdTerminer_Click()" & vbCrLf
    t = t & "    Dim stamp As Date, seconds As Long" & vbCrLf
    t = t & "    If activeRow = 0 Then Exit Sub" & vbCrLf
    t = t & "    stamp = Now: seconds = DateDiff(""s"", CDate(ws.Cells(activeRow, 4).Value2), stamp)" & vbCrLf
    t = t & "    If seconds < 1 Then MsgBox ""Attendez au moins une seconde avant de terminer."": Exit Sub" & vbCrLf
    t = t & "    ws.Cells(activeRow, 9).Value2 = CDbl(stamp): ws.Cells(activeRow, 10).Value2 = seconds / 86400#" & vbCrLf
    t = t & "    ws.Cells(activeRow, 12) = ""Ajoutée"": activeRow = 0" & vbCrLf
    t = t & "    clockLabel.Caption = FormaterDuree(seconds / 86400#)" & vbCrLf
    t = t & "    ResetFields" & vbCrLf
    t = t & "    MsgBox ""Traitement terminé. Durée de "" & clockLabel.Caption, vbInformation" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdSupprimer_Click()" & vbCrLf
    t = t & "    If picked < 2 Or activeRow > 0 Then MsgBox ""Sélectionnez une ligne en attente."": Exit Sub" & vbCrLf
    t = t & "    If ws.Cells(picked, 12) <> ""Ajoutée"" And ws.Cells(picked, 12) <> ""Interrompue"" Then MsgBox ""Cette ligne est verrouillée."": Exit Sub" & vbCrLf
    t = t & "    If MsgBox(""Supprimer le dossier "" & ws.Cells(picked, 2).Value & "" de la liste ?"", vbQuestion + vbYesNo) <> vbYes Then Exit Sub" & vbCrLf
    t = t & "    ws.Cells(picked, 12) = ""Supprimée"": ResetFields" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdEnregistrer_Click()" & vbCrLf
    t = t & "    Dim a, dict As Object, r As Long, n As Long, h As Worksheet, dest As Long, saved As Long, msg As String" & vbCrLf
    t = t & "    On Error GoTo fail" & vbCrLf
    t = t & "    If activeRow > 0 Then Exit Sub" & vbCrLf
    t = t & "    Set h = ThisWorkbook.Sheets(""HistoriqueF"")" & vbCrLf
    BlocFormulaire350 = t
End Function
Private Function BlocFormulaire420() As String
    Dim t As String
    t = t & "    Set dict = Known(0, True)" & vbCrLf
    t = t & "    a = ws.Range(""A1:L"" & LastRow(ws)).Value2" & vbCrLf
    t = t & "    For r = 2 To UBound(a)" & vbCrLf
    t = t & "        If a(r, 1) = agent Then" & vbCrLf
    t = t & "            If a(r, 12) = ""Interrompue"" Then Err.Raise 5, , ""Supprimez la ligne interrompue du dossier "" & a(r, 2) & "".""" & vbCrLf
    t = t & "            If a(r, 12) = ""Ajoutée"" Then" & vbCrLf
    t = t & "                ValidateLine a, r" & vbCrLf
    t = t & "                If a(r, 10) <= 0 Or a(r, 9) <= a(r, 4) Or Abs(a(r, 9) - a(r, 4) - a(r, 10)) > 0.000001 Then Err.Raise 5, , ""Durée invalide. Supprimez la ligne du dossier "" & a(r, 2)" & vbCrLf
    t = t & "                If dict.Exists(IdKey(a, r)) Then Err.Raise 5, , ""Doublon détecté avant export pour le dossier "" & a(r, 2)" & vbCrLf
    t = t & "                dict(IdKey(a, r)) = True: n = n + 1" & vbCrLf
    t = t & "            End If" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    If n = 0 Then MsgBox ""Aucune ligne à enregistrer."": Exit Sub" & vbCrLf
    t = t & "    If MsgBox(""Enregistrer "" & n & "" ligne(s) en attente, toutes dates confondues, dans le dossier suivant ?"" & vbCrLf & cfg.Range(""B9"").Value, vbYesNo + vbQuestion) <> vbYes Then Exit Sub" & vbCrLf
    t = t & "    ThisWorkbook.Save" & vbCrLf
    t = t & "    For r = 2 To UBound(a)" & vbCrLf
    t = t & "        If a(r, 1) = agent And a(r, 12) = ""Ajoutée"" Then" & vbCrLf
    t = t & "            dest = LastRow(h) + 1: FormatLine h, dest" & vbCrLf
    t = t & "            AppendCSV CheminCsv(agent, CDate(a(r, 4))), a, r" & vbCrLf
    t = t & "            h.Cells(dest, 1).Resize(1, 10).Value2 = ws.Cells(r, 1).Resize(1, 10).Value2" & vbCrLf
    t = t & "            ws.Cells(r, 12) = ""Enregistrée"": saved = saved + 1" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    RefreshList: ActualiserDashboard" & vbCrLf
    t = t & "    ThisWorkbook.Save" & vbCrLf
    t = t & "    MsgBox saved & "" ligne(s) exportée(s) et conservée(s) dans HistoriqueF."", vbInformation" & vbCrLf
    t = t & "    Exit Sub" & vbCrLf
    t = t & "fail:" & vbCrLf
    t = t & "    msg = Err.Description" & vbCrLf
    t = t & "    On Error Resume Next" & vbCrLf
    t = t & "    RefreshList" & vbCrLf
    t = t & "    If saved > 0 Then ThisWorkbook.Save" & vbCrLf
    t = t & "    MsgBox saved & "" ligne(s) exportée(s). "" & msg, vbExclamation, ""MONABANQ""" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdDashboard_Click()" & vbCrLf
    t = t & "    If ActiveSheet Is ThisWorkbook.Sheets(""Dashboard"") Then" & vbCrLf
    t = t & "        ActualiserDashboard" & vbCrLf
    t = t & "    Else" & vbCrLf
    t = t & "        ThisWorkbook.Sheets(""Dashboard"").Activate" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "    Me.Hide" & vbCrLf
    t = t & "    MsgBox ""Pour reprendre la saisie, double-cliquez sur la barre verte de la feuille Saisie. Le chronomètre actif continue."", vbInformation" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub cmdFermer_Click()" & vbCrLf
    t = t & "    Unload Me" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf
    t = t & "    Dim t As String" & vbCrLf
    t = t & "    On Error GoTo fail" & vbCrLf
    t = t & "    If ws Is Nothing Then Exit Sub" & vbCrLf
    t = t & "    If busy Then StopClock: Set currentForm = Nothing: Exit Sub" & vbCrLf
    t = t & "    t = ""Fermer le formulaire ?""" & vbCrLf
    t = t & "    If Application.CountIfs(ws.Columns(1), agent, ws.Columns(12), ""Ajoutée"") > 0 Then t = ""Des lignes restent à exporter. Fermer et les conserver en attente ?""" & vbCrLf
    t = t & "    If activeRow > 0 Then t = t & vbCrLf & ""Le traitement en cours sera interrompu et devra être supprimé.""" & vbCrLf
    t = t & "    If MsgBox(t, vbYesNo + vbQuestion) <> vbYes Then Cancel = True: Exit Sub" & vbCrLf
    t = t & "    If activeRow > 0 Then ws.Cells(activeRow, 12) = ""Interrompue""" & vbCrLf
    t = t & "    ThisWorkbook.Save" & vbCrLf
    t = t & "    StopClock" & vbCrLf
    t = t & "    Set currentForm = Nothing" & vbCrLf
    t = t & "    Exit Sub" & vbCrLf
    t = t & "fail:" & vbCrLf
    t = t & "    Cancel = True" & vbCrLf
    t = t & "    If activeRow > 0 Then ws.Cells(activeRow, 12) = ""En cours""" & vbCrLf
    t = t & "    MsgBox Err.Description, vbExclamation" & vbCrLf
    t = t & "End Sub" & vbCrLf
    BlocFormulaire420 = t
End Function
Private Function CodeFormulaire() As String
    CodeFormulaire = BlocFormulaire0() & BlocFormulaire70() & BlocFormulaire140() & BlocFormulaire210() & BlocFormulaire280() & BlocFormulaire350() & BlocFormulaire420()
End Function
Private Function BlocModuleMono0() As String
    Dim t As String
    t = t & "Option Explicit" & vbCrLf
    t = t & "Public currentForm As frmMonabanqX" & vbCrLf
    t = t & "Private nextTime As Date, proc As String" & vbCrLf
    t = t & "Public Sub OuvrirMonabanq()" & vbCrLf
    t = t & "    On Error GoTo fail" & vbCrLf
    t = t & "    If ThisWorkbook.ReadOnly Then MsgBox ""Ouvrez une copie accessible en écriture."": Exit Sub" & vbCrLf
    t = t & "    If Len(Environ$(""USERNAME"")) = 0 Then MsgBox ""Identifiant Windows indisponible."": Exit Sub" & vbCrLf
    t = t & "    If currentForm Is Nothing Then Set currentForm = New frmMonabanqX" & vbCrLf
    t = t & "    If Not currentForm.Visible Then currentForm.Show vbModeless" & vbCrLf
    t = t & "    StopClock" & vbCrLf
    t = t & "    HorlogeMono" & vbCrLf
    t = t & "    Exit Sub" & vbCrLf
    t = t & "fail:" & vbCrLf
    t = t & "    MsgBox ""Ouverture impossible. "" & Err.Number & "" - "" & Err.Description, vbCritical" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Public Sub StopClock()" & vbCrLf
    t = t & "    On Error Resume Next" & vbCrLf
    t = t & "    If nextTime <> 0 Then Application.OnTime nextTime, proc, , False" & vbCrLf
    t = t & "    nextTime = 0" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Public Sub HorlogeMono()" & vbCrLf
    t = t & "    If currentForm Is Nothing Then Exit Sub" & vbCrLf
    t = t & "    currentForm.Tick" & vbCrLf
    t = t & "    proc = ""'"" & Replace(ThisWorkbook.Name, ""'"", ""''"") & ""'!HorlogeMono""" & vbCrLf
    t = t & "    nextTime = Now + TimeSerial(0, 0, 1)" & vbCrLf
    t = t & "    Application.OnTime nextTime, proc" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Public Function LastRow(ByVal sh As Worksheet) As Long" & vbCrLf
    t = t & "    LastRow = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Public Sub FormatLine(ByVal sh As Worksheet, ByVal r As Long)" & vbCrLf
    t = t & "    sh.Cells(r, 1).Resize(1, 2).NumberFormat = ""@""" & vbCrLf
    t = t & "    sh.Cells(r, 5).Resize(1, 4).NumberFormat = ""@""" & vbCrLf
    t = t & "    sh.Cells(r, 4).NumberFormat = ""dd/mm/yyyy hh:mm:ss""" & vbCrLf
    t = t & "    sh.Cells(r, 9).NumberFormat = ""dd/mm/yyyy hh:mm:ss""" & vbCrLf
    t = t & "    sh.Cells(r, 10).NumberFormat = ""[h]:mm:ss""" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Public Sub AppendCSV(ByVal filePath As String, ByRef a As Variant, ByVal r As Long)" & vbCrLf
    t = t & "    Dim stm As Object, txt As String, header As String, fields(0 To 9) As String, j As Long, v As Variant" & vbCrLf
    t = t & "    header = ""PersoID;N° de dossier;nombre de dossiers;date/heure de début;Activité;Typologie;Action;commentaire;date/heure de fin;DMT (hh:mm:ss)""" & vbCrLf
    t = t & "    Set stm = CreateObject(""ADODB.Stream""): stm.Type = 2: stm.Charset = ""utf-8"": stm.Open" & vbCrLf
    t = t & "    If Dir$(filePath) <> """" Then stm.LoadFromFile filePath: txt = stm.ReadText" & vbCrLf
    t = t & "    stm.Close" & vbCrLf
    t = t & "    If Len(txt) = 0 Then txt = header" & vbCrLf
    t = t & "    If StrComp(Replace(Split(txt, vbLf)(0), vbCr, """"), header, vbTextCompare) <> 0 Then Err.Raise 5, , ""En-tête CSV incompatible. Vérifiez le dossier en B9. Fichier conservé "" & filePath" & vbCrLf
    t = t & "    If Right$(txt, 1) <> vbLf Then txt = txt & vbCrLf" & vbCrLf
    t = t & "    For j = 1 To 10" & vbCrLf
    t = t & "        v = a(r, j)" & vbCrLf
    t = t & "        If j = 4 Or j = 9 Then v = Format$(CDate(v), ""yyyy-mm-dd hh:nn:ss"")" & vbCrLf
    t = t & "        If j = 10 Then v = FormaterDuree(CDbl(v))" & vbCrLf
    t = t & "        fields(j - 1) = CsvField(v)" & vbCrLf
    t = t & "    Next" & vbCrLf
    t = t & "    stm.Open: stm.Type = 2: stm.Charset = ""utf-8""" & vbCrLf
    t = t & "    stm.WriteText txt & Join(fields, "";"") & vbCrLf" & vbCrLf
    t = t & "    stm.SaveToFile filePath, 2: stm.Close" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Public Function FormaterDuree(ByVal jours As Double) As String" & vbCrLf
    t = t & "    Dim secondes As Long, heures As Long, minutes As Long" & vbCrLf
    t = t & "    secondes = CLng(Application.Max(0, jours * 86400))" & vbCrLf
    t = t & "    heures = secondes \ 3600" & vbCrLf
    t = t & "    minutes = (secondes Mod 3600) \ 60" & vbCrLf
    t = t & "    FormaterDuree = Format$(heures, ""00"") & "":"" & Format$(minutes, ""00"") & "":"" & Format$(secondes Mod 60, ""00"")" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Public Function CheminCsv(ByVal agent As String, ByVal stamp As Date) As String" & vbCrLf
    t = t & "    Dim base As String, root As String, folder As String, fileName As String" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "    base = Trim$(CStr(ThisWorkbook.Worksheets(""Configuration"").Range(""B9"").value))" & vbCrLf
    t = t & "    If Len(base) = 0 Then" & vbCrLf
    t = t & "        Err.Raise vbObjectError + 2120, ""MONABANQ"", _" & vbCrLf
    t = t & "            ""Renseignez Configuration!B9 avec le dossier de destination des fichiers CSV.""" & vbCrLf
    BlocModuleMono0 = t
End Function
Private Function BlocModuleMono70() As String
    Dim t As String
    t = t & "    End If" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "    base = Replace(base, ""/"", Application.PathSeparator)" & vbCrLf
    t = t & "    Do While Len(base) > 3 And Right$(base, 1) = Application.PathSeparator" & vbCrLf
    t = t & "        base = Left$(base, Len(base) - 1)" & vbCrLf
    t = t & "    Loop" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "    If (Len(base) >= 3 And Mid$(base, 2, 2) = "":"" & Application.PathSeparator) _" & vbCrLf
    t = t & "       Or Left$(base, 2) = Application.PathSeparator & Application.PathSeparator _" & vbCrLf
    t = t & "       Or Left$(base, 1) = Application.PathSeparator Then" & vbCrLf
    t = t & "        root = base" & vbCrLf
    t = t & "    Else" & vbCrLf
    t = t & "        If Len(ThisWorkbook.Path) = 0 Then" & vbCrLf
    t = t & "            Err.Raise vbObjectError + 2122, ""MONABANQ"", _" & vbCrLf
    t = t & "                ""Enregistrez d'abord le classeur .xlsm pour utiliser un dossier relatif.""" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "        root = ThisWorkbook.Path & Application.PathSeparator & base" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "    folder = root & Application.PathSeparator & Format$(stamp, ""yyyy"") & _" & vbCrLf
    t = t & "             Application.PathSeparator & Format$(stamp, ""mm"")" & vbCrLf
    t = t & "    CreerDossier folder" & vbCrLf
    t = t & "    fileName = NomFichier(agent) & "".csv""" & vbCrLf
    t = t & "    CheminCsv = folder & Application.PathSeparator & fileName" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Function CsvField(ByVal value As Variant) As String" & vbCrLf
    t = t & "    CsvField = """""""" & Replace(CStr(value), """""""", """""""""""") & """"""""" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "Private Sub CreerDossier(ByVal folderPath As String)" & vbCrLf
    t = t & "    Dim fso As Object, parent As String" & vbCrLf
    t = t & "    Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf
    t = t & "    If fso.FolderExists(folderPath) Then Exit Sub" & vbCrLf
    t = t & "    parent = fso.GetParentFolderName(folderPath)" & vbCrLf
    t = t & "    If Len(parent) > 0 And Not fso.FolderExists(parent) Then CreerDossier parent" & vbCrLf
    t = t & "    If Not fso.FolderExists(folderPath) Then fso.CreateFolder folderPath" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "Private Function NomFichier(ByVal value As String) As String" & vbCrLf
    t = t & "    Dim chars As Variant, i As Long" & vbCrLf
    t = t & "    chars = Array(""\"", ""/"", "":"", ""*"", ""?"", """""""", ""<"", "">"", ""|"")" & vbCrLf
    t = t & "    NomFichier = Trim$(value)" & vbCrLf
    t = t & "    For i = LBound(chars) To UBound(chars)" & vbCrLf
    t = t & "        NomFichier = Replace(NomFichier, CStr(chars(i)), ""_"")" & vbCrLf
    t = t & "    Next i" & vbCrLf
    t = t & "    If NomFichier = """" Then NomFichier = ""agent""" & vbCrLf
    t = t & "End Function" & vbCrLf
    t = t & "" & vbCrLf
    t = t & "" & vbCrLf
    BlocModuleMono70 = t
End Function
Private Function CodeModuleMono() As String
    CodeModuleMono = BlocModuleMono0() & BlocModuleMono70()
End Function
Private Function BlocDashboard0() As String
    Dim t As String
    t = t & "Option Explicit" & vbCrLf
    t = t & "Public Sub ActualiserDashboard()" & vbCrLf
    t = t & "    Dim d As Worksheet, sh As Worksheet, a, i As Long, r As Long, j As Long, n As Long, topRow As Long" & vbCrLf
    t = t & "    Dim firstDay As Long, lastDay As Long, dayId As Long, who As String, st As String, q As Long, dur As Double" & vbCrLf
    t = t & "    Dim tot As Long, elapsed As Double, daily(0 To 365) As Long, offsetDay As Long, k As Long" & vbCrLf
    t = t & "    Dim vol(1 To 42) As Long, cnt(1 To 43) As Long, timing(1 To 43) As Double, ch As ChartObject" & vbCrLf
    t = t & "    Dim groupTime(1 To 8) As Double, groupCount(1 To 8) As Long" & vbCrLf
    t = t & "    Dim vTyp(1 To 43) As Long, linesOut() As Variant, dest As Long, srcMap As Variant" & vbCrLf
    t = t & "    Dim oldEvents As Boolean, oldScreen As Boolean, detail(), maxN As Long, batch As Long" & vbCrLf
    t = t & "    oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating" & vbCrLf
    t = t & "    On Error GoTo fail" & vbCrLf
    t = t & "    Application.EnableEvents = False: Application.ScreenUpdating = False" & vbCrLf
    t = t & "    Set d = ThisWorkbook.Sheets(""Dashboard"")" & vbCrLf
    t = t & "    With d" & vbCrLf
    t = t & "        .Calculate" & vbCrLf
    t = t & "        If IsEmpty(.Range(""E2"").Value2) Then .Range(""E2"").Formula = ""=DATE(YEAR(TODAY()),MONTH(TODAY()),1)""" & vbCrLf
    t = t & "        If IsEmpty(.Range(""H2"").Value2) Then .Range(""H2"").Formula = ""=TODAY()""" & vbCrLf
    t = t & "        .Range(""B4,E4,H4,K4,N4,P4,K9:K11,K14:K16,K20:K24,O9:P43,N47:P49,N52:P56,R1:S367"").ClearContents" & vbCrLf
    t = t & "        topRow = LastRow(d)" & vbCrLf
    t = t & "        If topRow > 30 Then .Range(""A31:K"" & topRow).ClearContents" & vbCrLf
    t = t & "        If .ChartObjects.Count > 0 Then .ChartObjects(1).Delete" & vbCrLf
    t = t & "        firstDay = Int(CDbl(.Range(""E2"").Value2)): lastDay = Int(CDbl(.Range(""H2"").Value2))" & vbCrLf
    t = t & "        If firstDay < 1 Or lastDay < firstDay Then Err.Raise 5, , ""Vérifiez les dates de début et de fin.""" & vbCrLf
    t = t & "        who = Trim$(.Range(""B2"").Value)" & vbCrLf
    t = t & "        offsetDay = Application.Max(firstDay, lastDay - 365)" & vbCrLf
    t = t & "        srcMap = Array(1, 2, 4, 5, 6, 8, 3, 10, 0, 7, 9)" & vbCrLf
    t = t & "        ReDim linesOut(1 To LastRow(ThisWorkbook.Sheets(""HistoriqueF"")) + LastRow(ThisWorkbook.Sheets(""DATA_Temp"")), 1 To 11)" & vbCrLf
    t = t & "        For batch = 1 To 2" & vbCrLf
    t = t & "            If batch = 1 Then Set sh = ThisWorkbook.Sheets(""HistoriqueF"") Else Set sh = ThisWorkbook.Sheets(""DATA_Temp"")" & vbCrLf
    t = t & "            maxN = LastRow(sh)" & vbCrLf
    t = t & "            a = sh.Range(""A1:L"" & maxN).Value2" & vbCrLf
    t = t & "            For r = 2 To maxN" & vbCrLf
    t = t & "                dayId = Int(a(r, 4))" & vbCrLf
    t = t & "                If dayId >= firstDay And dayId <= lastDay And (who = """" Or StrComp(who, a(r, 1), vbTextCompare) = 0) Then" & vbCrLf
    t = t & "                    If batch = 1 Or a(r, 12) = ""Ajoutée"" Then" & vbCrLf
    t = t & "                        st = ""Enregistrée"": If batch = 2 Then st = ""Ajoutée""" & vbCrLf
    t = t & "                        n = n + 1: q = a(r, 3): dur = a(r, 10)" & vbCrLf
    t = t & "                        tot = tot + q: elapsed = elapsed + dur" & vbCrLf
    t = t & "                        If dayId >= offsetDay Then daily(dayId - offsetDay) = daily(dayId - offsetDay) + q" & vbCrLf
    t = t & "                        For i = 9 To 11" & vbCrLf
    t = t & "                            If Trim$(.Cells(i, 10).Value) = a(r, 5) Then" & vbCrLf
    t = t & "                                j = i - 8" & vbCrLf
    t = t & "                                vol(j) = vol(j) + q: groupTime(j) = groupTime(j) + dur: groupCount(j) = groupCount(j) + 1" & vbCrLf
    t = t & "                            End If" & vbCrLf
    t = t & "                        Next" & vbCrLf
    t = t & "                        For i = 20 To 24" & vbCrLf
    t = t & "                            If Trim$(.Cells(i, 10).Value) = a(r, 7) Then" & vbCrLf
    t = t & "                                j = i - 16" & vbCrLf
    t = t & "                                vol(j) = vol(j) + q: groupTime(j) = groupTime(j) + dur: groupCount(j) = groupCount(j) + 1" & vbCrLf
    t = t & "                            End If" & vbCrLf
    t = t & "                        Next" & vbCrLf
    t = t & "                        For i = 9 To 43" & vbCrLf
    t = t & "                            If Trim$(.Cells(i, 13).Value) = a(r, 5) And Trim$(.Cells(i, 14).Value) = a(r, 6) Then" & vbCrLf
    t = t & "                                cnt(i) = cnt(i) + 1: timing(i) = timing(i) + dur" & vbCrLf
    t = t & "                                vTyp(i) = vTyp(i) + q" & vbCrLf
    t = t & "                                Exit For" & vbCrLf
    t = t & "                            End If" & vbCrLf
    t = t & "                        Next" & vbCrLf
    t = t & "                        For j = 1 To 11" & vbCrLf
    t = t & "                            If j = 9 Then" & vbCrLf
    t = t & "                                linesOut(n, j) = st" & vbCrLf
    t = t & "                            Else" & vbCrLf
    t = t & "                                linesOut(n, j) = a(r, srcMap(j - 1))" & vbCrLf
    t = t & "                            End If" & vbCrLf
    t = t & "                        Next" & vbCrLf
    t = t & "                    End If" & vbCrLf
    t = t & "                End If" & vbCrLf
    t = t & "            Next" & vbCrLf
    t = t & "        Next" & vbCrLf
    t = t & "        .Range(""B4"") = tot: .Range(""E4"") = lastDay - firstDay + 1" & vbCrLf
    BlocDashboard0 = t
End Function
Private Function BlocDashboard70() As String
    Dim t As String
    t = t & "        .Range(""H4"") = tot / (lastDay - firstDay + 1): .Range(""K4"") = n" & vbCrLf
    t = t & "        If n > 0 Then .Range(""N4"").Value2 = elapsed / n" & vbCrLf
    t = t & "        .Range(""P4"").Value2 = elapsed" & vbCrLf
    t = t & "        For j = 1 To 8" & vbCrLf
    t = t & "            If j <= 3 Then" & vbCrLf
    t = t & "                .Cells(j + 8, 11) = vol(j)" & vbCrLf
    t = t & "                If groupCount(j) > 0 Then .Cells(j + 13, 11).Value2 = groupTime(j) / groupCount(j)" & vbCrLf
    t = t & "                dest = j + 46" & vbCrLf
    t = t & "            Else" & vbCrLf
    t = t & "                .Cells(j + 16, 11) = vol(j)" & vbCrLf
    t = t & "                dest = j + 48" & vbCrLf
    t = t & "            End If" & vbCrLf
    t = t & "            .Cells(dest, 14) = vol(j)" & vbCrLf
    t = t & "            If tot > 0 Then .Cells(dest, 15) = vol(j) / tot" & vbCrLf
    t = t & "            If groupCount(j) > 0 Then .Cells(dest, 16).Value2 = groupTime(j) / groupCount(j)" & vbCrLf
    t = t & "        Next" & vbCrLf
    t = t & "        For i = 9 To 43" & vbCrLf
    t = t & "            .Cells(i, 15) = vTyp(i)" & vbCrLf
    t = t & "            If cnt(i) > 0 Then .Cells(i, 16).Value2 = timing(i) / cnt(i)" & vbCrLf
    t = t & "        Next" & vbCrLf
    t = t & "        If n > 0 Then" & vbCrLf
    t = t & "            dest = 30 + n" & vbCrLf
    t = t & "            .Range(""A31:B"" & dest).NumberFormat = ""@""" & vbCrLf
    t = t & "            .Range(""D31:F"" & dest).NumberFormat = ""@""" & vbCrLf
    t = t & "            .Range(""C31:C"" & dest).NumberFormat = ""dd/mm/yyyy hh:mm:ss""" & vbCrLf
    t = t & "            .Range(""K31:K"" & dest).NumberFormat = ""dd/mm/yyyy hh:mm:ss""" & vbCrLf
    t = t & "            .Range(""H31:H"" & dest).NumberFormat = ""[h]:mm:ss""" & vbCrLf
    t = t & "            .Range(""F31:F"" & dest).WrapText = True" & vbCrLf
    t = t & "            With .Range(""A31:K"" & dest)" & vbCrLf
    t = t & "                .Value2 = linesOut" & vbCrLf
    t = t & "                .VerticalAlignment = xlCenter" & vbCrLf
    t = t & "                .Font.Size = 10" & vbCrLf
    t = t & "                .Rows.AutoFit" & vbCrLf
    t = t & "            End With" & vbCrLf
    t = t & "        End If" & vbCrLf
    t = t & "        .Range(""R1"") = ""Jour"": .Range(""S1"") = ""Dossiers""" & vbCrLf
    t = t & "        For i = 0 To lastDay - offsetDay" & vbCrLf
    t = t & "            .Cells(i + 2, 18).NumberFormat = ""@""" & vbCrLf
    t = t & "            .Cells(i + 2, 18) = Format$(CDate(offsetDay + i), ""dd/mm"")" & vbCrLf
    t = t & "            .Cells(i + 2, 19) = daily(i)" & vbCrLf
    t = t & "        Next" & vbCrLf
    t = t & "        Set ch = .ChartObjects.Add(.Range(""A8"").Left, .Range(""A8"").Top, .Range(""A8:I8"").Width, .Range(""A8:A26"").Height)" & vbCrLf
    t = t & "        With ch.Chart" & vbCrLf
    t = t & "            .ChartType = xlColumnClustered" & vbCrLf
    t = t & "            .PlotVisibleOnly = False" & vbCrLf
    t = t & "            Do While .SeriesCollection.Count > 0" & vbCrLf
    t = t & "                .SeriesCollection(1).Delete" & vbCrLf
    t = t & "            Loop" & vbCrLf
    t = t & "            With .SeriesCollection.NewSeries" & vbCrLf
    t = t & "                .Name = ""Dossiers""" & vbCrLf
    t = t & "                .XValues = d.Range(""R2:R"" & lastDay - offsetDay + 2)" & vbCrLf
    t = t & "                .Values = d.Range(""S2:S"" & lastDay - offsetDay + 2)" & vbCrLf
    t = t & "                .Format.Fill.ForeColor.RGB = RGB(160, 186, 5)" & vbCrLf
    t = t & "            End With" & vbCrLf
    t = t & "            .HasLegend = False" & vbCrLf
    t = t & "            .Axes(xlValue).MinimumScale = 0" & vbCrLf
    t = t & "            .Axes(xlCategory).TickLabelSpacing = Application.Max(1, Int((lastDay - offsetDay + 10) / 10))" & vbCrLf
    t = t & "            .ChartArea.Format.Line.Visible = 0" & vbCrLf
    t = t & "            .Axes(xlValue).HasMajorGridlines = True" & vbCrLf
    t = t & "            .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(230, 233, 227)" & vbCrLf
    t = t & "            If lastDay - offsetDay < 12 And tot > 0 Then .SeriesCollection(1).ApplyDataLabels" & vbCrLf
    t = t & "            If tot = 0 Then" & vbCrLf
    t = t & "                .HasTitle = True" & vbCrLf
    t = t & "                .ChartTitle.Text = ""Aucun dossier sur la période""" & vbCrLf
    t = t & "                .ChartTitle.Font.Size = 11" & vbCrLf
    t = t & "            End If" & vbCrLf
    t = t & "        End With" & vbCrLf
    t = t & "    End With" & vbCrLf
    t = t & "finish:" & vbCrLf
    t = t & "    Application.EnableEvents = oldEvents: Application.ScreenUpdating = oldScreen" & vbCrLf
    BlocDashboard70 = t
End Function
Private Function BlocDashboard140() As String
    Dim t As String
    t = t & "    Exit Sub" & vbCrLf
    t = t & "fail:" & vbCrLf
    t = t & "    MsgBox Err.Description, vbExclamation, ""Dashboard MONABANQ""" & vbCrLf
    t = t & "    Resume finish" & vbCrLf
    t = t & "End Sub" & vbCrLf
    BlocDashboard140 = t
End Function
Private Function CodeDashboard() As String
    CodeDashboard = BlocDashboard0() & BlocDashboard70() & BlocDashboard140()
End Function
Private Function BlocClasseur0() As String
    Dim t As String
    t = t & "Option Explicit" & vbCrLf
    t = t & "Private Sub Workbook_Open()" & vbCrLf
    t = t & "    OuvrirMonabanq" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub Workbook_BeforeClose(Cancel As Boolean)" & vbCrLf
    t = t & "    If Not currentForm Is Nothing Then" & vbCrLf
    t = t & "        Unload currentForm" & vbCrLf
    t = t & "        If Not currentForm Is Nothing Then Cancel = True: Exit Sub" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "    StopClock" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)" & vbCrLf
    t = t & "    If Sh.Name = ""Saisie"" And Target.Row = 4 Then" & vbCrLf
    t = t & "        Cancel = True" & vbCrLf
    t = t & "        OuvrirMonabanq" & vbCrLf
    t = t & "    End If" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)" & vbCrLf
    t = t & "    If Sh.Name <> ""Dashboard"" Then Exit Sub" & vbCrLf
    t = t & "    If Not Application.Intersect(Target, Sh.Range(""B2,E2,H2"")) Is Nothing Then ActualiserDashboard" & vbCrLf
    t = t & "End Sub" & vbCrLf
    t = t & "Private Sub Workbook_SheetActivate(ByVal Sh As Object)" & vbCrLf
    t = t & "    If Sh.Name = ""Dashboard"" Then ActualiserDashboard" & vbCrLf
    t = t & "End Sub" & vbCrLf
    BlocClasseur0 = t
End Function
Private Function CodeClasseur() As String
    CodeClasseur = BlocClasseur0()
End Function
