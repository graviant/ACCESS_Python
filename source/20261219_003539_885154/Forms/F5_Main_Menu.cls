Option Compare Database
Option Explicit

Private mInTask As Boolean
Private mAsOf As Date

Private Sub Form_Load()
    RefreshTotals
End Sub

Private Sub Form_Timer()
    If Not mInTask And mAsOf <> Date Then RefreshTotals
End Sub

Private Sub RefreshTotals()
    On Error GoTo Failed
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim today As Date
    Dim lastDay As Date
    Dim expiry As Date
    Dim lots As Long
    Dim units As Double
    Dim soon As Long
    Dim past As Long
    Dim missing As Long
    Dim problem As String
    today = Date
    lastDay = DateAdd("d", 30, today)
    Me!lblDate.Caption = Format$(today, "dd.mm.yyyy")
    Set db = CurrentDb
    Set rs = db.OpenRecordset("F2_2_GSO_List", dbOpenSnapshot)
    Do Until rs.EOF
        If Nz(rs!Остаток, 0) >= 1 Then
            lots = lots + 1
            units = units + CDbl(rs!Остаток)
            If IsNull(rs!Дата_окончания) Or Nz(rs!Срок_годности_мес, 0) <= 0 Then
                missing = missing + 1
            Else
                expiry = DateValue(rs!Дата_окончания)
                If expiry < today Then
                    past = past + 1
                ElseIf expiry <= lastDay Then
                    soon = soon + 1
                End If
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Me!cmdLots.Caption = CStr(lots)
    Me!cmdUnits.Caption = Format$(units, "0")
    Me!cmdSoon.Caption = CStr(soon)
    Me!cmdPast.Caption = CStr(past)
    Me!lblInfo.Caption = "Партии с остатком от 1 шт.    |    Срок требует уточнения: " & CStr(missing)
    mAsOf = today
    Exit Sub
Failed:
    problem = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Me!cmdLots.Caption = "?"
    Me!cmdUnits.Caption = "?"
    Me!cmdSoon.Caption = "?"
    Me!cmdPast.Caption = "?"
    Me!lblInfo.Caption = "Нет данных. Нажмите «Обновить»."
    Me!lblInfo.ControlTipText = Left$(problem, 200)
    mAsOf = Date
End Sub

Private Sub LaunchTask(ByVal screenName As String, Optional ByVal launchKey As String = "")
    On Error GoTo Failed
    Dim problem As String
    If mInTask Then Exit Sub
    If CurrentProject.AllForms(screenName).IsLoaded Then
        MsgBox "Сначала закройте уже открытую форму: " & screenName, vbInformation, "Учёт ГСО"
        Exit Sub
    End If
    mInTask = True
    Me.Visible = False
    If launchKey = "GSO_NEW" Then
        DoCmd.OpenForm FormName:=screenName, View:=acNormal, DataMode:=acFormAdd, WindowMode:=acDialog, OpenArgs:=launchKey
    ElseIf Len(launchKey) > 0 Then
        DoCmd.OpenForm FormName:=screenName, View:=acNormal, WindowMode:=acDialog, OpenArgs:=launchKey
    Else
        DoCmd.OpenForm FormName:=screenName, View:=acNormal, WindowMode:=acDialog
    End If
BackHome:
    On Error Resume Next
    Me.Visible = True
    mInTask = False
    RefreshTotals
    If Len(problem) > 0 Then MsgBox problem, vbExclamation, "Учёт ГСО"
    Exit Sub
Failed:
    If Err.number <> 2501 Then problem = "Не удалось открыть форму: " & Err.Description
    Resume BackHome
End Sub

Private Sub cmdLots_Click()
    LaunchTask "F2_GSO_Browser", "GSO_ALL"
End Sub

Private Sub cmdUnits_Click()
    LaunchTask "F2_GSO_Browser", "GSO_ALL"
End Sub

Private Sub cmdSoon_Click()
    LaunchTask "F2_GSO_Browser", "GSO_SOON"
End Sub

Private Sub cmdPast_Click()
    LaunchTask "F2_GSO_Browser", "GSO_PAST"
End Sub

Private Sub lblInfo_Click()
    LaunchTask "F2_GSO_Browser", "GSO_UNKNOWN"
End Sub

Private Sub cmdFind_Click()
    LaunchTask "F2_GSO_Browser"
End Sub

Private Sub cmdDates_Click()
    LaunchTask "F2_GSO_Browser", "GSO_SOON"
End Sub

Private Sub cmdReceipt_Click()
    LaunchTask "F1_Приход", "GSO_NEW"
End Sub

Private Sub cmdWrite_Click()
    LaunchTask "F2_GSO_Browser", "GSO_WRITE"
End Sub

Private Sub cmdJournal_Click()
    LaunchTask "F4_GSO_Arrivals"
End Sub

Private Sub cmdAdd_Click()
    LaunchTask "F0_GSO_Add_New"
End Sub

Private Sub cmdRefresh_Click()
    RefreshTotals
End Sub

Private Sub cmdExit_Click()
    On Error GoTo Failed
    If mInTask Or Forms.Count > 1 Or Reports.Count > 0 Then
        MsgBox "Завершите работу и закройте остальные формы и отчёты.", vbInformation, "Учёт ГСО"
        Exit Sub
    End If
    If MsgBox("Завершить работу с базой ГСО?", vbQuestion + vbYesNo + vbDefaultButton2, "Выход") = vbYes Then
        DoCmd.Quit acQuitPrompt
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Выход"
End Sub
