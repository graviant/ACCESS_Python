Option Compare Database
Option Explicit

' 1: все; 2: нижняя граница; 3: 0..30 дней; 4: дата прошла; 5: неполные данные.
Private mExpiryView As Long
Private Const ANY_INDICATOR As Long = 0

' Виртуальный пункт существует только в списке F2, а не в справочнике.
Private Sub SetupIndicatorList()
    Dim listSql As String
    listSql = "SELECT CLng(Count(*) * 0) AS [PickID], 'Любые показатели' AS [PickText], " & _
        "0 AS [PickOrder] FROM [1_Измеряемые показатели] " & _
        "UNION ALL SELECT [ID], [Измеряемый показатель], 1 FROM [1_Измеряемые показатели] " & _
        "WHERE [Измеряемый показатель] Is Not Null AND Len(Trim([Измеряемый показатель])) > 0 " & _
        "ORDER BY [PickOrder], [PickText];"
    With Me!cboIndicator
        .RowSource = listSql
        .ColumnCount = 3
        .ColumnWidths = "0;3402;0"
        .BoundColumn = 1
        .LimitToList = True
        .Requery
        .Value = ANY_INDICATOR
    End With
End Sub

Private Function DayLiteral(ByVal d As Date) As String
    DayLiteral = "#" & Format$(d, "mm\/dd\/yyyy") & "#"
End Function

Private Sub AddCond(ByRef cond As String, ByVal piece As String)
    If Len(piece) = 0 Then Exit Sub
    If Len(cond) > 0 Then cond = cond & " AND "
    cond = cond & "(" & piece & ")"
End Sub

Private Function ExpiryClause(ByRef title As String) As String
    Dim known As String
    Dim anchor As Date
    anchor = Date
    known = "[Дата_окончания] Is Not Null AND [Срок_годности_мес] > 0"
    Select Case mExpiryView
        Case 1
            title = "все даты"
        Case 2
            title = "с " & Format$(Me!fltExpFrom, "dd.mm.yyyy")
            ExpiryClause = known & " AND [Дата_окончания] >= " & DayLiteral(CDate(Me!fltExpFrom))
        Case 3
            title = "осталось 0-30 дней"
            ExpiryClause = known & " AND [Дата_окончания] >= " & DayLiteral(anchor) & _
                " AND [Дата_окончания] < " & DayLiteral(DateAdd("d", 31, anchor))
        Case 4
            title = "дата прошла"
            ExpiryClause = known & " AND [Дата_окончания] < " & DayLiteral(anchor)
        Case 5
            title = "уточнить данные"
            ExpiryClause = "[Дата_окончания] Is Null OR [Срок_годности_мес] Is Null OR [Срок_годности_мес] <= 0"
        Case Else
            Err.Raise vbObjectError + 513, , "Не выбран режим срока."
    End Select
End Function

Private Sub ApplyFilter()
    On Error GoTo Failed
    Dim cond As String
    Dim title As String
    Dim threshold As Double
    Dim msg As String
    Dim mark As Long
    AddCond cond, ExpiryClause(title)
    If Len(Trim$(Nz(Me!fltQtyFrom, ""))) > 0 Then
        If Not IsNumeric(Me!fltQtyFrom) Then GoTo BadQty
        threshold = CDbl(Me!fltQtyFrom)
        If threshold < 0 Or threshold > 2147483647 Or Fix(threshold) <> threshold Then GoTo BadQty
        AddCond cond, "[Остаток] >= " & CStr(CLng(threshold))
    End If
    If Not IsNull(Me!fltDateFrom) Then
        AddCond cond, "[Дата_выпуска] >= " & DayLiteral(CDate(Me!fltDateFrom))
    End If
    If Not IsNull(Me!fltArriveFrom) Then
        AddCond cond, "[Дата_прихода] >= " & DayLiteral(CDate(Me!fltArriveFrom))
    End If
    If Nz(Me!cboIndicator, ANY_INDICATOR) <> ANY_INDICATOR Then
        AddCond cond, "[id_партии] IN (SELECT v.[id_партии СО] " & _
            "FROM [6_Аттестованные значения] AS v INNER JOIN [2_Аттестованные характеристики СО] AS c " & _
            "ON v.[id_аттест_хар] = c.[ID] WHERE c.[Id_ИзмПок] = " & CLng(Me!cboIndicator) & ")"
    End If
    With Me.sfmList.Form
        .Filter = cond
        .FilterOn = (Len(cond) > 0)
    End With
    mark = RGB(15, 77, 133)
    If mExpiryView = 3 Or mExpiryView = 5 Then mark = RGB(140, 71, 0)
    If mExpiryView = 4 Then mark = RGB(165, 25, 35)
    Me!Label34.ForeColor = mark
    Me!Label34.Caption = "Срок: " & title & "   [выбрать]"
    Exit Sub
BadQty:
    Err.Raise vbObjectError + 514, , "Количество от: введите целое число от 0 до 2147483647 или очистите поле."
Failed:
    msg = Err.Description
    Me!Label34.Caption = "Фильтр не применён"
    MsgBox msg & vbCrLf & "Исправьте фильтры. Не используйте текущий список до исправления.", vbExclamation, "Перечень ГСО"
End Sub

Private Sub Label34_Click()
    On Error GoTo Failed
    Dim answer As String
    answer = Trim$(InputBox("1   Все даты, включая неизвестные" & vbCrLf & _
        "2   От сегодняшней даты включительно" & vbCrLf & _
        "3   Осталось от 0 до 30 дней включительно" & vbCrLf & _
        "4   Дата окончания уже прошла" & vbCrLf & _
        "5   Дата или срок требуют уточнения" & vbCrLf & vbCrLf & _
        "Введите номер. Остальные фильтры сохранятся.", "Срок годности"))
    Select Case answer
        Case ""
            Exit Sub
        Case "1", "2", "3", "4", "5"
            If answer = "2" Then
                Me!fltExpFrom = Date
            Else
                Me!fltExpFrom = Null
            End If
            mExpiryView = CLng(answer)
            ApplyFilter
        Case Else
            MsgBox "Выберите номер от 1 до 5. Фильтры не изменены.", vbInformation, "Срок годности"
    End Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Срок годности"
End Sub

Private Sub Form_Load()
    On Error GoTo Failed
    SetupIndicatorList
    With Me!Label34
        .OnClick = "[Event Procedure]"
        .Left = 45
        .Height = 300
        .Top = 525
        .Width = 4400
        .FontSize = 10
        .FontUnderline = True
        .ControlTipText = "Выбрать срок годности. Иные фильтры не сбрасываются."
    End With
    Select Case Nz(Me.OpenArgs, "")
        Case "GSO_ALL", "GSO_WRITE", "GSO_SOON", "GSO_PAST", "GSO_UNKNOWN"
            Me!fltQtyFrom = 1
            Me!fltExpFrom = Null
            Me!fltDateFrom = Null
            Me!fltArriveFrom = Null
            mExpiryView = 1
            Select Case Me.OpenArgs
                Case "GSO_SOON"
                    mExpiryView = 3
                Case "GSO_PAST"
                    mExpiryView = 4
                Case "GSO_UNKNOWN"
                    mExpiryView = 5
                Case "GSO_WRITE"
                    Me.Caption = "Списание: выберите партию и нажмите «Списать»"
            End Select
            ApplyFilter
        Case Else
            fltExpFrom_AfterUpdate
    End Select
    Exit Sub
Failed:
    MsgBox "Не удалось настроить фильтры F2: " & Err.Description, vbExclamation, "Перечень ГСО"
End Sub

Private Sub fltExpFrom_AfterUpdate()
    If IsNull(Me!fltExpFrom) Then
        mExpiryView = 1
    Else
        mExpiryView = 2
    End If
    ApplyFilter
End Sub

Private Sub cboIndicator_AfterUpdate()
    If IsNull(Me!cboIndicator) Then Me!cboIndicator = ANY_INDICATOR
    ApplyFilter
End Sub

Private Sub fltQtyFrom_AfterUpdate()
    ApplyFilter
End Sub

Private Sub fltDateFrom_AfterUpdate()
    ApplyFilter
End Sub

Private Sub fltArriveFrom_AfterUpdate()
    ApplyFilter
End Sub
