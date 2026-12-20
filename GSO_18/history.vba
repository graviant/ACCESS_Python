Option Compare Database
Option Explicit

Private mParty As Long
Private mGso As Long

Private Function PositiveId(ByVal token As String) As Long
    If Len(token) = 0 Or Len(token) > 10 Or token Like "*[!0-9]*" Then GoTo BadKey
    If CDbl(token) > 2147483647# Then GoTo BadKey
    PositiveId = CLng(token)
    If PositiveId > 0 Then Exit Function
BadKey:
    Err.Raise vbObjectError + 801, , "Не указана корректная партия. Откройте историю из списка ГСО."
End Function

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo Failed
    Dim args As Variant
    args = Split(Nz(Me.OpenArgs, ""), ":")
    If UBound(args) <> 1 Then Err.Raise vbObjectError + 802, , "Выберите партию в списке ГСО."
    mParty = PositiveId(CStr(args(0)))
    mGso = PositiveId(CStr(args(1)))
    Exit Sub
Failed:
    Cancel = True
    MsgBox Err.Description, vbInformation, "История партии"
End Sub

Private Function DateLabel(ByVal value As Variant) As String
    DateLabel = "не указана"
    If Not IsNull(value) Then DateLabel = Format$(value, "dd.mm.yyyy")
End Function

Private Sub Form_Load()
    On Error GoTo Failed
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim number As String, mark As String, shelf As String, expiry As String
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM [F2_2_GSO_List] WHERE [id_партии]=" & mParty & _
                             " AND [id_gso]=" & mGso & ";", dbOpenSnapshot)
    If rs.EOF Then Err.Raise vbObjectError + 803, , "Выбранная партия больше не найдена."
    number = Trim$(Nz(rs![НомерГСО], ""))
    If Len(number) = 0 Then number = "Без номера ГСО"
    mark = Trim$(Nz(rs![ОбозначениеСО], ""))
    If Len(mark) > 0 Then number = number & " | " & mark
    Me!txtTitle18 = Nz(rs![НаименованиеСО], "Наименование не указано")
    Me!txtNumber18 = number
    Me!txtLot18 = "Партия: " & Nz(rs![Номер_партии], "не указана") & "  |  Выпуск: " & DateLabel(rs![Дата_выпуска])
    shelf = "не указан"
    expiry = "не указана"
    If Nz(rs![Срок_годности_мес], 0) > 0 Then
        shelf = rs![Срок_годности_мес] & " мес."
        expiry = DateLabel(rs![Дата_окончания])
    End If
    Me!txtExpiry18 = "Срок: " & shelf & "  |  Дата окончания: " & expiry
    Me!txtBalance18 = "Остаток: " & Nz(rs![Остаток], 0) & " уп."
    rs.Close
    ShowHistory 0
    Exit Sub
Failed:
    Me!lblFilter18.Caption = "История недоступна: " & Err.Description
    MsgBox Me!lblFilter18.Caption, vbExclamation, "История партии"
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Function MovementSql(ByVal pid As Long, ByVal gid As Long, ByVal mode As Long) As String
    Dim sql As String
    sql = "SELECT l.[ID] AS [Строка], Format(h.[Дата],'dd.mm.yyyy') AS [Дата движения], " & _
          "Nz(h.[Вид_операции],'Не указан') AS [Операция], Nz(h.[Документ],'') AS [Документ], " & _
          "IIf(h.[Вид_операции]='Расход','-' & l.[Количество],'+' & l.[Количество]) AS [Изменение, уп], " & _
          "Trim(Nz(l.[Комментарии],'') & IIf(Len(Nz(l.[Комментарии],''))>0 AND Len(Nz(h.[Комментарий],''))>0,' | ','')" & _
          " & Nz(h.[Комментарий],'')) AS [Комментарий] " & _
          "FROM [11_Движение_Строки] AS l INNER JOIN [10_Движение_Шапка] AS h ON l.[id_движения]=h.[ID] " & _
          "WHERE l.[id_партии]=" & pid & " AND l.[id_gso]=" & gid
    Select Case mode
        Case 0
        Case 1: sql = sql & " AND h.[Вид_операции]='Приход'"
        Case 2: sql = sql & " AND h.[Вид_операции]='Расход'"
        Case Else: Err.Raise vbObjectError + 804, , "Неизвестный фильтр движений."
    End Select
    MovementSql = sql & " ORDER BY h.[Дата] DESC,h.[ID] DESC,l.[ID] DESC;"
End Function

Private Sub ShowHistory(ByVal mode As Long)
    On Error GoTo Failed
    Dim db As DAO.Database, rows As DAO.Recordset, sql As String, caption As String, details As String
    Select Case mode
        Case 0: caption = "Все движения"
        Case 1: caption = "Только приходы"
        Case 2: caption = "Только списания"
    End Select
    sql = MovementSql(mParty, mGso, mode)
    Set db = CurrentDb
    Set rows = db.OpenRecordset(sql, dbOpenSnapshot)
    If rows.EOF Then details = " | Записей нет"
    rows.Close
    Me!lstHistory18.RowSource = sql
    Me!lstHistory18.Value = Null
    Me!txtNote18 = Null
    Me!lblFilter18.Caption = caption & details
    Exit Sub
Failed:
    Me!lstHistory18.RowSource = ""
    Me!txtNote18 = Null
    Me!lblFilter18.Caption = "Не удалось открыть движения"
    MsgBox Err.Description, vbExclamation, "История партии"
End Sub

Private Sub cmdAll18_Click()
    ShowHistory 0
End Sub

Private Sub cmdArrive18_Click()
    ShowHistory 1
End Sub

Private Sub cmdSpent18_Click()
    ShowHistory 2
End Sub

Private Sub lstHistory18_AfterUpdate()
    On Error GoTo Failed
    Dim db As DAO.Database, rs As DAO.Recordset, lineId As Long, note As String, lineNote As String
    Me!txtNote18 = Null
    lineId = Nz(Me!lstHistory18.Value, 0)
    If lineId <= 0 Then Exit Sub
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT h.[Комментарий],l.[Комментарии] " & _
        "FROM [11_Движение_Строки] AS l INNER JOIN [10_Движение_Шапка] AS h ON l.[id_движения]=h.[ID] " & _
        "WHERE l.[ID]=" & lineId & " AND l.[id_партии]=" & mParty & " AND l.[id_gso]=" & mGso, dbOpenSnapshot)
    If Not rs.EOF Then
        note = Nz(rs.Fields(0).Value, "")
        lineNote = Nz(rs.Fields(1).Value, "")
        If Len(note) > 0 And Len(lineNote) > 0 Then note = note & vbCrLf
        Me!txtNote18 = note & lineNote
    End If
    rs.Close
    Exit Sub
Failed:
    Me!txtNote18 = "Не удалось показать комментарий: " & Err.Description
End Sub

Private Sub cmdClose18_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub
