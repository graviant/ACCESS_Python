Private Function NumberList(Optional ByVal prefix As String = "") As String
    Dim q As String, key As String
    key = Trim$(prefix)
    q = "SELECT DISTINCT [Номер ГСО] FROM [4_Номера и наименования СО] " & _
        "WHERE [Номер ГСО] Is Not Null AND Len(Trim([Номер ГСО])) > 0"
    If Len(key) > 0 Then
        q = q & " AND Left(Trim([Номер ГСО]), " & Len(key) & ") = '" & Replace(key, "'", "''") & "'"
    End If
    NumberList = q & " ORDER BY [Номер ГСО];"
End Function

Private Sub txtGsoNo_Enter()
    On Error GoTo Done
    If Me.NewRecord Then Me!txtGsoNo.RowSource = NumberList()
Done:
End Sub

Private Sub txtGsoNo_Change()
    If mUpdatingNumbers Then Exit Sub
    If Me.NewRecord Then Me.TimerInterval = 180
End Sub

Private Sub Form_Timer()
    On Error GoTo Failed
    Dim cbo As Access.ComboBox
    Dim entered As String, sql As String
    Dim pos As Long, selected As Long
    Me.TimerInterval = 0
    If Not Me.NewRecord Then Exit Sub
    If Me.ActiveControl.Name <> "txtGsoNo" Then Exit Sub
    Set cbo = Me!txtGsoNo
    entered = cbo.Text
    pos = cbo.SelStart
    selected = cbo.SelLength
    sql = NumberList(entered)
    If cbo.RowSource = sql Then Exit Sub
    mUpdatingNumbers = True
    cbo.RowSource = sql
    If cbo.Text <> entered Then cbo.Text = entered
    If cbo.ListCount > 0 Then cbo.Dropdown
    cbo.SelStart = pos
    cbo.SelLength = selected
    mUpdatingNumbers = False
    Exit Sub
Failed:
    mUpdatingNumbers = False
    If Not mSuggestionWarned Then
        mSuggestionWarned = True
        MsgBox "Не удалось обновить подсказки номера. Введённый номер можно проверить при сохранении.", _
               vbExclamation, "Номер ГСО"
    End If
End Sub

Private Function CardText(ByVal rs As DAO.Recordset) As String
    CardText = "Карточка № " & rs!ID & vbCrLf & _
        "Номер ГСО: " & Nz(rs![Номер ГСО], "") & vbCrLf & _
        "Наименование: " & Nz(rs![Наименование СО], "") & vbCrLf & _
        "Обозначение: " & Nz(rs![Обозначение СО], "")
End Function

Private Sub FindMatches(ByVal number As String, ByVal title As String, _
                        ByRef exact As String, ByRef cards As String, ByRef total As Long)
    Dim db As DAO.Database
    Dim q As DAO.QueryDef, rs As DAO.Recordset
    exact = ""
    cards = ""
    total = 0
    Set db = CurrentDb
    Set q = db.CreateQueryDef("", _
        "PARAMETERS pNo Text(50), pTitle Text(100); " & _
        "SELECT [ID], [Номер ГСО], [Наименование СО], [Обозначение СО], " & _
        "IIf(Trim([Наименование СО]) = [pTitle], True, False) AS SameTitle " & _
        "FROM [4_Номера и наименования СО] WHERE Trim([Номер ГСО]) = [pNo] ORDER BY [ID];")
    q.Parameters("pNo").Value = number
    q.Parameters("pTitle").Value = title
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    Do Until rs.EOF
        total = total + 1
        If total <= 3 Then
            If Len(cards) > 0 Then cards = cards & vbCrLf & vbCrLf
            cards = cards & CardText(rs)
        End If
        If Len(exact) = 0 And Nz(rs!SameTitle, False) Then exact = CardText(rs)
        rs.MoveNext
    Loop
    rs.Close
    q.Close
End Sub

Private Sub ShowDuplicate(ByVal card As String)
    MsgBox "Карточка с таким номером и наименованием уже есть." & vbCrLf & _
           "Новая запись не создана." & vbCrLf & vbCrLf & card, vbInformation, "Существующая карточка ГСО"
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    On Error GoTo Failed
    Dim number As String, title As String, mark As String
    Dim missing As String, exact As String, cards As String, total As Long
    If Not Me.NewRecord Then Exit Sub
    Cancel = True
    Me.TimerInterval = 0
    number = Trim$(Nz(Me!txtGsoNo.Value, ""))
    title = Trim$(Nz(Me!txtGsoName.Value, ""))
    mark = Trim$(Nz(Me!txtGsoMark.Value, ""))
    If Len(number) = 0 Then missing = missing & vbCrLf & "- Номер ГСО"
    If Len(title) = 0 Then missing = missing & vbCrLf & "- Наименование СО"
    If Len(mark) = 0 Then missing = missing & vbCrLf & "- Обозначение СО"
    If Len(missing) > 0 Then
        MsgBox "Заполните обязательные поля:" & missing & vbCrLf & vbCrLf & _
               "Чтобы отказаться от ввода, нажмите Esc.", vbExclamation, "Новый ГСО"
        Exit Sub
    End If
    If Len(number) > 50 Or Len(title) > 100 Or Len(mark) > 50 Then
        MsgBox "Максимальная длина: номер и обозначение 50 знаков, наименование 100.", _
               vbExclamation, "Новый ГСО"
        Exit Sub
    End If
    FindMatches number, title, exact, cards, total
    If Len(exact) > 0 Then
        ShowDuplicate exact
        Exit Sub
    End If
    If total > 0 Then
        If total > 3 Then cards = cards & vbCrLf & "Других совпадений: " & (total - 3)
        If MsgBox("Такой номер уже используется. Сохранить новую карточку с этим же номером?" & _
                  vbCrLf & vbCrLf & cards, vbQuestion + vbYesNo + vbDefaultButton2, "Совпадение номера ГСО") _
                  <> vbYes Then Exit Sub
    End If
    If Me!txtGsoNo.Value <> number Then Me!txtGsoNo.Value = number
    If Me!txtGsoName.Value <> title Then Me!txtGsoName.Value = title
    If Me!txtGsoMark.Value <> mark Then Me!txtGsoMark.Value = mark
    Cancel = False
    Exit Sub
Failed:
    Cancel = True
    MsgBox "Не удалось проверить карточку. Запись не сохранена." & vbCrLf & _
           "Повторите попытку или сообщите администратору (код " & Err.Number & ").", _
           vbExclamation, "Новый ГСО"
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    On Error GoTo Done
    Dim exact As String, cards As String, total As Long
    If DataErr <> 3022 Then Exit Sub
    If Not Me.NewRecord Then Exit Sub
    FindMatches Trim$(Nz(Me!txtGsoNo.Value, "")), Trim$(Nz(Me!txtGsoName.Value, "")), exact, cards, total
    If Len(exact) > 0 Then
        Response = acDataErrContinue
        ShowDuplicate exact
    End If
Done:
End Sub
