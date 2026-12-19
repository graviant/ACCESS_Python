Option Compare Database
Option Explicit

Private Const CHAR_SQL As String = "SELECT [ID], [Аттестованная характеристика] FROM [2_Аттестованные характеристики СО]"
Private mPending As Collection
Private mUpdatingNumbers As Boolean
Private mSuggestionWarned As Boolean
Private mSaving As Boolean
Private mSaved As Boolean
Private mReadyNumber As String

Private Sub Form_Load()
    Set mPending = New Collection
    SetNumberReady False
    Me!txtGsoNo.RowSource = NumberList()
    RefreshPending
End Sub

Private Sub SetNumberReady(ByVal ready As Boolean)
    Me!txtGsoName.Locked = Not ready
    Me!txtGsoMark.Locked = Not ready
    Me!cmbChar.Enabled = ready
    Me!lstChars.Enabled = ready
    Me!cmdAddChar.Enabled = ready
    Me!cmdRemoveChar.Enabled = ready
    Me!cmdSaveCard.Enabled = ready
End Sub

Private Function NumberReady() As Boolean
    NumberReady = Len(mReadyNumber) > 0 And _
        StrComp(Trim$(Nz(Me!txtGsoNo.Value, "")), mReadyNumber, vbBinaryCompare) = 0
End Function

Private Sub RefreshPending()
    Dim item As Variant, ids As String
    For Each item In mPending
        If Len(ids) > 0 Then ids = ids & ","
        ids = ids & CStr(CLng(item))
    Next item
    If Len(ids) = 0 Then
        Me!lstChars.RowSource = CHAR_SQL & " WHERE 1=0;"
    Else
        Me!lstChars.RowSource = CHAR_SQL & " WHERE [ID] IN (" & ids & ") ORDER BY [Аттестованная характеристика];"
    End If
    Me!lstChars.Requery
End Sub

Private Sub cmdAddChar_Click()
    On Error GoTo Failed
    Dim ID As Long, item As Variant
    If Not NumberReady() Then Exit Sub
    ID = Nz(Me!cmbChar.Value, 0)
    If ID <= 0 Then
        MsgBox "Выберите характеристику из списка.", vbInformation, "Новый ГСО"
        Exit Sub
    End If
    For Each item In mPending
        If CLng(item) = ID Then
            MsgBox "Эта характеристика уже есть в черновике.", vbInformation, "Новый ГСО"
            Exit Sub
        End If
    Next item
    mPending.Add ID, "K" & CStr(ID)
    Me!cmbChar.Value = Null
    RefreshPending
    Exit Sub
Failed:
    MsgBox "Не удалось обновить список черновика. Код: " & Err.number, vbExclamation, "Новый ГСО"
End Sub

Private Sub cmdRemoveChar_Click()
    On Error GoTo Failed
    Dim ID As Long
    If Not NumberReady() Then Exit Sub
    ID = Nz(Me!lstChars.Value, 0)
    If ID <= 0 Then Exit Sub
    mPending.Remove "K" & CStr(ID)
    RefreshPending
    Exit Sub
Failed:
    MsgBox "Не удалось обновить список черновика. Код: " & Err.number, vbExclamation, "Новый ГСО"
End Sub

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
    Me!txtGsoNo.RowSource = NumberList(Nz(Me!txtGsoNo.Value, ""))
End Sub

Private Sub txtGsoNo_Change()
    If Not mUpdatingNumbers Then Me.TimerInterval = 180
End Sub

Private Sub Form_Timer()
    On Error GoTo Failed
    Dim cbo As Access.ComboBox
    Dim entered As String, sql As String, pos As Long, selected As Long
    Me.TimerInterval = 0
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
        MsgBox "Не удалось обновить подсказки номера. Введите номер вручную.", vbExclamation, "Номер ГСО"
    End If
End Sub

Private Function MatchesQuery(ByVal db As DAO.Database, ByVal number As String, _
                              Optional ByVal title As String = "") As DAO.QueryDef
    Dim q As DAO.QueryDef
    Set q = db.CreateQueryDef("", _
        "PARAMETERS pNo Text(50), pTitle Text(100); " & _
        "SELECT [ID], [Номер ГСО], [Наименование СО], [Обозначение СО], " & _
        "IIf(Trim([Наименование СО]) = [pTitle], True, False) AS SameTitle " & _
        "FROM [4_Номера и наименования СО] WHERE Trim([Номер ГСО]) = [pNo] ORDER BY [ID];")
    q.Parameters("pNo").Value = number
    q.Parameters("pTitle").Value = title
    Set MatchesQuery = q
End Function

Private Function CardText(ByVal rs As DAO.Recordset) As String
    CardText = "ID " & rs!ID & ", номер ГСО: " & Nz(rs![Номер ГСО], "") & vbCrLf & _
        "Наименование: " & Nz(rs![Наименование СО], "") & vbCrLf & _
        "Обозначение: " & Nz(rs![Обозначение СО], "")
End Function

Private Function CardCharacteristics(ByVal db As DAO.Database, ByVal cardId As Long) As Collection
    Dim q As DAO.QueryDef, rs As DAO.Recordset
    Dim chosen As Collection, ID As Long
    Set chosen = New Collection
    Set q = db.CreateQueryDef("", _
        "PARAMETERS pCard Long; " & _
        "SELECT DISTINCT [id_certified_characteristic] FROM [7_GSO_Certified_character] " & _
        "WHERE [id_gso] = [pCard] AND [id_certified_characteristic] Is Not Null " & _
        "ORDER BY [id_certified_characteristic];")
    q.Parameters("pCard").Value = cardId
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    Do Until rs.EOF
        ID = CLng(rs.Fields(0).Value)
        If ID > 0 Then chosen.Add ID, "K" & CStr(ID)
        rs.MoveNext
    Loop
    rs.Close
    q.Close
    Set CardCharacteristics = chosen
End Function

Private Sub txtGsoNo_AfterUpdate()
    On Error GoTo Failed
    Dim db As DAO.Database, q As DAO.QueryDef, rs As DAO.Recordset
    Dim number As String, many As Boolean, answer As VbMsgBoxResult, code As Long
    Me.TimerInterval = 0
    number = Trim$(Nz(Me!txtGsoNo.Value, ""))
    If NumberReady() Then Exit Sub
    mReadyNumber = ""
    SetNumberReady False
    Me!txtGsoName.Value = Null
    Me!txtGsoMark.Value = Null
    Me!cmbChar.Value = Null
    Set mPending = New Collection
    RefreshPending
    If Len(number) = 0 Then Exit Sub
    If Len(number) > 50 Then
        MsgBox "Номер ГСО должен содержать не более 50 знаков.", vbExclamation, "Новый ГСО"
        Exit Sub
    End If
    Set db = CurrentDb
    Set q = MatchesQuery(db, number)
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    If Not rs.EOF Then
        rs.MoveLast
        many = (rs.RecordCount > 1)
        rs.MoveFirst
        Do Until rs.EOF
            answer = vbYes
            If many Then
                answer = MsgBox("Найдено несколько карточек. Подставить её реквизиты и характеристики?" & vbCrLf & vbCrLf & _
                    CardText(rs) & vbCrLf & vbCrLf & "Нет: показать следующую. Отмена: начать с пустого черновика.", _
                    vbQuestion + vbYesNoCancel + vbDefaultButton2, "Выбор существующей карточки")
            End If
            If answer = vbCancel Then Exit Do
            If answer = vbYes Then
                Set mPending = CardCharacteristics(db, CLng(rs!ID))
                Me!txtGsoName.Value = Nz(rs![Наименование СО], "")
                Me!txtGsoMark.Value = Nz(rs![Обозначение СО], "")
                Exit Do
            End If
            rs.MoveNext
        Loop
    End If
    rs.Close
    q.Close
    RefreshPending
    SetNumberReady True
    mReadyNumber = number
    Exit Sub
Failed:
    code = Err.number
    mReadyNumber = ""
    On Error Resume Next
    SetNumberReady False
    MsgBox "Не удалось подставить реквизиты и характеристики. Очистите поле номера и введите номер снова. Код: " & code, _
           vbExclamation, "Новый ГСО"
End Sub

Private Sub FindMatches(ByVal db As DAO.Database, ByVal number As String, ByVal title As String, _
                        ByRef exact As String, ByRef cards As String, ByRef total As Long)
    Dim q As DAO.QueryDef, rs As DAO.Recordset
    exact = ""
    cards = ""
    total = 0
    Set q = MatchesQuery(db, number, title)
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

Private Sub cmdSaveCard_Click()
    On Error GoTo Failed
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset
    Dim link As DAO.QueryDef, item As Variant, newId As Long
    Dim number As String, title As String, mark As String
    Dim missing As String, exact As String, cards As String, total As Long, known As Long
    Dim trans As Boolean, code As Long, rolled As Boolean
    If mSaving Or mSaved Then Exit Sub
    If Not NumberReady() Then
        MsgBox "Сначала выберите или введите номер ГСО.", vbExclamation, "Новый ГСО"
        Exit Sub
    End If
    mSaving = True
    Me.TimerInterval = 0
    number = Trim$(Nz(Me!txtGsoNo.Value, ""))
    title = Trim$(Nz(Me!txtGsoName.Value, ""))
    mark = Trim$(Nz(Me!txtGsoMark.Value, ""))
    If Len(number) = 0 Then missing = missing & vbCrLf & "- Номер ГСО"
    If Len(title) = 0 Then missing = missing & vbCrLf & "- Наименование СО"
    If Len(mark) = 0 Then missing = missing & vbCrLf & "- Обозначение СО"
    If Len(missing) > 0 Then
        MsgBox "Заполните обязательные поля:" & missing, vbExclamation, "Новый ГСО"
        GoTo KeepDraft
    End If
    If Len(number) > 50 Or Len(title) > 100 Or Len(mark) > 50 Then
        MsgBox "Максимум: номер и обозначение 50 знаков, наименование 100.", vbExclamation, "Новый ГСО"
        GoTo KeepDraft
    End If
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    FindMatches db, number, title, exact, cards, total
    If Len(exact) > 0 Then
        ShowDuplicate exact
        GoTo KeepDraft
    End If
    known = total
    If total > 0 Then
        If total > 3 Then cards = cards & vbCrLf & "Других совпадений: " & (total - 3)
        If MsgBox("Сохранить новую карточку с существующим номером?" & vbCrLf & vbCrLf & cards, _
            vbQuestion + vbYesNo + vbDefaultButton2, "Совпадение номера ГСО") <> vbYes Then GoTo KeepDraft
    End If
    If mPending.Count = 0 Then
        If MsgBox("Сохранить карточку без характеристик?", _
            vbQuestion + vbYesNo + vbDefaultButton2, "Новый ГСО") <> vbYes Then GoTo KeepDraft
    End If
    ws.BeginTrans
    trans = True
    FindMatches db, number, title, exact, cards, total
    If Len(exact) > 0 Or total <> known Then
        ws.Rollback
        trans = False
        If Len(exact) > 0 Then
            ShowDuplicate exact
        Else
            MsgBox "Пока вы вводили данные, список совпадений изменился. Нажмите «Сохранить ГСО» ещё раз.", _
                vbExclamation, "Новый ГСО"
        End If
        GoTo KeepDraft
    End If
    Set rs = db.OpenRecordset("4_Номера и наименования СО", dbOpenDynaset)
    rs.AddNew
    rs![Номер ГСО] = number
    rs![Наименование СО] = title
    rs![Обозначение СО] = mark
    rs.Update
    rs.Bookmark = rs.LastModified
    newId = rs!ID
    rs.Close
    Set rs = Nothing
    Set link = db.CreateQueryDef("", _
        "PARAMETERS pGso Long, pChar Long; " & _
        "INSERT INTO [7_GSO_Certified_character] ([id_gso], [id_certified_characteristic]) " & _
        "SELECT [pGso], [ID] FROM [2_Аттестованные характеристики СО] WHERE [ID] = [pChar];")
    link.Parameters("pGso").Value = newId
    For Each item In mPending
        link.Parameters("pChar").Value = CLng(item)
        link.Execute dbFailOnError
        If link.RecordsAffected <> 1 Then Err.Raise vbObjectError + 601, , "Характеристика не записана."
    Next item
    link.Close
    Set link = Nothing
    ws.CommitTrans dbForceOSFlush
    trans = False
    mSaved = True
    MsgBox "ГСО сохранён. Характеристик: " & mPending.Count, vbInformation, "Новый ГСО"
    DoCmd.Close acForm, Me.Name, acSaveNo
KeepDraft:
    mSaving = False
    Exit Sub
Failed:
    code = Err.number
    rolled = Not trans
    On Error Resume Next
    If trans Then
        Err.Clear
        ws.Rollback
        rolled = (Err.number = 0)
    End If
    If Not rs Is Nothing Then rs.Close
    If Not link Is Nothing Then link.Close
    mSaving = False
    If mSaved Then
        MsgBox "ГСО уже сохранён. Закройте форму, чтобы вернуться в меню.", vbInformation, "Новый ГСО"
    ElseIf Not rolled Then
        mSaving = True
        MsgBox "Откат не подтверждён. Не повторяйте сохранение; сообщите администратору. Код: " & code, _
            vbCritical, "Новый ГСО"
    Else
        If code = 3022 Then
            FindMatches db, number, title, exact, cards, total
            If Len(exact) > 0 Then
                ShowDuplicate exact
                Exit Sub
            End If
        End If
        MsgBox "ГСО не сохранён. Изменения не записаны, черновик остался в форме. Код: " & code, _
            vbExclamation, "Новый ГСО"
    End If
End Sub

Private Sub cmdCancelCard_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub
