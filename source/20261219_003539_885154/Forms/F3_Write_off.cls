Option Compare Database
Option Explicit

' Base_GSO 1.2. Только целые упаковки, один оператор.
Private mPartyId As Long
Private mGsoId As Long
Private mShown As Long
Private mBusy As Boolean
Private mSealed As Boolean
Private mDocument As String
Private mEmployee As String


Private Function WholePositive(ByVal inputValue As Variant) As Long
    Dim s As String, i As Long, code As Long
    s = Trim$(CStr(Nz(inputValue, "")))
    If Len(s) = 0 Or Len(s) > 10 Then Exit Function
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code < 48 Or code > 57 Then Exit Function
    Next i
    If CDbl(s) > 2147483647# Then Exit Function
    WholePositive = CLng(s)
End Function


Private Function ReadId(ByVal args As String, ByVal key As String) As Long
    Dim item As Variant, pair As Variant, found As Boolean
    For Each item In Split(args, ";")
        pair = Split(CStr(item), "=")
        If UBound(pair) = 1 Then
            If LCase$(Trim$(pair(0))) = key Then
                If found Then Err.Raise vbObjectError + 521, , "Повтор параметра " & key
                ReadId = WholePositive(pair(1))
                found = True
            End If
        End If
    Next item
    If ReadId < 1 Then Err.Raise vbObjectError + 522, , "Не задан корректный параметр " & key
End Function


Private Sub CheckLocalTables(ByVal db As DAO.Database)
    Dim tableName As Variant
    If Not db.Transactions Then Err.Raise vbObjectError + 523, , "Транзакции недоступны."
    For Each tableName In Array("10_Движение_Шапка", "11_Движение_Строки", "5_Партии СО", _
                                "4_Номера и наименования СО", "8_Виды расхода")
        If Len(db.TableDefs(CStr(tableName)).Connect) > 0 Then
            Err.Raise vbObjectError + 524, , "Списание в связанные таблицы не поддерживается."
        End If
    Next tableName
End Sub


Private Sub CheckParty(ByVal db As DAO.Database, ByVal initial As Boolean)
    Dim rs As DAO.Recordset, sql As String
    sql = "SELECT p.[Номер_партии], p.[Дата_выпуска], g.[Номер ГСО] AS GsoNumber " & _
          "FROM [5_Партии СО] AS p INNER JOIN [4_Номера и наименования СО] AS g " & _
          "ON p.[id_gso]=g.[ID] WHERE p.[ID]=" & mPartyId & " AND g.[ID]=" & mGsoId
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    If rs.EOF Then Err.Raise vbObjectError + 525, , "Не найдена партия выбранного ГСО. Обновите список."
    If initial Then
        Me!txtParty = rs.Fields("Номер_партии").Value
        Me!txtDateRelease = rs.Fields("Дата_выпуска").Value
        Me!txtGso = rs.Fields("GsoNumber").Value
    Else
        If Nz(Me!txtPartyId, 0) <> mPartyId Or Nz(Me!txtGsoId, 0) <> mGsoId _
           Or Nz(Me!txtParty, "") <> Nz(rs.Fields("Номер_партии").Value, "") _
           Or Nz(Me!txtGso, "") <> Nz(rs.Fields("GsoNumber").Value, "") _
           Or Nz(Me!txtDateRelease, 0) <> Nz(rs.Fields("Дата_выпуска").Value, 0) Then
            Err.Raise vbObjectError + 526, , "Реквизиты изменились. Откройте списание заново."
        End If
    End If
    rs.Close
End Sub


Private Function ReadBalance(ByVal db As DAO.Database) As Long
    Dim rs As DAO.Recordset, sql As String, n As Variant
    sql = "SELECT [Остаток] FROM [F2_Gso_Quantity] WHERE [id_партии]=" & mPartyId & _
          " AND [id_gso]=" & mGsoId
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    If Not rs.EOF Then
        n = rs.Fields("Остаток").Value
        If IsNull(n) Then Err.Raise vbObjectError + 527, , "Остаток не определён."
        If n < 0 Or n <> Fix(n) Or n > 2147483647# Then
            Err.Raise vbObjectError + 528, , "Некорректный остаток партии. Проверьте движения."
        End If
        ReadBalance = CLng(n)
        rs.MoveNext
        If Not rs.EOF Then Err.Raise vbObjectError + 529, , "Найдено несколько остатков одной партии."
    End If
    rs.Close
End Function


Private Function ReasonName(ByVal db As DAO.Database, ByVal reasonId As Long) As String
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset("SELECT [Вид расхода] FROM [8_Виды расхода] WHERE [ID]=" & reasonId, dbOpenSnapshot)
    If Not rs.EOF Then ReasonName = Trim$(Nz(rs.Fields("Вид расхода").Value, ""))
    rs.Close
    If Len(ReasonName) = 0 Then Err.Raise vbObjectError + 530, , "Выберите вид расхода из справочника."
End Function


Private Sub Form_Open(Cancel As Integer)
    On Error GoTo Failed
    Dim db As DAO.Database, args As String
    mBusy = False
    mSealed = False
    mDocument = ""
    mEmployee = ""
    args = Nz(Me.OpenArgs, "")
    mPartyId = ReadId(args, "pid")
    mGsoId = ReadId(args, "gid")
    Set db = CurrentDb
    CheckLocalTables db
    CheckParty db, True
    Me!txtPartyId = mPartyId
    Me!txtGsoId = mGsoId
    ' Не доверяем rest из OpenArgs. Остаток читаем по двум ключам.
    mShown = ReadBalance(db)
    If mShown < 1 Then Err.Raise vbObjectError + 531, , "Нет доступных упаковок. Обновите список."
    Me!txtRest = mShown
    Me!txtDate = Date
    Me!Label10.Caption = "Вид расхода *"
    Me!Label12.Caption = "Упаковок, шт. *"
    Me!txtQty.ControlTipText = "Укажите целое число упаковок, без дробей."
    Me.Controls("Комментарий_Надпись").Width = Me!txtComment.Width
    Me.Controls("Комментарий_Надпись").Caption = "Комментарий (2 клика: № и ФИО)"
    Me!txtComment.ControlTipText = "Необязательно. Двойной щелчок: номер документа и ФИО."
    Me!txtComment.OnDblClick = "[Event Procedure]"
    Exit Sub
Failed:
    Cancel = True
    MsgBox "Списание не открыто. " & Err.Description, vbExclamation, "Списание ГСО"
End Sub


Private Function OptionalText(ByVal hint As String, ByVal prior As String) As String
    Dim answer As String
    answer = Trim$(InputBox(hint & vbCrLf & "Пусто: пропустить. Для очистки введите один знак минус.", _
                            "Необязательные сведения", prior))
    If Len(answer) = 0 Then
        OptionalText = prior
    ElseIf answer <> "-" Then
        OptionalText = answer
    End If
End Function


Private Sub txtComment_DblClick(Cancel As Integer)
    On Error GoTo Failed
    Dim doc As String, employee As String
    Cancel = True
    If mBusy Or mSealed Then Exit Sub
    doc = OptionalText("Номер документа (до 100 знаков):", mDocument)
    If Len(doc) > 100 Then
        MsgBox "Не более 100 знаков в номере. Прежние сведения сохранены.", vbExclamation
        Exit Sub
    End If
    employee = OptionalText("ФИО сотрудника (до 100 знаков, добавится к комментарию):", mEmployee)
    If Len(employee) > 100 Then
        MsgBox "Не более 100 знаков в ФИО. Прежние сведения сохранены.", vbExclamation
        Exit Sub
    End If
    mDocument = doc
    mEmployee = employee
    Exit Sub
Failed:
    MsgBox "Не удалось ввести сведения: " & Err.Description, vbExclamation
End Sub


Private Sub cmdCancel_Click()
    If Not mBusy Then DoCmd.Close acForm, Me.Name, acSaveNo
End Sub


Private Function NoteValue() As Variant
    Dim s As String
    s = Trim$(Nz(Me!txtComment, ""))
    If Len(Trim$(Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), vbTab, ""))) = 0 Then s = ""
    If Len(mEmployee) > 0 Then
        If Len(s) > 0 Then s = s & vbCrLf
        s = s & "Сотрудник: " & mEmployee
    End If
    If Len(s) > 255 Then
        Err.Raise vbObjectError + 532, , "Сократите комментарий: вместе с ФИО допускается 255 знаков."
    End If
    If Len(s) = 0 Then
        NoteValue = Null
    Else
        NoteValue = s
    End If
End Function


Private Function AskWriteOff(ByVal qty As Long, ByVal opDate As Date, ByVal reason As String) As Boolean
    Dim s As String
    s = "ГСО: " & Me!txtGso & vbCrLf & "Партия: " & Me!txtParty & vbCrLf & _
        "Дата: " & Format$(opDate, "dd.mm.yyyy") & vbCrLf & "Вид расхода: " & reason & vbCrLf
    If Len(mDocument) > 0 Then s = s & "Документ: " & mDocument & vbCrLf
    If Len(mEmployee) > 0 Then s = s & "Сотрудник: " & mEmployee & vbCrLf
    s = s & vbCrLf & "В наличии: " & mShown & " шт." & vbCrLf & _
        "Списать: " & qty & " шт." & vbCrLf & "Останется: " & (mShown - qty) & " шт."
    If qty = mShown Then s = s & vbCrLf & "Будет списан весь остаток партии."
    AskWriteOff = (MsgBox(s & vbCrLf & vbCrLf & "Подтвердить списание?", _
                    vbYesNo + vbQuestion + vbDefaultButton2, "Списание целых упаковок") = vbYes)
End Function


Private Sub cmdOK_Click()
    On Error GoTo Failed
    Dim db As DAO.Database, ws As DAO.Workspace
    Dim rsHead As DAO.Recordset, rsLine As DAO.Recordset
    Dim qty As Long, available As Long, remaining As Long, moveId As Long
    Dim reasonId As Long, reason As String, opDate As Date, note As Variant
    Dim inTrans As Boolean, committing As Boolean, committed As Boolean
    Dim fault As String, rollbackFault As String, message As String

    If mBusy Or mSealed Then Exit Sub
    mBusy = True
    qty = WholePositive(Me!txtQty.Value)
    If qty = 0 Then
        MsgBox "Укажите целое количество упаковок от 1 до 2147483647, только цифры.", vbExclamation, "Количество"
        Me!txtQty.SetFocus
        GoTo CleanExit
    End If
    reasonId = WholePositive(Me!cboVidRash.Value)
    If reasonId = 0 Then
        MsgBox "Выберите вид расхода.", vbExclamation, "Списание"
        Me!cboVidRash.SetFocus
        GoTo CleanExit
    End If
    If Len(Trim$(CStr(Nz(Me!txtDate.Value, "")))) = 0 Then Me!txtDate = Date
    If Not IsDate(Me!txtDate.Value) Then
        MsgBox "Укажите корректную дату списания.", vbExclamation, "Списание"
        Me!txtDate.SetFocus
        GoTo CleanExit
    End If
    opDate = DateValue(CDate(Me!txtDate.Value))
    note = NoteValue()
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    CheckLocalTables db
    CheckParty db, False
    reason = ReasonName(db, reasonId)
    available = ReadBalance(db)
    If available <> mShown Then GoTo Changed
    If qty > available Then
        MsgBox "В наличии " & available & " шт. Нельзя списать " & qty & " шт.", vbExclamation, "Списание"
        Me!txtQty.SetFocus
        GoTo CleanExit
    End If
    If Not AskWriteOff(qty, opDate, reason) Then GoTo CleanExit

    ' Внутри транзакции не запрашиваем ввод и не показываем окон.
    ws.BeginTrans
    inTrans = True
    CheckParty db, False
    If ReasonName(db, reasonId) <> reason Then
        Err.Raise vbObjectError + 533, , "Вид расхода изменился. Откройте форму заново."
    End If
    available = ReadBalance(db)
    If available <> mShown Or qty > available Then
        ws.Rollback
        inTrans = False
        GoTo Changed
    End If

    Set rsHead = db.OpenRecordset("10_Движение_Шапка", dbOpenDynaset)
    rsHead.AddNew
    rsHead.Fields("Дата").Value = opDate
    rsHead.Fields("Вид_операции").Value = "Расход"
    rsHead.Fields("id_вида_расхода").Value = reasonId
    rsHead.Fields("id_поставщика").Value = Null
    If Len(mDocument) > 0 Then
        rsHead.Fields("Документ").Value = mDocument
    Else
        rsHead.Fields("Документ").Value = Null
    End If
    rsHead.Fields("Комментарий").Value = note
    rsHead.Fields("Дата_внесения_записи").Value = Now()
    rsHead.Update
    rsHead.Bookmark = rsHead.LastModified
    moveId = rsHead.Fields("ID").Value
    If moveId <= 0 Then Err.Raise vbObjectError + 534, , "Не получен ID расхода."

    Set rsLine = db.OpenRecordset("11_Движение_Строки", dbOpenDynaset)
    rsLine.AddNew
    rsLine.Fields("id_движения").Value = moveId
    rsLine.Fields("id_партии").Value = mPartyId
    rsLine.Fields("id_gso").Value = mGsoId
    rsLine.Fields("Количество").Value = qty
    rsLine.Fields("Комментарии").Value = note
    rsLine.Update

    remaining = ReadBalance(db)
    If remaining <> available - qty Then
        Err.Raise vbObjectError + 535, , "Контрольный остаток не совпал с расчётным."
    End If
    committing = True
    ws.CommitTrans dbForceOSFlush
    committed = True
    inTrans = False
    mSealed = True
    message = "Расход ID " & moveId & " сохранён." & vbCrLf & _
              "ГСО: " & Me!txtGso & ", партия: " & Me!txtParty & vbCrLf & _
              "Списано: " & qty & " шт. Остаток: " & remaining & " шт."
    GoTo CleanExit

Changed:
    message = "Остаток изменился: было " & mShown & ", сейчас " & available & " шт." & vbCrLf & _
              "Списание не выполнено. Проверьте количество и подтвердите заново."
    mShown = available
    Me!txtRest = available
    MsgBox message, vbExclamation, "Остаток изменился"
    GoTo CleanExit

Failed:
    fault = CStr(Err.number) & ": " & Err.Description
    On Error Resume Next
    If inTrans And Not committed Then
        Err.Clear
        ws.Rollback
        If Err.number <> 0 Then rollbackFault = Err.Description
    End If
    If committed Then
        mSealed = True
        message = "Расход ID " & moveId & " уже сохранён. Не повторяйте операцию."
    ElseIf committing Or Len(rollbackFault) > 0 Then
        mSealed = True
        MsgBox "Не удалось подтвердить итог операции. Не повторяйте списание." & vbCrLf & _
               "Проверьте движения и остаток. ID: " & moveId & vbCrLf & fault & vbCrLf & rollbackFault, _
               vbCritical, "Нужна проверка"
    Else
        If inTrans Then fault = "Транзакция отменена." & vbCrLf & fault
        MsgBox "Списание не выполнено." & vbCrLf & fault, vbExclamation, "Списание ГСО"
    End If

CleanExit:
    On Error Resume Next
    If Not rsLine Is Nothing Then rsLine.Close
    If Not rsHead Is Nothing Then rsHead.Close
    Set rsLine = Nothing
    Set rsHead = Nothing
    Set db = Nothing
    Set ws = Nothing
    If committed Then MsgBox message, vbInformation, "Списание ГСО"
    mBusy = False
    If mSealed Then
        Err.Clear
        DoCmd.Close acForm, Me.Name, acSaveNo
        If Err.number <> 0 Then MsgBox "Закройте окно списания. Повторная запись заблокирована.", vbExclamation
    End If
End Sub
