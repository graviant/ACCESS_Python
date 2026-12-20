Private Sub InitReceipt17()
    Dim ctl As Access.Control
    Me.Caption = "Новый приход ГСО"
    Me.NavigationButtons = False
    Me.RecordSelectors = False
    Me.ScrollBars = 2
    Me!cboFind17.Visible = True
    Me!cboFind17.SetFocus
    For Each ctl In Me.Controls
        If Right$(ctl.Name, 2) = "17" Then
            ctl.Visible = True
        Else
            ctl.Visible = False
        End If
    Next ctl
    Me.Controls("F1_MovementLines_Edit подчиненная форма").LinkMasterFields = ""
    Me.Controls("F1_MovementLines_Edit подчиненная форма").LinkChildFields = ""
    Me.Controls("F1_2_AH_AZ").LinkMasterFields = ""
    Me.Controls("F1_2_AH_AZ").LinkChildFields = ""
    Me.Controls("F1_MovementLines_Edit подчиненная форма").SourceObject = ""
    Me.Controls("F1_2_AH_AZ").SourceObject = ""
    Me.FilterOn = False
    Me.OrderByOn = False
    Me.Filter = ""
    Me.OrderBy = ""
    Me!Дата.ControlSource = ""
    Me!Документ.ControlSource = ""
    Me!Комментарий.ControlSource = ""
    Me!id_поставщика.ControlSource = ""
    Me!Вид_операции.ControlSource = ""
    Me.RecordSource = ""
    Me.AllowEdits = True
    Me.AllowAdditions = True
    Me.AllowDeletions = False
    Me!cboFind17.RowSource = FindCardRows()
    Me!txtDate17 = Date
    Set mValues17 = CreateObject("Scripting.Dictionary")
    Set mNames17 = CreateObject("Scripting.Dictionary")
    RefreshValues17
End Sub

Private Sub cboFind17_AfterUpdate()
    On Error GoTo Failed
    Dim selected As Long, rs As DAO.Recordset, db As DAO.Database, key As String
    Me.TimerInterval = 0
    selected = Nz(Me!cboFind17, 0)
    If selected = mGso17 Then Exit Sub
    If mValues17.Count > 0 Then
        If MsgBox("Сменить карточку и очистить черновик характеристик?", _
                  vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then
            Me!cboFind17.RowSource = FindCardRows()
            Me!cboFind17 = mGso17
            Exit Sub
        End If
    End If
    mGso17 = 0
    mValues17.RemoveAll
    mNames17.RemoveAll
    Me!txtValue17 = Null
    Me!txtLot17 = Null
    Me!txtProduced17 = Null
    Me!txtShelf17 = Null
    Set db = CurrentDb
    If selected > 0 Then
        Set rs = db.OpenRecordset("SELECT DISTINCT c.[ID], c.[Аттестованная характеристика], u.[Единица измерения] " & _
            "FROM ([7_GSO_Certified_character] AS m INNER JOIN [2_Аттестованные характеристики СО] AS c " & _
            "ON m.[id_certified_characteristic]=c.[ID]) LEFT JOIN [3_Единицы измерения] AS u " & _
            "ON c.[Id_ЕдИзм]=u.[ID] WHERE m.[id_gso]=" & selected & " ORDER BY c.[Аттестованная характеристика],c.[ID];", dbOpenSnapshot)
        Do Until rs.EOF
            key = CStr(rs.Fields(0).Value)
            mNames17.Add key, Nz(rs.Fields(1).Value, key) & "  " & Nz(rs.Fields(2).Value, "")
            rs.MoveNext
        Loop
        rs.Close
    End If
    mGso17 = selected
    If selected > 0 Then
        Me!lblFind17.Caption = "Выбрано: " & Nz(Me!cboFind17.Column(1), "") & " | " & _
            Nz(Me!cboFind17.Column(2), "") & " | " & Nz(Me!cboFind17.Column(3), "")
    Else
        Me!lblFind17.Caption = "ГСО: поиск по номеру, обозначению или наименованию"
    End If
    RefreshValues17
    Exit Sub
Failed:
    mGso17 = 0
    Me!cboFind17 = Null
    MsgBox "Не удалось загрузить характеристики: " & Err.Description, vbExclamation
End Sub

Private Function ListCell17(ByVal value As String) As String
    value = Replace(Replace(value, vbCr, " "), vbLf, " ")
    ListCell17 = """" & Replace(value, """", """""") & """"
End Function

Private Sub RefreshValues17(Optional ByVal keep As String = "")
    Dim key As Variant, value As String
    Me!lstValues17.RowSource = ""
    For Each key In mNames17.Keys
        value = ""
        If mValues17.Exists(key) Then value = CStr(mValues17(key))
        Me!lstValues17.AddItem CStr(key) & ";" & ListCell17(mNames17(key)) & ";" & ListCell17(value)
    Next key
    If Len(keep) > 0 Then Me!lstValues17 = CLng(keep)
End Sub

Private Sub lstValues17_AfterUpdate()
    Dim key As String
    Me!txtValue17 = Null
    If IsNull(Me!lstValues17) Then Exit Sub
    key = CStr(Me!lstValues17.Value)
    If mValues17.Exists(key) Then Me!txtValue17 = mValues17(key)
End Sub

Private Sub txtValue17_BeforeUpdate(Cancel As Integer)
    Dim raw As String
    raw = Trim$(Nz(Me!txtValue17, ""))
    If Len(raw) > 0 Then
        If IsNull(Me!lstValues17) Or Not IsNumeric(raw) Then
            MsgBox "Выберите характеристику и введите числовое значение, либо очистите поле.", vbExclamation
            Cancel = True
        End If
    End If
End Sub

Private Function StoreValue17() As Boolean
    On Error GoTo BadValue
    Dim key As String, raw As String
    raw = Trim$(Nz(Me!txtValue17, ""))
    If IsNull(Me!lstValues17) Then
        If Len(raw) > 0 Then MsgBox "Выберите характеристику в списке.", vbExclamation
        StoreValue17 = (Len(raw) = 0)
        Exit Function
    End If
    key = CStr(Me!lstValues17.Value)
    If Len(raw) = 0 Then
        If mValues17.Exists(key) Then mValues17.Remove key
    Else
        If Not IsNumeric(raw) Then GoTo BadValue
        mValues17(key) = CDbl(raw)
    End If
    StoreValue17 = True
    Exit Function
BadValue:
    MsgBox "Введите числовое значение из паспорта в формате Windows или оставьте поле пустым.", vbExclamation
End Function

Private Sub txtValue17_AfterUpdate()
    Dim keep As String
    keep = Nz(Me!lstValues17.Value, "")
    If StoreValue17() Then RefreshValues17 keep
End Sub

Private Sub cmdCopy17_Click()
    On Error GoTo Failed
    Dim db As DAO.Database, rs As DAO.Recordset, oldId As Long, key As String
    Dim copied As Object
    If mGso17 <= 0 Then
        MsgBox "Сначала выберите ГСО из списка.", vbExclamation
        Exit Sub
    End If
    If mValues17.Count > 0 Then
        If MsgBox("Заменить текущий черновик значениями предыдущей партии?", _
                  vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    End If
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT TOP 1 p.[ID],p.[Номер_партии] FROM [5_Партии СО] AS p " & _
        "WHERE p.[id_gso]=" & mGso17 & " AND EXISTS (SELECT * FROM [6_Аттестованные значения] AS v " & _
        "WHERE v.[id_партии СО]=p.[ID] AND v.[Аттестованное значение] Is Not Null) " & _
        "ORDER BY p.[Дата_выпуска] DESC,p.[ID] DESC;", dbOpenSnapshot)
    If rs.EOF Then
        MsgBox "Для этого ГСО нет предыдущей партии с сохранёнными значениями.", vbInformation
        rs.Close
        Exit Sub
    End If
    oldId = rs!ID
    rs.Close
    Set copied = CreateObject("Scripting.Dictionary")
    Set rs = db.OpenRecordset("SELECT [id_аттест_хар],[Аттестованное значение] FROM [6_Аттестованные значения] " & _
        "WHERE [id_партии СО]=" & oldId & " AND [Аттестованное значение] Is Not Null;", dbOpenSnapshot)
    Do Until rs.EOF
        key = CStr(rs.Fields(0).Value)
        If mNames17.Exists(key) Then copied(key) = CDbl(rs.Fields(1).Value)
        rs.MoveNext
    Loop
    rs.Close
    If copied.Count = 0 Then
        MsgBox "В предыдущей партии нет значений для характеристик текущей карточки.", vbInformation
        Exit Sub
    End If
    Set mValues17 = copied
    Me!txtValue17 = Null
    RefreshValues17
    MsgBox "Скопировано в черновик: " & mValues17.Count & ". Сверьте каждое значение с новым паспортом.", vbInformation
    Exit Sub
Failed:
    MsgBox "Не удалось скопировать значения: " & Err.Description, vbExclamation
End Sub

Private Sub cmdClear17_Click()
    If mValues17.Count = 0 Then Exit Sub
    If MsgBox("Очистить все значения текущего черновика?", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    mValues17.RemoveAll
    Me!txtValue17 = Null
    RefreshValues17
End Sub

Private Function ExistingLot17(ByVal db As DAO.Database, ByVal gso As Long, _
                               ByVal lot As String, ByVal produced As Date) As Long
    Dim q As DAO.QueryDef, rs As DAO.Recordset
    Set q = db.CreateQueryDef("", "PARAMETERS pGso Long, pLot Text(100), pDate DateTime; " & _
        "SELECT [ID] FROM [5_Партии СО] WHERE [id_gso]=[pGso] AND Trim([Номер_партии])=[pLot] " & _
        "AND [Дата_выпуска]>=[pDate] AND [Дата_выпуска]<DateAdd('d',1,[pDate]) ORDER BY [ID];")
    q!pGso = gso
    q!pLot = lot
    q!pDate = produced
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    If Not rs.EOF Then
        ExistingLot17 = rs!ID
        rs.MoveNext
        If Not rs.EOF Then Err.Raise vbObjectError + 721, , "Найдено несколько одинаковых партий. Сохранение остановлено."
    End If
    rs.Close
    q.Close
End Function

Private Function Nullable17(ByVal value As Variant) As Variant
    Dim normalized As String
    normalized = Trim$(Nz(value, ""))
    Nullable17 = Null
    If Len(normalized) > 0 Then Nullable17 = normalized
End Function

Private Function Whole17(ByVal value As Variant, ByVal minimum As Long, ByRef result As Long) As Boolean
    Dim n As Double
    If Not IsNumeric(value) Then Exit Function
    n = CDbl(value)
    If n < minimum Or n > 2147483647# Then Exit Function
    If n <> Fix(n) Then Exit Function
    result = CLng(n)
    Whole17 = True
End Function

Private Sub cmdReceiptSave17_Click()
    On Error GoTo Failed
    Dim db As DAO.Database, ws As DAO.Workspace, rs As DAO.Recordset
    Dim head As Long, party As Long, seen As Long, gso As Long, key As Variant
    Dim qty As Long, shelf As Long, supplier As Long, lot As String
    Dim produced As Date, received As Date, doc As Variant, note As Variant, message As String
    Dim trans As Boolean, done As Boolean, fault As String
    If mSaving17 Then Exit Sub
    gso = Nz(Me!cboFind17.Value, 0)
    supplier = Nz(Me!cboSupplier17.Value, 0)
    lot = Trim$(Nz(Me!txtLot17, ""))
    doc = Nullable17(Me!txtDoc17)
    note = Nullable17(Me!txtNote17)
    If gso <= 0 Or gso <> mGso17 Or supplier <= 0 Or IsNull(doc) Or Not IsDate(Me!txtDate17) Or _
       Not IsDate(Me!txtProduced17) Or Len(lot) = 0 Or Not Whole17(Me!txtQty17, 1, qty) Then
        MsgBox "Выберите ГСО и поставщика. Укажите даты, документ, номер партии и целое количество упаковок больше нуля.", vbExclamation
        Exit Sub
    End If
    If Len(lot) > 100 Or Len(Nz(doc, "")) > 100 Or Len(Nz(note, "")) > 255 Then
        MsgBox "Номер партии и документ: до 100 знаков. Комментарий: до 255.", vbExclamation
        Exit Sub
    End If
    produced = DateValue(CDate(Me!txtProduced17))
    received = DateValue(CDate(Me!txtDate17))
    Set db = CurrentDb
    seen = ExistingLot17(db, gso, lot, produced)
    If seen > 0 Then
        message = "Партия «" & lot & "» от " & Format$(produced, "dd.mm.yyyy") & " уже есть (ID " & seen & ")." & _
                  vbCrLf & "Будет добавлен отдельный приход на " & qty & " упак. по этой же партии." & _
                  vbCrLf & "Срок годности и аттестованные значения партии не изменятся."
        If mValues17.Count > 0 Or Len(Trim$(Nz(Me!txtShelf17, ""))) > 0 Then
            message = message & vbCrLf & "Введённые в черновике срок и значения не будут использованы."
        End If
        message = message & vbCrLf & vbCrLf & "Сохранить повторный приход?"
    Else
        If Not StoreValue17() Then Exit Sub
        If Not Whole17(Me!txtShelf17, 0, shelf) Then
            MsgBox "Для новой партии укажите неотрицательный целый срок годности в месяцах.", vbExclamation
            Exit Sub
        End If
        message = "Подтвердите сверку значений с паспортом новой партии." & vbCrLf & _
                  "Заполнено: " & mValues17.Count & " из " & mNames17.Count & "." & vbCrLf & _
                  "Пустые значения не записываются. Сохранить приход?"
    End If
    If MsgBox(message, vbYesNo + vbDefaultButton2 + vbQuestion, "Подтверждение прихода") <> vbYes Then Exit Sub
    mSaving17 = True
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    trans = True
    party = ExistingLot17(db, gso, lot, produced)
    If party <> seen Then Err.Raise vbObjectError + 722, , "Партия изменилась. Проверьте данные перед повтором."
    If party = 0 Then
        Set rs = db.OpenRecordset("5_Партии СО", dbOpenDynaset)
        rs.AddNew
        rs!id_gso = gso
        rs![Номер_партии] = lot
        rs![Дата_выпуска] = produced
        rs![Срок годности, мес] = shelf
        rs.Update
        rs.Bookmark = rs.LastModified
        party = rs!ID
        rs.Close
        Set rs = db.OpenRecordset("6_Аттестованные значения", dbOpenDynaset)
        For Each key In mValues17.Keys
            rs.AddNew
            rs!id_gso = gso
            rs![id_партии СО] = party
            rs![id_аттест_хар] = CLng(key)
            rs![Аттестованное значение] = CDbl(mValues17(key))
            rs.Update
        Next key
        rs.Close
    End If
    head = mHead17
    If head = 0 Then
        Set rs = db.OpenRecordset("10_Движение_Шапка", dbOpenDynaset)
        rs.AddNew
        rs![Дата] = received
        rs![Вид_операции] = "Приход"
        rs!id_поставщика = supplier
        rs!id_вида_расхода = Null
        rs![Документ] = doc
        rs![Комментарий] = note
        rs![Дата_внесения_записи] = Date
        rs.Update
        rs.Bookmark = rs.LastModified
        head = rs!ID
        rs.Close
    End If
    Set rs = db.OpenRecordset("11_Движение_Строки", dbOpenDynaset)
    rs.AddNew
    rs!id_движения = head
    rs!id_партии = party
    rs!id_gso = gso
    rs![Количество] = qty
    rs.Update
    rs.Close
    ws.CommitTrans dbForceOSFlush
    trans = False
    done = True
    mHead17 = head
    ' Следующая позиция того же документа; уже записанная строка не редактируется.
    Me!txtDate17.Locked = True
    Me!cboSupplier17.Locked = True
    Me!txtDoc17.Locked = True
    Me!txtNote17.Locked = True
    Me!txtLot17 = Null
    Me!txtProduced17 = Null
    Me!txtShelf17 = Null
    Me!txtQty17 = Null
    Me!txtValue17 = Null
    mValues17.RemoveAll
    RefreshValues17
    Me!lblReceipt17.Caption = "Приход № " & mHead17 & ": позиция записана. Можно добавить следующую или закрыть форму."
    mSaving17 = False
    Exit Sub
Failed:
    fault = Err.Description
    On Error Resume Next
    If trans Then
        Err.Clear
        ws.Rollback
        If Err.Number <> 0 Then
            MsgBox "Откат не подтверждён. Не повторяйте сохранение; обратитесь к администратору.", vbCritical
            Exit Sub
        End If
    End If
    If Not rs Is Nothing Then rs.Close
    If done Then
        MsgBox "Позиция уже записана. Закройте форму и проверьте приход в журнале.", vbInformation
    Else
        mSaving17 = False
        MsgBox "Позиция не сохранена: " & fault, vbExclamation
    End If
End Sub

Private Sub cmdReceiptClose17_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Nz(Me.OpenArgs, "") <> "GSO_NEW" Or mSaving17 Then Exit Sub
    Dim hasValues As Boolean
    If Not mValues17 Is Nothing Then hasValues = (mValues17.Count > 0)
    If hasValues Or Len(Trim$(Nz(Me!txtLot17, ""))) > 0 Or Not IsNull(Me!txtQty17) Or Not IsNull(Me!txtValue17) Then
        Cancel = (MsgBox("Закрыть форму без сохранения текущей позиции? Ранее сохранённые позиции останутся.", _
                         vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes)
    End If
End Sub
