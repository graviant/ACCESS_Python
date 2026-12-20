Option Compare Database
Option Explicit

Private mFiltering17 As Boolean
Private mMode17 As Long
Private mCard17 As Long
Private mPending17 As Collection
Private mSaving17 As Boolean
Private Const CHARS As String = "SELECT [ID], [Аттестованная характеристика] FROM [2_Аттестованные характеристики СО]"

Private Sub Form_Load()
    Set mPending17 = New Collection
    Me!cboFind17.RowSource = FindCardRows()
    Me!cboChar17.RowSource = CHARS & " ORDER BY [Аттестованная характеристика], [ID];"
    StartMode17 0
End Sub

Private Sub StartMode17(ByVal mode As Long)
    mMode17 = mode
    Me!txtCardNo17.Locked = (mode = 0 Or mode = 2)
    Me!txtCardName17.Locked = (mode = 0)
    Me!txtCardMark17.Locked = (mode = 0)
    Me!cboChar17.Enabled = (mode <> 0)
    Me!cmdAddChar17.Enabled = (mode <> 0)
    Me!cmdRemoveChar17.Enabled = (mode = 1 Or mode = 2)
    Me!cmdSave17.Enabled = (mode <> 0)
    Me!cmdEdit17.Enabled = (mode = 0 And mCard17 > 0)
    Select Case mode
        Case 0: Me!lblMode17.Caption = "Поиск и просмотр карточки"
        Case 1: Me!lblMode17.Caption = "Новая карточка с номером"
        Case 2: Me!lblMode17.Caption = "Новая карточка без номера"
        Case 3: Me!lblMode17.Caption = "Редактирование: очистите номер, если его нет в документах"
    End Select
End Sub

Private Function Discard17() As Boolean
    Discard17 = (mMode17 = 0)
    If Not Discard17 Then Discard17 = (MsgBox("Отменить несохранённые изменения карточки?", _
        vbQuestion + vbYesNo + vbDefaultButton2, "Карточка ГСО") = vbYes)
End Function

Private Sub NewCard17(ByVal mode As Long)
    If Not Discard17() Then Exit Sub
    mCard17 = 0
    Me!cboFind17 = Null
    Me!txtCardNo17 = Null
    Me!txtCardName17 = Null
    Me!txtCardMark17 = Null
    Me!cboChar17 = Null
    Set mPending17 = New Collection
    RefreshChars17
    StartMode17 mode
    If mode = 1 Then
        Me!txtCardNo17.SetFocus
    Else
        Me!txtCardMark17.SetFocus
    End If
End Sub

Private Sub cmdNewNo17_Click()
    NewCard17 1
End Sub

Private Sub cmdNewEmpty17_Click()
    NewCard17 2
End Sub

Private Sub cmdEdit17_Click()
    If mCard17 = 0 Then Exit Sub
    Me!txtCardName17.SetFocus
    StartMode17 3
End Sub

Private Sub cboFind17_AfterUpdate()
    On Error GoTo Failed
    Dim selected As Long, db As DAO.Database, rs As DAO.Recordset
    Me.TimerInterval = 0
    selected = Nz(Me!cboFind17, 0)
    If selected = 0 Then Exit Sub
    If Not Discard17() Then
        Me!cboFind17 = Null
        Exit Sub
    End If
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT * FROM [4_Номера и наименования СО] WHERE [ID]=" & selected, dbOpenSnapshot)
    If rs.EOF Then Err.Raise vbObjectError + 710, , "Карточка больше не найдена."
    Me!txtCardNo17 = rs![Номер ГСО]
    Me!txtCardName17 = rs![Наименование СО]
    Me!txtCardMark17 = rs![Обозначение СО]
    rs.Close
    Set mPending17 = New Collection
    Set rs = db.OpenRecordset("SELECT DISTINCT [id_certified_characteristic] FROM [7_GSO_Certified_character] " & _
        "WHERE [id_gso]=" & selected & " AND [id_certified_characteristic] Is Not Null", dbOpenSnapshot)
    Do Until rs.EOF
        mPending17.Add CLng(rs.Fields(0).Value), "K" & rs.Fields(0).Value
        rs.MoveNext
    Loop
    rs.Close
    mCard17 = selected
    Me!cboChar17 = Null
    RefreshChars17
    StartMode17 0
    Exit Sub
Failed:
    mCard17 = 0
    Set mPending17 = New Collection
    Me!cboFind17 = Null
    Me!txtCardNo17 = Null
    Me!txtCardName17 = Null
    Me!txtCardMark17 = Null
    StartMode17 0
    RefreshChars17
    MsgBox Err.Description, vbExclamation, "Карточка ГСО"
End Sub

Private Sub RefreshChars17()
    Dim item As Variant, ids As String, condition As String
    For Each item In mPending17
        If Len(ids) > 0 Then ids = ids & ","
        ids = ids & CStr(CLng(item))
    Next item
    condition = "1=0"
    If Len(ids) > 0 Then condition = "[ID] IN (" & ids & ")"
    Me!lstChars17.RowSource = CHARS & " WHERE " & condition & " ORDER BY [Аттестованная характеристика], [ID];"
End Sub

Private Sub cmdAddChar17_Click()
    Dim id As Long, item As Variant
    id = Nz(Me!cboChar17, 0)
    If mMode17 = 0 Or id <= 0 Then Exit Sub
    For Each item In mPending17
        If CLng(item) = id Then Exit Sub
    Next item
    mPending17.Add id, "K" & id
    Me!cboChar17 = Null
    RefreshChars17
End Sub

Private Sub cmdRemoveChar17_Click()
    Dim id As Long
    If mMode17 <> 1 And mMode17 <> 2 Then Exit Sub
    id = Nz(Me!lstChars17, 0)
    If id <= 0 Then Exit Sub
    mPending17.Remove "K" & id
    RefreshChars17
End Sub

Private Function Duplicate17(ByVal db As DAO.Database, ByVal ownId As Long, _
                             ByVal num As String, ByVal mark As String) As String
    Dim q As DAO.QueryDef, rs As DAO.Recordset, clause As String
    If Len(num) > 0 Then
        clause = "Trim(Nz([Номер ГСО],''))=[pKey]"
    Else
        clause = "Len(Trim(Nz([Номер ГСО],'')))=0 AND Trim(Nz([Обозначение СО],''))=[pKey]"
    End If
    Set q = db.CreateQueryDef("", "PARAMETERS pOwn Long, pKey Text(50); " & _
        "SELECT TOP 1 * FROM [4_Номера и наименования СО] WHERE [ID]<>[pOwn] AND " & clause & " ORDER BY [ID];")
    q!pOwn = ownId
    If Len(num) > 0 Then
        q!pKey = num
    Else
        q!pKey = mark
    End If
    Set rs = q.OpenRecordset(dbOpenSnapshot)
    If Not rs.EOF Then Duplicate17 = "Карточка ID " & rs!ID & ": " & _
        Nz(rs![Номер ГСО], "(без номера)") & " | " & Nz(rs![Обозначение СО], "") & _
        " | " & Nz(rs![Наименование СО], "")
    rs.Close
    q.Close
End Function

Private Sub cmdSave17_Click()
    On Error GoTo Failed
    Dim ws As DAO.Workspace, db As DAO.Database, rs As DAO.Recordset, link As DAO.QueryDef, check As DAO.Recordset
    Dim num As String, title As String, mark As String, duplicate As String, item As Variant
    Dim writeSql As String
    Dim cardId As Long, trans As Boolean, done As Boolean, fault As String
    If mMode17 = 0 Or mSaving17 Then Exit Sub
    num = Trim$(Nz(Me!txtCardNo17, ""))
    title = Trim$(Nz(Me!txtCardName17, ""))
    mark = Trim$(Nz(Me!txtCardMark17, ""))
    If (mMode17 = 1 And Len(num) = 0) Or Len(title) = 0 Or Len(mark) = 0 Then
        MsgBox "Заполните наименование, обозначение и, если выбран режим с номером, номер.", vbExclamation
        Exit Sub
    End If
    If Len(num) > 50 Or Len(title) > 100 Or Len(mark) > 50 Then
        MsgBox "Максимум: номер и обозначение 50 знаков, наименование 100.", vbExclamation
        Exit Sub
    End If
    If mMode17 = 3 And Len(num) = 0 Then
        If MsgBox("Сохранить эту карточку без номера?", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    End If
    If mPending17.Count = 0 Then
        If MsgBox("Сохранить карточку без характеристик?", vbYesNo + vbDefaultButton2 + vbQuestion) <> vbYes Then Exit Sub
    End If
    mSaving17 = True
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    ws.BeginTrans
    trans = True
    duplicate = Duplicate17(db, mCard17, num, mark)
    If Len(duplicate) > 0 Then
        ws.Rollback
        trans = False
        mSaving17 = False
        MsgBox "Сохранение отменено: найдена существующая запись." & vbCrLf & duplicate, _
               vbInformation, "Карточка ГСО"
        Exit Sub
    End If
    ' Список поиска читает эту же таблицу: не запрашиваем блокировку всей таблицы.
    writeSql = "SELECT * FROM [4_Номера и наименования СО]"
    If mCard17 > 0 Then writeSql = writeSql & " WHERE [ID]=" & mCard17
    Set rs = db.OpenRecordset(writeSql, dbOpenDynaset)
    If mCard17 = 0 Then
        rs.AddNew
    Else
        If rs.EOF Then Err.Raise vbObjectError + 711, , "Карточка больше не найдена."
        rs.Edit
    End If
    If Len(num) = 0 Then
        rs![Номер ГСО] = Null
    Else
        rs![Номер ГСО] = num
    End If
    rs![Наименование СО] = title
    rs![Обозначение СО] = mark
    rs.Update
    rs.Bookmark = rs.LastModified
    cardId = rs!ID
    Set link = db.CreateQueryDef("", "PARAMETERS pCard Long, pChar Long; " & _
        "INSERT INTO [7_GSO_Certified_character] ([id_gso],[id_certified_characteristic]) " & _
        "SELECT [pCard],c.[ID] FROM [2_Аттестованные характеристики СО] AS c WHERE c.[ID]=[pChar] " & _
        "AND NOT EXISTS (SELECT * FROM [7_GSO_Certified_character] AS m WHERE m.[id_gso]=[pCard] " & _
        "AND m.[id_certified_characteristic]=[pChar]);")
    link!pCard = cardId
    For Each item In mPending17
        link!pChar = CLng(item)
        link.Execute dbFailOnError
        If link.RecordsAffected = 0 Then
            Set check = db.OpenRecordset("SELECT [ID] FROM [7_GSO_Certified_character] WHERE [id_gso]=" & _
                    cardId & " AND [id_certified_characteristic]=" & CLng(item), dbOpenSnapshot)
            If check.EOF Then Err.Raise vbObjectError + 712, , "Характеристика не записана."
            check.Close
        End If
    Next item
    link.Close
    ws.CommitTrans dbForceOSFlush
    trans = False
    done = True
    mMode17 = 0
    rs.Close
    MsgBox "Карточка сохранена.", vbInformation, "Карточка ГСО"
    DoCmd.Close acForm, Me.Name, acSaveNo
    Exit Sub
Failed:
    fault = Err.Description
    On Error Resume Next
    If trans Then
        Err.Clear
        ws.Rollback
        If Err.Number <> 0 Then
            MsgBox "Откат не подтверждён. Закройте форму и обратитесь к администратору.", vbCritical
            Exit Sub
        End If
    End If
    If Not rs Is Nothing Then rs.Close
    If Not link Is Nothing Then link.Close
    If done Then
        MsgBox "Карточка уже записана. Закройте форму.", vbInformation
    Else
        mSaving17 = False
        MsgBox "Карточка не сохранена: " & fault, vbExclamation
    End If
End Sub

Private Sub cmdClose17_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not mSaving17 Then Cancel = Not Discard17()
End Sub
