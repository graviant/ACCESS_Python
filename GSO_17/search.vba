Private Function FindCardRows(Optional ByVal term As String = "") As String
    Dim sql As String, key As String
    sql = "SELECT [ID], IIf(Len(Trim(Nz([Номер ГСО],'')))=0,'(без номера)',[Номер ГСО]) AS [Номер], " & _
          "[Обозначение СО], [Наименование СО] FROM [4_Номера и наименования СО]"
    term = Trim$(term)
    If Len(term) > 0 Then
        key = "'" & Replace(term, "'", "''") & "'"
        sql = sql & " WHERE InStr(1,Nz([Номер ГСО],'')," & key & ",1)>0" & _
                    " OR InStr(1,Nz([Обозначение СО],'')," & key & ",1)>0" & _
                    " OR InStr(1,Nz([Наименование СО],'')," & key & ",1)>0"
    End If
    FindCardRows = sql & " ORDER BY [Номер ГСО], [Обозначение СО], [Наименование СО], [ID];"
End Function

Private Sub cboFind17_Enter()
    Me!cboFind17.RowSource = FindCardRows()
End Sub

Private Sub cboFind17_Change()
    If Not mFiltering17 Then Me.TimerInterval = 180
End Sub

Private Sub cboFind17_Exit(Cancel As Integer)
    Me.TimerInterval = 0
End Sub

Private Sub cboFind17_NotInList(NewData As String, Response As Integer)
    Response = acDataErrContinue
    Me.TimerInterval = 0
    Me!cboFind17.Undo
    MsgBox "Для выбора укажите строку из списка. Текст поиска не сохраняется.", vbInformation, "Поиск ГСО"
End Sub

Private Sub Form_Timer()
    On Error GoTo Done
    Dim box As Access.ComboBox, term As String, sql As String, pos As Long, span As Long
    Me.TimerInterval = 0
    If Me.ActiveControl.Name <> "cboFind17" Then Exit Sub
    Set box = Me!cboFind17
    term = box.Text
    pos = box.SelStart
    span = box.SelLength
    sql = FindCardRows(term)
    If box.RowSource = sql Then Exit Sub
    mFiltering17 = True
    box.RowSource = sql
    If box.Text <> term Then box.Text = term
    If box.ListCount > 0 Then box.Dropdown
    box.SelStart = pos
    box.SelLength = span
Done:
    mFiltering17 = False
End Sub
