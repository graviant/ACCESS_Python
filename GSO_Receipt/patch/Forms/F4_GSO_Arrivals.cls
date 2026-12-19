Option Compare Database
Option Explicit

' Базовый фильтр, с которым форму открыли (id_партии = ...), если есть
Private mBaseFilter As String
Private mBaseFilterInitialized As Boolean


Private Sub Form_Load()

    ' Если форму открыли через кнопку с WhereCondition,
    ' в OpenArgs будет строка типа "id_партии = 123"
    If Len(Nz(Me.OpenArgs, "")) > 0 Then
        mBaseFilter = Me.OpenArgs
    Else
        ' Если форму просто открыли из панели объектов — базового фильтра нет
        mBaseFilter = ""
    End If

    ApplyFilter

End Sub


Private Sub cmdMore_Click()
    On Error GoTo Failed
    Const TARGET_FORM As String = "F1_Приход"
    Dim moveId As Long, lineId As Long, partyId As Long
    Dim receiptKey As String
    Dim target As Object

    If Me.NewRecord Or Me.Dirty Then
        MsgBox "Выберите сохранённую строку прихода.", vbInformation, "Подробно"
        Exit Sub
    End If
    With Me.Recordset
        If .BOF Or .EOF Then
            MsgBox "В списке нет текущего прихода.", vbInformation, "Подробно"
            Exit Sub
        End If
        moveId = Nz(.Fields("id_движения").Value, 0)
        lineId = Nz(.Fields("id_строки").Value, 0)
        partyId = Nz(.Fields("id_партии").Value, 0)
    End With
    If moveId <= 0 Or lineId <= 0 Or partyId <= 0 Then
        MsgBox "У строки нет документа, позиции или партии. Обновите список.", vbExclamation, "Подробно"
        Exit Sub
    End If

    receiptKey = CStr(moveId) & ":" & CStr(lineId) & ":" & CStr(partyId)
    If CurrentProject.AllForms(TARGET_FORM).IsLoaded Then
        ' Уже открытая форма не получит новое событие Load.
        Set target = Forms(TARGET_FORM)
        If target.CurrentView <> 1 Then
            MsgBox "Закройте F1_Приход в другом режиме просмотра.", vbExclamation, "Подробно"
            Exit Sub
        End If
        If Not target.ShowReceipt(receiptKey) Then Exit Sub
        target.Visible = True
        On Error GoTo FocusFailed
        target.SetFocus
    Else
        DoCmd.OpenForm FormName:=TARGET_FORM, View:=acNormal, _
                       WindowMode:=acDialog, OpenArgs:=receiptKey
    End If
    Exit Sub

FocusFailed:
    MsgBox "Позиция выбрана. Закройте список приходов, чтобы увидеть открытую F1_Приход.", vbInformation
    Exit Sub
Failed:
    If Err.Number <> 2501 Then
        MsgBox "Не удалось открыть приход: " & Err.Description, vbExclamation, "Подробно"
    End If
End Sub


Private Sub ApplyFilter()
    Dim cond As String
    Dim s As String

    ' 1) стартуем с базового фильтра
    '    (либо "id_партии = N", либо пусто, если открыли форму напрямую)
    cond = mBaseFilter

    ' 2) добавляем фильтр по показателю, если выбран
    If Not IsNull(Me!cboIndicator2) And Nz(Me!cboIndicator2, 0) <> 0 Then

        s = "EXISTS (" & _
            " SELECT 1" & _
            " FROM [6_Аттестованные значения] v" & _
            " INNER JOIN [2_Аттестованные характеристики СО] c" & _
            "   ON v.id_аттест_хар = c.ID" & _
            " WHERE v.id_gso = [id_gso]" & _
            "   AND v.[id_партии СО] = [id_партии]" & _
            "   AND c.Id_ИзмПок = " & CLng(Me!cboIndicator2) & _
            ")"

        If cond <> "" Then
            cond = "(" & cond & ") AND (" & s & ")"
        Else
            cond = s
        End If
    End If

    ' 3) применяем фильтр
    If cond <> "" Then
        Me.Filter = cond
        Me.FilterOn = True
    Else
        Me.Filter = ""
        Me.FilterOn = False
    End If
End Sub


'При загрузке формы сразу применить фильтр
Private Sub cboIndicator2_AfterUpdate()
    ApplyFilter
End Sub


' Это событие срабатывает на каждый ввод/удаление символа
Private Sub cboIndicator2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Or KeyCode = vbKeyBack Then
        Me!cboIndicator2 = Null
        ApplyFilter      ' при очистке клавишей удаляем фильтр по показателю
        KeyCode = 0
    End If
End Sub
