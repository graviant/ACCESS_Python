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
    Dim pid As Long

    If IsNull(Me!id_партии) Or Nz(Me!id_партии, 0) = 0 Then
        MsgBox "Не указан ID партии для этой строки.", vbExclamation, "Нет партии"
        Exit Sub
    End If

    pid = Nz(Me!id_партии, 0)

    ' Открываем F1_Приход как диалог и передаём ID партии
    DoCmd.OpenForm _
        "F1_Приход", _
        acNormal, _
        , _
        , _
        , _
        acDialog, _
        pid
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
