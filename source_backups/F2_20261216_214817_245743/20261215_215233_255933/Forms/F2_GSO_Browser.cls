Option Compare Database
Option Explicit


'=== Универсальный пересчёт фильтра подформы ===
Private Sub ApplyFilter()
    Dim cond As String
    Dim s As String

    ' 1) Дата окончания срока годности >= выбранной (fltExpFrom)
    If ControlExists(Me, "fltExpFrom") Then
        If Not IsNull(Me!fltExpFrom) Then
            s = "[Дата_окончания] >= #" & Format(Me!fltExpFrom, "yyyy\-mm\-dd") & "#"
            Call AddCond(cond, s)
        End If
    End If

    ' 2) Количество (Остаток) >= указанного (fltQtyFrom)
    If ControlExists(Me, "fltQtyFrom") Then
        If Not IsNull(Me!fltQtyFrom) And Me!fltQtyFrom <> "" Then
            s = "[Остаток] >= " & CLng(Me!fltQtyFrom)
            Call AddCond(cond, s)
        End If
    End If

    ' 3) Дата выпуска >= выбранной (fltDateFrom)
    If ControlExists(Me, "fltDateFrom") Then
        If Not IsNull(Me!fltDateFrom) Then
            s = "[Дата_выпуска] >= #" & Format(Me!fltDateFrom, "yyyy\-mm\-dd") & "#"
            Call AddCond(cond, s)
        End If
    End If

    ' 4) Фильтр по "Измеряемому показателю"
    ' Вариант A: combobox с ID показателя (cboIndicator)
    If ControlExists(Me, "cboIndicator") Then
        If Not IsNull(Me!cboIndicator) Then
            s = "EXISTS (" & _
                " SELECT 1" & _
                " FROM [6_Аттестованные значения] v" & _
                " INNER JOIN [2_Аттестованные характеристики СО] c" & _
                "   ON v.id_аттест_хар = c.ID" & _
                " WHERE v.id_gso = [id_gso]" & _
                "   AND v.[id_партии СО] = [id_партии]" & _
                "   AND c.Id_ИзмПок = " & CLng(Me!cboIndicator) & ")"
            Call AddCond(cond, s)
        End If
    End If
    
    ' Фильтруем по "Дате прихода"
    If Not IsNull(Me!fltArriveFrom) Then
    cond = cond & IIf(cond <> "", " AND ", "") & _
           "[Дата_прихода] >= #" & Format(Me!fltArriveFrom, "yyyy\/mm\/dd") & "#"
    End If

    ' Вариант B: текстовое поле по названию показателя (txtIndicator)
    If ControlExists(Me, "txtIndicator") Then
        If Nz(Me!txtIndicator & "", "") <> "" Then
            s = "EXISTS (" & _
                " SELECT 1" & _
                " FROM [6_Аттестованные значения] v" & _
                " INNER JOIN [2_Аттестованные характеристики СО] c" & _
                "   ON v.id_аттест_хар = c.ID" & _
                " INNER JOIN [1_Измеряемые показатели] i" & _
                "   ON c.Id_ИзмПок = i.ID" & _
                " WHERE v.id_gso = [id_gso]" & _
                "   AND v.[id_партии СО] = [id_партии]" & _
                "   AND i.[Измеряемый показатель] LIKE '*" & Replace(Me!txtIndicator, "'", "''") & "*')"
            Call AddCond(cond, s)
        End If
    End If

    ' Применяем к подформе
    With Me.sfmList.Form
        If Len(cond) > 0 Then
            .Filter = cond
            .FilterOn = True
        Else
            .FilterOn = False
            .Filter = ""
        End If
    End With
End Sub

'=== Вспомогательно: накапливать условия ===
Private Sub AddCond(ByRef cond As String, ByVal piece As String)
    If Len(cond) > 0 Then
        cond = cond & " AND " & piece
    Else
        cond = piece
    End If
End Sub

'=== При загрузке: сброс + автоприменение значений по умолчанию ===
Private Sub Form_Load()
    On Error Resume Next
    Me.sfmList.Form.FilterOn = False
    Me.sfmList.Form.Filter = ""

    ' Если хочешь задать дефолт прямо в коде:
    ' If IsNull(Me!fltQtyFrom) Then Me!fltQtyFrom = 1     ' пример

    ' ВАЖНО: автоматически применить текущие значения контролов
    ApplyFilter
End Sub

'=== Автоприменение при изменении контролов ===
Private Sub cboIndicator_AfterUpdate():        ApplyFilter: End Sub
Private Sub txtIndicator_AfterUpdate():        ApplyFilter: End Sub
Private Sub fltExpFrom_AfterUpdate():          ApplyFilter: End Sub
Private Sub fltQtyFrom_AfterUpdate():          ApplyFilter: End Sub
Private Sub fltDateFrom_AfterUpdate():         ApplyFilter: End Sub
Private Sub fltArriveFrom_AfterUpdate()
    ApplyFilter
End Sub

'=== Проверка существования контрола по имени ===
Private Function ControlExists(frm As Form, ctlName As String) As Boolean
    On Error GoTo EH
    Dim x As Control
    Set x = frm.Controls(ctlName)
    ControlExists = True
    Exit Function
EH:
    ControlExists = False
End Function
