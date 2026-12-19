Option Compare Database
Option Explicit

Private mEditPartyMode As Boolean   ' False = обычный режим, True = разрешено редактирование реквизитов партии


Private Sub Form_BeforeUpdate(Cancel As Integer)

    ' --- пустая строка? отмена, как было ---
    If IsLineEmpty() Then
        MsgBox "BeforeUpdate сработало"
        Cancel = True
        If Me.Dirty Then Me.Undo
        Exit Sub
    End If

    Dim vGSO As Variant, vNo As Variant, vDt As Variant, vSrok As Variant
    Dim pid As Long
    Dim curPid As Long
    Dim db As DAO.Database
    Dim sql As String
    Dim pidConflict As Long     ' <-- для проверки конфликта

    curPid = Nz(Me!id_партии, 0)

    ' id_gso берём из подформы или из родителя (если связан Master/Child)
    vGSO = Nz(Me!id_gso, 0)
    If vGSO = 0 Then
        On Error Resume Next
        vGSO = Nz(Me.Parent!id_gso, 0)
        On Error GoTo 0
    End If

    vNo = Trim(Nz(Me!txtНомерПартии, ""))
    vDt = Me!txtДатаВыпуска
    vSrok = Me!txtSrokGodn

    If vGSO = 0 Or Len(vNo) = 0 Or Not IsDate(vDt) Then
        MsgBox "Укажите ГСО, Номер партии и Дату выпуска.", vbExclamation, "Недостаточно данных"
        Cancel = True
        Exit Sub
    End If

     If curPid <> 0 Then
        ' Строка уже привязана к существующей партии.
        ' Изменение реквизитов партии теперь обрабатывается по кнопке (SavePartyChanges),
        ' поэтому при сохранении строки здесь НИЧЕГО с партией не делаем.
        Exit Sub
    End If

    '=== 2) ЕСЛИ ПАРТИЯ ЕЩЁ НЕ ПРИВЯЗАНА (НОВАЯ/НЕПРИВЯЗАННАЯ СТРОКА) ===
    pid = GetPartyId(CLng(vGSO), vNo, CDate(vDt))

    If pid <> 0 Then
        ' Уже есть — просто привяжем строку; срок не трогаем, только покажем
        Me!id_партии = pid
        Me!txtSrokGodn = DLookup("[Срок годности, мес]", "[5_Партии СО]", "ID=" & pid)

        MsgBox "Такая партия уже существует. Строка будет привязана к существующей (ID=" & pid & ").", _
               vbInformation, "Партия найдена"
    Else
        ' Новая партия — создаём
        If Not IsNumeric(vSrok) Then
            MsgBox "Укажите срок годности (в месяцах) целым числом для новой партии.", vbExclamation, "Нет срока годности"
            Cancel = True
            Exit Sub
        End If
        If CLng(vSrok) < 0 Then
            MsgBox "Срок годности не может быть отрицательным.", vbExclamation
            Cancel = True
            Exit Sub
        End If

        pid = EnsurePartyId(CLng(vGSO), vNo, CDate(vDt), CLng(vSrok))
        Me!id_партии = pid
        MsgBox "Партия создана и привязана (ID=" & pid & ").", vbInformation
    End If

End Sub


Private Sub Form_AfterUpdate()
    Dim curId As Long, pid As Long
    curId = Nz(Me!id_строки, 0)

    ' Перезагружаем, чтобы поля из JOIN обновились
    Me.Requery

    If curId <> 0 Then
        Me.Recordset.FindFirst "id_строки=" & curId
    End If

    ' Обновим txtSrokGodn значением из справочника (на случай созданной партии)
    pid = Nz(Me!id_партии, 0)
    If pid <> 0 Then
        Me!txtSrokGodn = DLookup("[Срок годности, мес]", "[5_Партии СО]", "ID=" & pid)
    End If
        ' после сохранения обновляем связанную подформу с аттестованными характеристиками
    RefreshSubformAH_AZ
    
    'Чтобы после BeforeUpdate/AfterUpdate форма не оставалась в «режиме редактирования»
    mEditPartyMode = False
    TogglePartyInputs (Nz(Me!id_партии, 0) <> 0)

End Sub


Private Sub Form_Current()
    Dim pid As Long
    pid = Nz(Me!id_партии, 0)

    ' При переходе на другую строку по умолчанию выходим из режима редактирования
    mEditPartyMode = False

    If pid <> 0 Then
        ' Заполнить поля ввода значениями текущей партии
        Me!txtНомерПартии = DLookup("[Номер_партии]", "[5_Партии СО]", "ID=" & pid)
        Me!txtДатаВыпуска = DLookup("[Дата_выпуска]", "[5_Партии СО]", "ID=" & pid)
        Me!txtSrokGodn = DLookup("[Срок годности, мес]", "[5_Партии СО]", "ID=" & pid)
    Else
        ' Нет привязки к партии — готовим ввод новой
        Me!txtНомерПартии = ""
        Me!txtДатаВыпуска = Null
        Me!txtSrokGodn = Null
    End If

    ' Блокируем/разблокируем поля с учётом режима редактирования
    TogglePartyInputs (pid <> 0)

    ' при переходе на другую строку обновляем связанную подформу
    RefreshSubformAH_AZ
End Sub


Private Sub TogglePartyInputs(ByVal isExisting As Boolean)
    Dim lockState As Boolean

    ' Если строка привязана к существующей партии и НЕ в режиме редактирования — блокируем
    lockState = isExisting And (Not mEditPartyMode)

    Me!txtНомерПартии.Locked = lockState
    Me!txtДатаВыпуска.Locked = lockState
    Me!txtSrokGodn.Locked = lockState
    Me!Количество.Locked = lockState
    Me!id_gso.Locked = lockState

    ' (по желанию) менять Enabled тоже:
    'Me!txtНомерПартии.Enabled = Not lockState
    'Me!txtДатаВыпуска.Enabled = Not lockState
    'Me!txtSrokGodn.Enabled = Not lockState
    'Me!Количество.Enabled = Not lockState
    'Me!id_gso.Enabled = Not lockState
End Sub


Private Sub Количество_Enter()
    Call PrecheckPartyOnFocus
End Sub


Private Sub PrecheckPartyOnFocus()
    Dim vGSO As Variant, vNo As Variant, vDt As Variant
    Dim pid As Long

    ' Берём id_gso из подформы или из родителя
    vGSO = Nz(Me!id_gso, 0)
    If vGSO = 0 Then
        On Error Resume Next
        vGSO = Nz(Me.Parent!id_gso, 0)
        On Error GoTo 0
    End If

    vNo = Trim(Nz(Me!txtНомерПартии, ""))
    vDt = Me!txtДатаВыпуска
    If vGSO = 0 Or Len(vNo) = 0 Or Not IsDate(vDt) Then Exit Sub

    ' Ищем существующую партию
    pid = GetPartyId(CLng(vGSO), vNo, CDate(vDt))
    If pid = 0 Then Exit Sub

    ' Проставляем FK, если отличается
    If Nz(Me!id_партии, 0) <> pid Then Me!id_партии = pid

    ' По желанию: выровнять вводимое txtSrokGodn с фактическим сроком партии
    Dim srok As Variant
    srok = DLookup("[Срок годности, мес]", "[5_Партии СО]", "ID=" & pid)
    If Nz(Me!txtSrokGodn, "") <> Nz(srok, "") Then Me!txtSrokGodn = srok

    ' Сообщение
    MsgBox "Такая партия уже существует. Строка будет привязана к существующей (ID=" & pid & ").", _
           vbInformation, "Партия найдена"

    ' Обновляем только нужные вычисляемые поля, без общего Recalc
    On Error Resume Next
    Me!Номер_партии.Requery
    Me!Дата_выпуска.Requery
    Me.Controls("Срок годности, мес").Requery
    Me.Repaint
    On Error GoTo 0
    
    ' (по желанию) вернуть фокус
    Me!Количество.SetFocus
End Sub


' ... функция для отмены ввода партии ...
Private Function IsLineEmpty() As Boolean
    IsLineEmpty = _
        (Len(Trim(Nz(Me!txtНомерПартии, ""))) = 0) And _
        (IsNull(Me!txtДатаВыпуска)) And _
        (Len(Trim(Nz(Me!txtSrokGodn, ""))) = 0) And _
        (Nz(Me!Количество, 0) = 0) And _
        (Nz(Me!id_партии, 0) = 0)
End Function


' ... функция для отмены ввода партии ...
Private Function IsLineEmpty2() As Boolean
    IsLineEmpty2 = _
        (Len(Trim(Nz(Me!txtНомерПартии, ""))) = 0) And _
        (IsNull(Me!txtДатаВыпуска)) And _
        (IsNull(Me!txtSrokGodn)) And _
        (IsNull(Me!id_gso))

End Function


' Срабатывает на любые ошибки привязанных полей при сохранении записи
Private Sub Form_Error(DataErr As Integer, Response As Integer)
    ' 3317 / 3314 — типовые ошибки проверки поля/таблицы (Required/ValidationRule)
    If (DataErr = 3317 Or DataErr = 3314) And IsLineEmpty2() Then
        ' Тихо проглатываем системное сообщение и отменяем несостоявшееся сохранение
        Response = acDataErrContinue
        If Me.Dirty Then Me.Undo
        Exit Sub
    End If
End Sub


Private Sub Form_AfterInsert()
    RefreshSubformAH_AZ
End Sub


'=== обновляет связь с подформой АХ/АЗ на главной форме ===
Private Sub RefreshSubformAH_AZ()
    On Error Resume Next

    ' 1) прокинуть текущую партию в главный текстбокс
    If Me.NewRecord Then
        Me.Parent!txtCurrentPartyID = Null
    Else
        Me.Parent!txtCurrentPartyID = Nz(Me!id_партии, Null)
    End If

    ' (диагностика без падения на Null)
    'MsgBox "PID=" & Nz(Me.Parent!txtCurrentPartyID, "NULL")

    ' 2) перереквестить ИМЕННО КОНТРОЛ подформы
    Me.Parent![F1_2_AH_AZ].Requery

    On Error GoTo 0
End Sub


Private Sub cmdEditParty_Click()
    Dim hasParty As Boolean
    hasParty = (Nz(Me!id_партии, 0) <> 0)

    If Not mEditPartyMode Then
        ' --- ВХОД в режим редактирования партии ---
        mEditPartyMode = True
        TogglePartyInputs hasParty
        Me!cmdEditParty.Caption = "Сохранить партию"
    Else
        ' --- ВЫХОД из режима редактирования: пробуем сохранить ---
        If hasParty Then
            If Not SavePartyChanges() Then
                ' если внутри сохранения была ошибка/отмена — остаёмся в режиме редактирования
                Exit Sub
            End If
        End If

        mEditPartyMode = False
        TogglePartyInputs hasParty
        Me!cmdEditParty.Caption = "Редактировать партию"

        ' На всякий случай обновим данные из таблицы
        Me.Requery
    End If
End Sub


'Выносим сохранение партии в отдельную функцию
Private Function SavePartyChanges() As Boolean
    Dim vGSO As Variant, vNo As Variant, vDt As Variant, vSrok As Variant
    Dim curPid As Long
    Dim db As DAO.Database
    Dim sql As String
    Dim pidConflict As Long

    SavePartyChanges = False  ' по умолчанию — неуспех

    curPid = Nz(Me!id_партии, 0)
    If curPid = 0 Then
        MsgBox "Строка не привязана к партии. Сохранять нечего.", vbExclamation
        Exit Function
    End If

    ' Берём значения из формы
    vGSO = Nz(Me!id_gso, 0)
    If vGSO = 0 Then
        On Error Resume Next
        vGSO = Nz(Me.Parent!id_gso, 0)
        On Error GoTo 0
    End If

    vNo = Trim(Nz(Me!txtНомерПартии, ""))
    vDt = Me!txtДатаВыпуска
    vSrok = Me!txtSrokGodn

    If vGSO = 0 Or Len(vNo) = 0 Or Not IsDate(vDt) Then
        MsgBox "Укажите ГСО, Номер партии и Дату выпуска.", vbExclamation, "Недостаточно данных"
        Exit Function
    End If

    If Not IsNumeric(vSrok) Then
        MsgBox "Укажите срок годности (в месяцах) целым числом.", vbExclamation, "Нет срока годности"
        Exit Function
    End If
    If CLng(vSrok) < 0 Then
        MsgBox "Срок годности не может быть отрицательным.", vbExclamation
        Exit Function
    End If

    '=== Проверка на конфликт: есть ли ДРУГАЯ партия с такими реквизитами ===
    pidConflict = Nz(DLookup("ID", "[5_Партии СО]", _
                    "[id_gso]=" & CLng(vGSO) & " AND " & _
                    "[Номер_партии]='" & Replace(vNo, "'", "''") & "' AND " & _
                    "[Дата_выпуска]=#" & Format(CDate(vDt), "yyyy\/mm\/dd") & "# AND " & _
                    "ID<>" & curPid), 0)

    If pidConflict <> 0 Then
        ' Конфликт: такая партия уже есть — перепривязываем строку
        Me!id_партии = pidConflict
        Me!txtSrokGodn = DLookup("[Срок годности, мес]", "[5_Партии СО]", "ID=" & pidConflict)

        MsgBox "Такая партия уже существует. Строка будет привязана к существующей (ID=" & pidConflict & ").", _
               vbInformation, "Партия найдена"
        SavePartyChanges = True
        Exit Function
    End If

    '=== Конфликта нет — реально обновляем существующую партию ===
    Set db = CurrentDb

    sql = "UPDATE [5_Партии СО] SET " & _
          "[id_gso]=" & CLng(vGSO) & ", " & _
          "[Номер_партии]='" & Replace(vNo, "'", "''") & "', " & _
          "[Дата_выпуска]=#" & Format(CDate(vDt), "yyyy\/mm\/dd") & "#, " & _
          "[Срок годности, мес]=" & CLng(vSrok) & " " & _
          "WHERE ID=" & curPid & ";"

    db.Execute sql, dbFailOnError

    Me!txtSrokGodn = CLng(vSrok)

    SavePartyChanges = True
End Function
