Option Compare Database
Option Explicit


' При загрузке установка на новую запись
Private Sub Form_Load()
    DoCmd.GoToRecord , , acNewRec
End Sub


Private Sub Form_Current()

    Me.lstChars.Requery
    
    If Me.NewRecord Then
        ' Новая запись > разблокируем нужные поля
        UnlockSelectedControls True
    Else
        ' Существующая запись > блокируем
        UnlockSelectedControls False
    End If
    
End Sub


Private Sub UnlockSelectedControls(blnUnlock As Boolean)

    Me!txtGsoNo.Locked = Not blnUnlock
    Me!txtGsoMark.Locked = Not blnUnlock
    Me!txtGsoName.Locked = Not blnUnlock

End Sub


Private Sub cmdAddChar_Click()
    Dim db As DAO.Database
    Dim gsoId As Long
    Dim charId As Long
    Dim crit As String

    ' 1. Проверим, что карточка ГСО уже сохранена
    If Me.NewRecord Then
        MsgBox "Сначала сохраните карточку ГСО.", vbExclamation, "Нет ID ГСО"
        Exit Sub
    End If

    gsoId = Nz(Me!ID, 0) ' PK ГСО в таблице 4_Номера и наименования СО
    If gsoId = 0 Then
        MsgBox "Не найден ID ГСО в текущей записи.", vbExclamation, "Ошибка"
        Exit Sub
    End If

    ' 2. Проверим, выбрана ли характеристика в ComboBox
    charId = Nz(Me!cmbChar, 0)
    If charId = 0 Then
        MsgBox "Выберите характеристику из списка.", vbExclamation, "Нет характеристики"
        Exit Sub
    End If

    ' 3. Проверим, нет ли уже такой записи (чтобы не дублировать)
    crit = "id_gso = " & gsoId & " AND id_certified_characteristic = " & charId
    If DCount("*", "7_GSO_Certified_character", crit) > 0 Then
        MsgBox "Такая характеристика уже добавлена для этого ГСО.", vbInformation, "Уже есть"
        Exit Sub
    End If

    ' 4. Добавляем запись
    Set db = CurrentDb
    db.Execute _
        "INSERT INTO [7_GSO_Certified_character] (id_gso, id_certified_characteristic) " & _
        "VALUES (" & gsoId & ", " & charId & ")", _
        dbFailOnError

    Set db = Nothing

    ' 6. Сбросим ComboBox (по желанию)
    Me!cmbChar = Null
    
    ' Обновим поле lstChars
    Me.lstChars.Requery
End Sub


Private Sub lstChars_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim db As DAO.Database
    Dim gsoId As Long
    Dim i As Long
    Dim charId As Long
    Dim crit7 As String
    Dim crit6 As String
    Dim hadBlocked As Boolean

    ' Реагируем только на Delete
    If KeyCode <> vbKeyDelete Then Exit Sub

    ' Если нет выбранных строк – выходим
    If Me.lstChars.ListIndex < 0 And Me.lstChars.ItemsSelected.Count = 0 Then Exit Sub

    ' Карточка ГСО должна быть сохранена
    If Me.NewRecord Then
        MsgBox "Нечего удалять: карточка ГСО ещё не сохранена.", _
               vbExclamation, "Удаление"
        KeyCode = 0
        Exit Sub
    End If

    gsoId = Nz(Me!ID, 0)
    If gsoId = 0 Then
        KeyCode = 0
        Exit Sub
    End If

    ' Подтверждение
    If MsgBox("Удалить выбранные характеристики для этого ГСО?", _
              vbYesNo + vbQuestion, "Удаление характеристик") <> vbYes Then
        KeyCode = 0
        Exit Sub
    End If

    Set db = CurrentDb
    hadBlocked = False

    ' Перебираем все строки списка (MultiSelect = Simple)
    For i = 0 To Me.lstChars.ListCount - 1
        If Me.lstChars.Selected(i) Then

            ' Первая колонка lstChars = ID характеристики (из 2_Аттестованные характеристики СО)
            charId = Me.lstChars.Column(0, i)

            ' --- 1) Проверяем, есть ли аттестованные значения для этого ГСО и характеристики ---
            crit6 = "id_gso = " & gsoId & " AND id_аттест_хар = " & charId

            If DCount("*", "[6_Аттестованные значения]", crit6) > 0 Then
                ' Есть запись в 6_Аттестованные значения -> удалять нельзя
                hadBlocked = True
            Else
                ' --- 2) Аттестованных значений нет -> можно удалить связь в 7_GSO_Certified_character ---
                crit7 = "id_gso = " & gsoId & " AND id_certified_characteristic = " & charId
                db.Execute "DELETE FROM [7_GSO_Certified_character] WHERE " & crit7, dbFailOnError
            End If

        End If
    Next i

    Set db = Nothing

    ' Обновляем список после удаления
    Me.lstChars.Requery

    ' Если что-то было заблокировано – покажем сообщение один раз
    If hadBlocked Then
        MsgBox "Удалить нельзя, аттестованное значение было присвоено.", _
               vbExclamation, "Удаление запрещено"
    End If

    ' Отключаем стандартную реакцию Access на Delete
    KeyCode = 0
End Sub
