Option Compare Database
Option Explicit

Private mIsEditingArrival As Boolean    ' флажок режима редактирования


Private Sub Form_Current()
    If Nz(Me.OpenArgs, "") = "GSO_NEW" Then Exit Sub
    Dim pid1 As Long
    pid1 = Nz(Me!id_поставщика, 0)

    If pid1 <> 0 Then
        ' Запретить редактировать поля
        TogglePartyInputs True
    Else
        TogglePartyInputs False
    End If
End Sub


Private Sub TogglePartyInputs(ByVal isExisting As Boolean)
    Me!id_поставщика.Locked = isExisting
    Me!Документ.Locked = isExisting
    Me!Комментарий.Locked = isExisting
    ' при желании ещё и визуально:
    'Me!txtНомерПартии.Enabled = Not isExisting
    'Me!txtДатаВыпуска.Enabled = Not isExisting
    'Me!txtSrokGodn.Enabled = Not isExisting
    'Me!Количество.Enabled = Not isExisting
    'Me!id_gso.Enabled = Not isExisting
End Sub


' Прежний вызов по партии разрешён только при единственной строке прихода.
Public Sub ShowParty(ByVal partyId As Long)
    Call ShowReceipt(CStr(partyId))
End Sub


Private Function ReceiptNumber(ByVal token As String) As Long
    If Len(token) = 0 Or Len(token) > 10 Or token Like "*[!0-9]*" Then GoTo InvalidKey
    ReceiptNumber = CLng(token)
    If ReceiptNumber > 0 Then Exit Function
InvalidKey:
    Err.Raise vbObjectError + 410, , "Некорректный идентификатор прихода."
End Function


' Ключ F4: движение:строка:партия. Номер документа для поиска не используется.
Public Function ShowReceipt(ByVal receiptKey As String) As Boolean
    On Error GoTo Failed
    Dim parts As Variant, moveId As Long, lineId As Long, partyId As Long
    Dim criteria As String, lineCriteria As String, fault As String
    Dim db As DAO.Database, hits As DAO.Recordset
    Dim rsHead As DAO.Recordset, rsLines As DAO.Recordset
    Dim frmLines As Access.Form, frmValues As Access.Form

    Set frmLines = Me.Controls("F1_MovementLines_Edit подчиненная форма").Form
    Set frmValues = Me.Controls("F1_2_AH_AZ").Form
    ' Не переходить с несохранённых записей и не сбрасывать несвязанные поля партии.
    If mIsEditingArrival Or Me.Dirty Or frmLines.Dirty Or frmValues.Dirty _
       Or frmLines!cmdEditParty.Caption = "Сохранить партию" _
       Or frmValues!Edit_AZ.Caption = "Сохранить" Then
        MsgBox "Сначала завершите редактирование прихода, партии или значения в F1.", vbExclamation, "Подробно"
        Exit Function
    End If

    parts = Split(receiptKey, ":")
    Select Case UBound(parts)
        Case 2
            moveId = ReceiptNumber(parts(0))
            lineId = ReceiptNumber(parts(1))
            partyId = ReceiptNumber(parts(2))
            criteria = "[id_движения]=" & moveId & " AND [id_строки]=" & lineId & _
                       " AND [id_партии]=" & partyId
        Case 0
            partyId = ReceiptNumber(parts(0))
            criteria = "[id_партии]=" & partyId
        Case Else
            Err.Raise vbObjectError + 411, , "Неверный формат ключа прихода."
    End Select

    ' Этот запрос исключает расходы. Проверка выполняется до перемещения формы.
    Set db = CurrentDb
    Set hits = db.OpenRecordset("SELECT [id_движения], [id_строки] " & _
        "FROM [F4_GSO_Arrivals_List] WHERE " & criteria, dbOpenSnapshot)
    If hits.EOF Then
        Err.Raise vbObjectError + 412, , "Приход не найден или изменён. Обновите список F4."
    End If
    moveId = hits.Fields("id_движения").Value
    lineId = hits.Fields("id_строки").Value
    hits.MoveNext
    If Not hits.EOF Then
        Err.Raise vbObjectError + 413, , "Для партии несколько строк. Выберите нужную в списке приходов F4."
    End If
    hits.Close
    Set hits = Nothing

    Set rsHead = Me.RecordsetClone
    rsHead.FindFirst "[ID]=" & moveId & " AND [Вид_операции]='Приход'"
    If rsHead.NoMatch Then
        Err.Raise vbObjectError + 414, , "Документ не виден в F1. Проверьте фильтр формы или откройте её заново."
    End If
    Me.Bookmark = rsHead.Bookmark

    ' Связь главной и подчинённой форм: ID -> id_движения.
    frmLines.Requery
    Set rsLines = frmLines.RecordsetClone
    lineCriteria = "[id_строки]=" & lineId & " AND [id_движения]=" & moveId & _
                   " AND [id_партии]=" & partyId
    rsLines.FindFirst lineCriteria
    If rsLines.NoMatch Then
        Err.Raise vbObjectError + 415, , "Нужная строка не видна в подформе. Проверьте её фильтр."
    End If
    frmLines.Bookmark = rsLines.Bookmark
    If Nz(Me.Recordset.Fields("ID").Value, 0) <> moveId _
       Or Nz(frmLines.Recordset.Fields("id_строки").Value, 0) <> lineId _
       Or Nz(frmLines.Recordset.Fields("id_движения").Value, 0) <> moveId _
       Or Nz(frmLines.Recordset.Fields("id_партии").Value, 0) <> partyId Then
        Err.Raise vbObjectError + 416, , "Не удалось подтвердить выбранную позицию."
    End If
    If Nz(Me!txtCurrentPartyID, 0) <> partyId Then
        Me!txtCurrentPartyID = partyId
        Me.Controls("F1_2_AH_AZ").Requery
    End If
    ShowReceipt = True
    Exit Function

Failed:
    fault = Err.Description
    MsgBox "Переход не выполнен. " & fault, vbExclamation, "Подробно"
End Function


Private Sub cmdEditArrival_Click()

    If Not mIsEditingArrival Then
        ' === ВХОД В РЕЖИМ РЕДАКТИРОВАНИЯ ===
        mIsEditingArrival = True
        
        Me.AllowEdits = True
        Me!Дата.Locked = False
        Me!Вид_операции.Locked = False
        Me!id_поставщика.Locked = False
        Me!Документ.Locked = False
        Me!Комментарий.Locked = False

        Me!cmdEditArrival.Caption = "Сохранить"

    Else
        ' === ВЫХОД ИЗ РЕЖИМА РЕДАКТИРОВАНИЯ (СОХРАНЕНИЕ) ===
        On Error Resume Next
        DoCmd.RunCommand acCmdSaveRecord
        On Error GoTo 0
        
        Me!Дата.Locked = True
        Me!Вид_операции.Locked = True
        Me!id_поставщика.Locked = True
        Me!Документ.Locked = True
        Me!Комментарий.Locked = True

        Me.AllowEdits = False
        mIsEditingArrival = False

        Me!cmdEditArrival.Caption = "Редактировать приход"
    End If

End Sub


Private Sub Form_Load()
    If Nz(Me.OpenArgs, "") = "GSO_NEW" Then
        On Error GoTo NewFailed
        Me.DataEntry = True
        Me.AllowAdditions = True
        Me.AllowEdits = True
        Me.AllowDeletions = False
        Me.NavigationButtons = False
        Me.RecordSelectors = False
        Me.Caption = "Новый приход ГСО"
        Me!cmdEditArrival.Visible = False
        Me!Вид_операции.DefaultValue = """Приход"""
        Me!Вид_операции.Locked = True
        Me!Дата.DefaultValue = "=Date()"
        Me!Дата.Locked = False
        TogglePartyInputs False
        Me.BeforeUpdate = "[Event Procedure]"
        Me.AfterInsert = "[Event Procedure]"
        Exit Sub
    End If

    'Чтобы форма всегда начиналась в заблокированном состоянии
    mIsEditingArrival = False

    Me!Дата.Locked = True
    Me!Вид_операции.Locked = True
    Me!id_поставщика.Locked = True
    Me!Документ.Locked = True
    Me!Комментарий.Locked = True

    Me.AllowEdits = False

    Me!cmdEditArrival.Caption = "Редактировать приход"

    ' Прямое открытие без параметров оставляет штатный режим F1.
    If Len(Nz(Me.OpenArgs, "")) > 0 Then
        If Not ShowReceipt(CStr(Me.OpenArgs)) Then
            ' Не оставлять пользователю случайный документ вместо выбранного.
            DoCmd.Close acForm, Me.Name, acSaveNo
        End If
    End If
    Exit Sub
NewFailed:
    MsgBox "Не удалось открыть новый приход: " & Err.Description, vbExclamation
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Nz(Me.OpenArgs, "") <> "GSO_NEW" Then Exit Sub
    If Nz(Me!Вид_операции, "") <> "Приход" Or Not IsDate(Me!Дата) Or Nz(Me!id_поставщика, 0) <= 0 Then
        Cancel = True
        MsgBox "Проверьте дату и выберите поставщика. Для отмены ввода нажмите Esc.", vbExclamation, "Новый приход"
    End If
End Sub

Private Sub Form_AfterInsert()
    If Nz(Me.OpenArgs, "") = "GSO_NEW" Then Me.AllowAdditions = False
End Sub
