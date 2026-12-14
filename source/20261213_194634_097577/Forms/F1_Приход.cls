Option Compare Database
Option Explicit

Private mIsEditingArrival As Boolean    ' флажок режима редактирования


Private Sub Form_Current()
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


'Публичная процедура, которая найдёт нужную партию в подформе движений.
Public Sub ShowParty(ByVal partyId As Long)
    Dim vMoveId As Variant
    Dim rsHead As DAO.Recordset
    Dim frmLines As Form
    Dim rsLines As DAO.Recordset

    ' 1) Находим ДВИЖЕНИЕ (шапку) по партии в таблице строк 11_Движение_Строки
    '    id_движения в 11_Движение_Строки ссылается на 10_Движение_Шапка.ID
    vMoveId = DLookup("id_движения", "11_Движение_Строки", "id_партии=" & partyId)

    If IsNull(vMoveId) Then
        MsgBox "Для партии ID=" & partyId & " нет ни одной строки в движениях.", _
               vbInformation, "Партия не используется в приходах/расходах"
        Exit Sub
    End If

    ' 2) Переходим на нужную шапку движения в форме F1_Приход
    Set rsHead = Me.RecordsetClone
    rsHead.FindFirst "ID=" & CLng(vMoveId)   ' ID — PK таблицы 10_Движение_Шапка

    If rsHead.NoMatch Then
        MsgBox "Шапка движения с ID=" & vMoveId & " не найдена в текущей выборке формы.", _
               vbInformation, "Шапка не найдена"
        rsHead.Close
        Set rsHead = Nothing
        Exit Sub
    End If

    ' Устанавливаем форму на найденную запись шапки
    Me.Bookmark = rsHead.Bookmark
    rsHead.Close
    Set rsHead = Nothing

    ' 3) Теперь в подформе F1_MovementLines_Edit ищем строку с нужной партией
    On Error Resume Next
    Set frmLines = Me.[F1_MovementLines_Edit подчиненная форма].Form
    On Error GoTo 0

    If frmLines Is Nothing Then
        MsgBox "Не удалось получить доступ к подформе F1_MovementLines_Edit.", _
               vbExclamation, "ShowParty"
        Exit Sub
    End If

    ' Обновляем подформу после смены шапки
    frmLines.Requery

    Set rsLines = frmLines.RecordsetClone
    rsLines.FindFirst "id_партии=" & partyId

    If rsLines.NoMatch Then
        MsgBox "В строках выбранного движения запись с партией ID=" & partyId & _
               " не найдена.", vbInformation, "Строка не найдена"
    Else
        frmLines.Bookmark = rsLines.Bookmark
    End If

    rsLines.Close
    Set rsLines = Nothing
    Set frmLines = Nothing
End Sub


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

    'Чтобы форма всегда начиналась в заблокированном состоянии
    mIsEditingArrival = False

    Me!Дата.Locked = True
    Me!Вид_операции.Locked = True
    Me!id_поставщика.Locked = True
    Me!Документ.Locked = True
    Me!Комментарий.Locked = True

    Me.AllowEdits = False

    Me!cmdEditArrival.Caption = "Редактировать приход"

    ' ===== ДОБАВЛЕННЫЙ БЛОК =====
    ' Если форму открыли с параметром (из F4_GSO_Arrivals и т.п.),
    ' в OpenArgs лежит ID партии – позиционируемся на неё
    If Len(Nz(Me.OpenArgs, "")) > 0 Then
        Dim pid As Long
        pid = CLng(Me.OpenArgs)
        ShowParty pid
    End If
    ' ============================
End Sub
