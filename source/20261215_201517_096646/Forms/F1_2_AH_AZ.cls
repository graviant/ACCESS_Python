Option Compare Database
Option Explicit

' флаг: сейчас редактируем АттестЗначение или нет
Private mIsEditingAZ As Boolean


'Общая процедура блокировки поля
Private Sub Lock_AZ_Field()
    On Error Resume Next
    Me!АттестЗначение.Locked = True
End Sub


Private Sub Form_Load()
    ' стартовое состояние: поле заблокировано, режим редактирования = False
    Lock_AZ_Field
    mIsEditingAZ = False
    On Error Resume Next
    Me!Edit_AZ.Caption = "Редактировать"
    On Error GoTo 0
End Sub


Private Sub Form_Current()
    ' при переходе на другую строку тоже возвращаемся в "заблокированное" состояние
    Lock_AZ_Field
    mIsEditingAZ = False
    On Error Resume Next
    Me!Edit_AZ.Caption = "Редактировать"
    On Error GoTo 0
End Sub


Private Sub Form_Dirty(Cancel As Integer)
    If Nz(Me!val_id_gso, 0) = 0 Then
        Me![val_id_gso] = Nz(Me.Parent.Controls("F1_MovementLines_Edit подчиненная форма").Form.Recordset.Fields("id_gso").Value, 0)
    End If
    
    ' 1) подставим партию из главной формы (если вдруг не проставилось линком)
    If Nz(Me![val_party_id], 0) = 0 Then
        Me![val_party_id] = Me.[id_партии]
    End If

    ' 2) подставим id аттест. характеристики из вычисляемого alias в запросе подформы
    If Nz(Me![val_char_id], 0) = 0 Then
        Me![val_char_id] = Me![id_аттест_хар]
    End If
End Sub


'Процедура разблокировки/сохранения по одной и той же кнопке
Private Sub Edit_AZ_Click()

    If Not mIsEditingAZ Then
        ' === ВХОД В РЕЖИМ РЕДАКТИРОВАНИЯ ===
        mIsEditingAZ = True

        Me.AllowEdits = True
        Me!АттестЗначение.Locked = False

        On Error Resume Next
        Me!Edit_AZ.Caption = "Сохранить"
        On Error GoTo 0

        Me!АттестЗначение.SetFocus
    Else
        ' === ВЫХОД: СОХРАНЯЕМ И БЛОКИРУЕМ ===
        If Me.Dirty Then
            ' сохраняем запись формы
            Me.Dirty = False
            ' альтернатива:
            ' DoCmd.RunCommand acCmdSaveRecord
        End If

        Lock_AZ_Field
        mIsEditingAZ = False

        On Error Resume Next
        Me!Edit_AZ.Caption = "Редактировать"
        On Error GoTo 0
    End If

End Sub


'Блок после обновления/сохранения записи
Private Sub Form_AfterUpdate()
    Lock_AZ_Field
    mIsEditingAZ = False
    On Error Resume Next
    Me!Edit_AZ.Caption = "Редактировать"
    On Error GoTo 0
End Sub


'Блок после закрытия формы
Private Sub Form_Close()
    Lock_AZ_Field
End Sub
