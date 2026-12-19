Option Compare Database
Option Explicit

Private Sub cmdShowAH_Click()

    If IsNull(Me!id_партии) Then
        MsgBox "Не указан ID партии ГСО для этой строки.", vbExclamation
        Exit Sub
    End If

    DoCmd.OpenForm _
        FormName:="F1_2_AH_AZ", _
        View:=acNormal, _
        WhereCondition:="val_party_id = " & Me!id_партии, _
        WindowMode:=acDialog    ' <-- делает её модальной и «поверх всего»
End Sub


Private Sub cmdWriteOff_Click()
    Dim pid As Long
    Dim gid As Long
    Dim rest As Double
    Dim args As String

    pid = Nz(Me!id_партии, 0)
    gid = Nz(Me!id_gso, 0)
    rest = Nz(Me!Остаток, 0)  ' поле Остаток приходит из запросов F2_Gso_Quantity/F2_2_GSO_List

    If pid = 0 Or gid = 0 Then
        MsgBox "Не указан id партии или id ГСО.", vbExclamation, "Списание невозможно"
        Exit Sub
    End If

    If rest <= 0 Then
        MsgBox "Остаток по этой партии равен 0. Списывать нечего.", _
               vbInformation, "Списание не требуется"
        Exit Sub
    End If

    ' Сформируем OpenArgs: pid=...;gid=...;rest=...
    args = "pid=" & pid & ";gid=" & gid & ";rest=" & rest

    DoCmd.OpenForm "F3_Write_off", _
                   View:=acNormal, _
                   WindowMode:=acDialog, _
                   OpenArgs:=args

    ' после закрытия формы списания обновим список остатков
    Me.Requery
End Sub


Private Sub cmdArrivals_Click()

    Dim pid As Long
    Dim sWhere As String

    ' Берём id партии из текущей строки подформы
    pid = Nz(Me!id_партии, 0)

    If pid = 0 Then
        MsgBox "Не указан ID партии ГСО для этой строки.", _
               vbExclamation, "Приходы не найдены"
        Exit Sub
    End If

    ' Базовый фильтр по партии
    sWhere = "id_партии = " & pid

    ' Открываем форму приходов по выбранной партии
    DoCmd.OpenForm _
        "F4_GSO_Arrivals", _
        acNormal, _
        , _
        sWhere, _
        , _
        acDialog, _
        sWhere          ' OpenArgs = тот же фильтр

End Sub
