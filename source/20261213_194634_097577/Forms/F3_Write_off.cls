Option Compare Database
Option Explicit

'=== разбор OpenArgs вида "pid=123;gid=77;rest=5" ===
Private Function GetArg(ByVal args As String, ByVal key As String, _
                        Optional ByVal defaultValue As String = "") As String
    Dim parts() As String
    Dim i As Long
    Dim kv() As String

    parts = Split(args, ";")
    For i = LBound(parts) To UBound(parts)
        kv = Split(parts(i), "=")
        If UBound(kv) = 1 Then
            If LCase$(Trim$(kv(0))) = LCase$(key) Then
                GetArg = Trim$(kv(1))
                Exit Function
            End If
        End If
    Next i

    GetArg = defaultValue
End Function


Private Sub Form_Open(Cancel As Integer)
    Dim args As String
    Dim pid As Long
    Dim gid As Long
    Dim rest As Double

    args = Nz(Me.OpenArgs, "")

    If args <> "" Then
        pid = CLng(GetArg(args, "pid", "0"))
        gid = CLng(GetArg(args, "gid", "0"))
        rest = Val(GetArg(args, "rest", "0"))
    End If

    If pid = 0 Or gid = 0 Then
        MsgBox "Не удалось получить параметры партии для списания.", _
               vbExclamation, "Ошибка открытия формы"
        Cancel = True
        Exit Sub
    End If

    Me!txtPartyId = pid
    Me!txtGsoId = gid
    Me!txtRest = rest

    ' Подтянем реквизиты партии и ГСО для информации
    Me!txtParty = Nz(DLookup("Номер_партии", "[5_Партии СО]", "ID=" & pid), "")
    Me!txtDateRelease = Nz(DLookup("Дата_выпуска", "[5_Партии СО]", "ID=" & pid), Null)
    Me!txtGso = Nz(DLookup("[Номер ГСО]", "[4_Номера и наименования СО]", "ID=" & gid), "")

    Me!txtDate = Date
End Sub


Private Sub cmdCancel_Click()
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub


Private Sub cmdOK_Click()

    On Error GoTo ErrHandler
    Dim pid As Long      ' id_партии
    Dim gid As Long      ' id_gso
    Dim q As Double      ' количество к списанию
    Dim rest As Double
    Dim db As DAO.Database
    Dim rsHead As DAO.Recordset
    Dim rsLine As DAO.Recordset
    Dim moveId As Long

    pid = Nz(Me!txtPartyId, 0)
    gid = Nz(Me!txtGsoId, 0)
    q = Nz(Me!txtQty, 0)
    rest = Nz(Me!txtRest, 0)

    If pid = 0 Or gid = 0 Then
        MsgBox "Внутренняя ошибка: не определён id партии или id ГСО.", _
               vbExclamation, "Списание"
        Exit Sub
    End If

    If q <= 0 Then
        MsgBox "Укажите положительное количество для списания.", _
               vbExclamation, "Неверное количество"
        Exit Sub
    End If

    If q > rest Then
        MsgBox "Нельзя списать больше, чем текущий остаток (" & rest & ").", _
               vbExclamation, "Неверное количество"
        Exit Sub
    End If

    If IsNull(Me!cboVidRash) Then
        MsgBox "Выберите вид расхода.", vbExclamation, "Списание"
        Exit Sub
    End If

    Set db = CurrentDb

    '=== 1) создаём шапку движения в 10_Движение_Шапка ===
    Set rsHead = db.OpenRecordset("10_Движение_Шапка", dbOpenDynaset, dbAppendOnly)

    rsHead.AddNew
    rsHead!Дата = Nz(Me!txtDate, Date)
    rsHead!Вид_операции = "Расход"            ' Приход/Расход хранятся в этом поле
    rsHead!id_вида_расхода = Me!cboVidRash    ' справочник 8_Виды расхода
    rsHead!Комментарий = Nz(Me!txtComment, "")
    rsHead!Дата_внесения_записи = Now()
    ' id_поставщика для списания — можно оставить Null
    rsHead.Update

    rsHead.Bookmark = rsHead.LastModified
    moveId = rsHead!ID
    rsHead.Close
    Set rsHead = Nothing

    '=== 2) создаём строку движения в 11_Движение_Строки ===
    Set rsLine = db.OpenRecordset("11_Движение_Строки", dbOpenDynaset, dbAppendOnly)

    rsLine.AddNew
    rsLine!id_движения = moveId                 ' FK на 10_Движение_Шапка.ID
    rsLine!id_партии = pid                      ' FK на 5_Партии СО.ID
    rsLine!id_gso = gid                         ' FK на 4_Номера и наименования СО.ID
    rsLine!Количество = q                       ' знак учитывается видом операции, поэтому положительное q
    rsLine!Комментарии = Nz(Me!txtComment, "")  ' если есть поле Комментарии в строках
    rsLine.Update

    rsLine.Close
    Set rsLine = Nothing
    Set db = Nothing

    MsgBox "Списание выполнено.", vbInformation, "Списание партии"
    DoCmd.Close acForm, Me.Name, acSaveNo
    Exit Sub

ErrHandler:
    MsgBox "Ошибка при сохранении шапки/строки движения:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbCritical, "cmdOK_Click"
End Sub
