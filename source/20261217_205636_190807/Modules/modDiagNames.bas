Option Compare Database
Option Explicit

' === Таблицы / поля, которые у тебя были в рабочем варианте ===
Private Const TBL_GSO As String = "[4_Номера и наименования СО]"
Private Const TBL_PART As String = "[5_Партии СО]"
' Отображаемые поля партии
Private Const FLD_PART_NUM As String = "Номер_партии"
Private Const FLD_PART_DATE As String = "Дата_выпуска"
Private Const FLD_PART_SROK As String = "Срок годности, мес"

' Элементы формы (как у тебя было)
Private Const CTL_ID_GSO         As String = "id_gso"
Private Const CTL_NUM             As String = "txtНомерПартии"
Private Const CTL_DATE            As String = "txtДатаВыпуска"
Private Const CTL_SROK            As String = "txtSrokGodn"
Private Const CTL_KOL             As String = "Количество"
Private Const CTL_LOCK_NUM        As String = "Номер_партии"
Private Const CTL_LOCK_DATE       As String = "Дата_выпуска"
Private Const CTL_LOCK_SROK       As String = "Срок годности, мес"

Public Sub VerifyAccessNames()
    Dim s As String
    s = "=== Проверка имён / схемы ===" & vbCrLf

    ' Таблицы
    s = s & "Таблица 4 (GSO)    : " & ExistsTableMsg(TBL_GSO) & vbCrLf
    s = s & "Таблица 5 (Партии) : " & ExistsTableMsg(TBL_PART) & vbCrLf

    ' PK таблиц (ищем автоматически — не важно, как они назывались)
    s = s & "PK в таблице 4     : " & Nz(GetPrimaryKeyField(TBL_GSO), "<не найден>") & vbCrLf
    s = s & "PK в таблице 5     : " & Nz(GetPrimaryKeyField(TBL_PART), "<не найден>") & vbCrLf

    ' Поля партии (отображаемые)
    s = s & "Поле партии №      : " & FieldInTableMsg(TBL_PART, FLD_PART_NUM) & vbCrLf
    s = s & "Поле партии Дата   : " & FieldInTableMsg(TBL_PART, FLD_PART_DATE) & vbCrLf
    s = s & "Поле партии Срок   : " & FieldInTableMsg(TBL_PART, FLD_PART_SROK) & vbCrLf

    ' Активная подформа
    Dim f As Form
    On Error Resume Next
    Set f = Screen.ActiveForm
    On Error GoTo 0
    If f Is Nothing Then
        s = s & vbCrLf & "ОТМЕТКА: Активная форма не найдена (открой подформу в режиме формы)!"
        Debug.Print s
        MsgBox s, vbInformation
        Exit Sub
    End If

    s = s & vbCrLf & "=== Текущая форма: " & f.Name & " ===" & vbCrLf
    s = s & "Контрол 'Количество'     : " & ControlExistsMsg(f, CTL_KOL) & vbCrLf
    s = s & "Контрол id_gso           : " & ControlExistsMsg(f, CTL_ID_GSO) & " (если Нет — возьмём из Parent)" & vbCrLf
    s = s & "Контрол txtНомерПартии   : " & ControlExistsMsg(f, CTL_NUM) & vbCrLf
    s = s & "Контрол txtДатаВыпуска   : " & ControlExistsMsg(f, CTL_DATE) & vbCrLf
    s = s & "Контрол txtSrokGodn      : " & ControlExistsMsg(f, CTL_SROK) & vbCrLf
    s = s & "Заблок. 'Номер_партии'   : " & ControlExistsMsg(f, CTL_LOCK_NUM) & vbCrLf
    s = s & "Заблок. 'Дата_выпуска'   : " & ControlExistsMsg(f, CTL_LOCK_DATE) & vbCrLf
    s = s & "Заблок. 'Срок годн., мес': " & ControlExistsMsg(f, CTL_LOCK_SROK) & vbCrLf

    ' Поиск FK поля в источнике данных подформы (на 5-ю таблицу)
    Dim fk As String
    fk = GuessBatchFkName(f)
    s = s & "Предполагаемый FK (11>5): " & IIf(Len(fk) > 0, fk, "<не найден — добавь привязанное поле с FK>") & vbCrLf

    Debug.Print s
    MsgBox s, vbInformation
End Sub

' === helpers ===

Private Function ExistsTableMsg(tbl As String) As String
    ExistsTableMsg = IIf(ExistsTable(tbl), "OK", "НЕТ")
End Function

Private Function FieldInTableMsg(tbl As String, fld As String) As String
    FieldInTableMsg = IIf(ExistsField(tbl, fld), "OK", "НЕТ")
End Function

Private Function ControlExistsMsg(f As Form, nm As String) As String
    ControlExistsMsg = IIf(HasControl(f, nm), "OK", "НЕТ")
End Function

Public Function ExistsTable(tbl As String) As Boolean
    Dim t As DAO.TableDef
    On Error Resume Next
    Set t = CurrentDb.TableDefs(tbl)
    ExistsTable = (Err.Number = 0)
    Set t = Nothing: Err.Clear
End Function

Public Function ExistsField(tbl As String, fld As String) As Boolean
    On Error Resume Next
    ExistsField = (CurrentDb.TableDefs(tbl).Fields(fld).Name = fld)
    Err.Clear
End Function

Public Function HasControl(f As Form, nm As String) As Boolean
    Dim c As Control
    On Error Resume Next
    Set c = f.Controls(nm)
    HasControl = (Err.Number = 0)
    Set c = Nothing: Err.Clear
End Function

Public Function GetPrimaryKeyField(tbl As String) As String
    On Error GoTo EH
    Dim t As DAO.TableDef, idx As DAO.Index, i As Integer
    Set t = CurrentDb.TableDefs(tbl)
    For Each idx In t.Indexes
        If idx.Primary Then
            If idx.Fields.Count > 0 Then
                GetPrimaryKeyField = idx.Fields(0).Name
                Exit Function
            End If
        End If
    Next
EH:
End Function

' Пытается найти в источнике подформы поле-FK на таблицу 5:
' 1) по очевидным именам
' 2) по привязанному контролу, который содержит "Партия" в имени/источнике
Public Function GuessBatchFkName(f As Form) As String
    Dim candidates As Variant, nm As Variant, rsf As DAO.Recordset
    candidates = Array("ПартияID", "id_партии", "id_party", "Партия_Id", "Партия СО Id", "id_Партии", "id_Партия")

    On Error Resume Next
    Set rsf = f.RecordsetClone
    On Error GoTo 0
    If rsf Is Nothing Then Exit Function

    ' 1) по списку самых частых имён
    For Each nm In candidates
        If FieldExistsInRecordset(rsf, CStr(nm)) Then
            GuessBatchFkName = CStr(nm): Exit Function
        End If
    Next

    ' 2) по контролам
    Dim c As Control
    For Each c In f.Controls
        If TypeOf c Is TextBox Then
            If InStr(1, c.Name, "Парт", vbTextCompare) > 0 Or InStr(1, Nz(c.ControlSource, ""), "Парт", vbTextCompare) > 0 Then
                If FieldExistsInRecordset(rsf, c.ControlSource) Then
                    GuessBatchFkName = c.ControlSource: Exit Function
                End If
            End If
        End If
    Next
End Function

Private Function FieldExistsInRecordset(rs As DAO.Recordset, fld As String) As Boolean
    Dim i As Integer
    On Error Resume Next
    For i = 0 To rs.Fields.Count - 1
        If rs.Fields(i).Name = fld Then FieldExistsInRecordset = True: Exit Function
    Next
End Function
