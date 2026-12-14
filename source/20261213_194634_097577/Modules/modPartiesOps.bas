'=== modPartiesOps ===
Option Compare Database
Option Explicit

' Возвращает ID партии или 0, если не найдена
Public Function GetPartyId(ByVal gsoId As Long, ByVal partyNo As String, ByVal prodDate As Date) As Long
    Dim q As DAO.QueryDef, rs As DAO.Recordset, sql As String
    sql = _
        "PARAMETERS p_g LONG, p_no TEXT(255), p_dt DATETIME;" & _
        "SELECT TOP 1 P.ID " & _
        "FROM [5_Партии СО] AS P " & _
        "WHERE P.id_gso=p_g " & _
        "  AND P.Номер_партии=p_no " & _
        "  AND P.Дата_выпуска>=DateValue(p_dt) " & _
        "  AND P.Дата_выпуска<DateAdd('d',1,DateValue(p_dt));"

    Set q = CurrentDb.CreateQueryDef("", sql)
    q!p_g = gsoId
    q!p_no = Nz(partyNo, "")
    q!p_dt = prodDate

    Set rs = q.OpenRecordset(dbOpenSnapshot)
    GetPartyId = IIf(rs.EOF, 0, rs!ID)
    rs.Close
    Set rs = Nothing: Set q = Nothing
End Function

' Гарантирует существование партии: вернёт существующую или создаст новую
Public Function EnsurePartyId( _
    ByVal gsoId As Long, _
    ByVal partyNo As String, _
    ByVal prodDate As Date, _
    Optional ByVal shelfLifeMonths As Variant _
) As Long
    Dim pid As Long, sql As String

    pid = GetPartyId(gsoId, partyNo, prodDate)
    If pid <> 0 Then
        EnsurePartyId = pid
        Exit Function
    End If

    On Error GoTo dupe
    sql = "INSERT INTO [5_Партии СО] (id_gso, Номер_партии, Дата_выпуска, [Срок годности, мес]) VALUES (" & _
          gsoId & ", " & QuoteSQL(partyNo) & ", #" & Format(prodDate, "yyyy-mm-dd") & "#, " & SqlNumberOrNull(shelfLifeMonths) & ");"
    CurrentDb.Execute sql, dbFailOnError

    EnsurePartyId = GetPartyId(gsoId, partyNo, prodDate)
    Exit Function

dupe:
    ' На случай гонки/уникального индекса
    If Err.Number = 3022 Then
        EnsurePartyId = GetPartyId(gsoId, partyNo, prodDate)
        Err.Clear
    Else
        Err.Raise Err.Number, Err.Source, Err.Description
    End If
End Function

Private Function QuoteSQL(ByVal s As String) As String
    QuoteSQL = "'" & Replace(Nz(s, ""), "'", "''") & "'"
End Function

Private Function SqlNumberOrNull(v As Variant) As String
    If IsNull(v) Or v = "" Then
        SqlNumberOrNull = "Null"
    ElseIf IsNumeric(v) Then
        SqlNumberOrNull = CStr(CLng(v))
    Else
        SqlNumberOrNull = "Null"
    End If
End Function
