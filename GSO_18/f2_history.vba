Private Sub cmdPartyHistory18_Click()
    On Error GoTo Failed
    Dim rows As DAO.Recordset, pid As Long, gid As Long
    Set rows = Me!sfmList.Form.Recordset
    If rows.BOF Or rows.EOF Then GoTo NoParty
    pid = Nz(rows.Fields("id_партии").Value, 0)
    gid = Nz(rows.Fields("id_gso").Value, 0)
    Set rows = Nothing
    If pid <= 0 Or gid <= 0 Then GoTo NoParty
    DoCmd.OpenForm FormName:="F6_Party_History", View:=acNormal, _
                   WindowMode:=acDialog, OpenArgs:=CStr(pid) & ":" & CStr(gid)
    Exit Sub
NoParty:
    MsgBox "Выберите строку партии в списке ГСО. Для партий с нулевым остатком очистите «Количество от».", _
           vbInformation, "История партии"
    Exit Sub
Failed:
    If Err.Number <> 2501 Then MsgBox "Не удалось открыть историю: " & Err.Description, vbExclamation, "История партии"
End Sub
