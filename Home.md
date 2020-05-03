Sub createSQL()

    Call cleanSQL
    
    Dim srcSheet As Worksheet
    Set srcSheet = ActiveSheet
    
    Dim keyList As Worksheet
    Set keyList = Worksheets("key")
        
    Dim indexList As Worksheet
    Set indexList = Worksheets("index")
        
    Dim schemaName As Range
    Set schemaName = srcSheet.Range("C3")
    
    Dim tableName As Range
    Set tableName = srcSheet.Range("C5")
    
    Dim startSql As String
    Dim endSql As String
    Dim itemSql As String
    Dim j As Integer
    Dim k As Integer
    j = 8
    k = 15
    
    startSql = "SELECT * FROM  " & schemaName.Value & tableName.Value & " WHERE "
    endSql = "WITH UR;"

    For i = 3 To indexList.Cells(Rows.Count, 3).End(xlUp).Row
    Dim allName As String
    Dim allSql As String
        If indexList.Cells(i, 3).Value = tableName Then
            allName = indexList.Cells(i, 5).Value
            If indexList.Cells(i, 4).Value = "key" Then
                srcSheet.Cells(j, 3).Value = indexList.Cells(i, 5).Value
                allSql = startSql & indexList.Cells(i, 6).Value & "= "
                
                srcSheet.Cells(j, 4).Value = allSql
                j = j + 1
            ElseIf indexList.Cells(i, 4).Value Like "index*" Then
                srcSheet.Cells(k, 3).Value = indexList.Cells(i, 5).Value
                allSql = startSql & indexList.Cells(i, 6).Value & "= " & endSql
                srcSheet.Cells(k, 4).Value = allSql
                k = k + 1
            End If
        End If
    
    Next i
    
    Dim j As Integer
    Dim k As Integer
    j = 8
    k = 15
    For m = 3 To indexList.Cells(Rows.Count, 3).End(xlUp).Row
    Dim allSql As String
        If indexList.Cells(i, 3).Value = tableName Then
            If indexList.Cells(i, 4).Value = "key" Then
                srcSheet.Cells(j, 3).Value = indexList.Cells(i, 5).Value
                allSql = startSql & indexList.Cells(i, 6).Value & "= " & endSql
                srcSheet.Cells(j, 4).Value = allSql
                j = j + 1
            ElseIf indexList.Cells(i, 4).Value Like "index*" Then
                srcSheet.Cells(k, 3).Value = indexList.Cells(i, 5).Value
                allSql = startSql & indexList.Cells(i, 6).Value & "= " & endSql
                srcSheet.Cells(k, 4).Value = allSql
                k = k + 1
            End If
        End If
    
    Next i


End Sub

Sub cleanSQL()

    Dim srcSheet As Worksheet
    Set srcSheet = ActiveSheet
    srcSheet.Range("C8:D12").Clear
    srcSheet.Range("C15:D24").Clear

End Sub

