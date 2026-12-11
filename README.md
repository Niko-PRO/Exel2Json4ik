Sub ExportSapDataToJSON()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    Dim headerRow As Long
    headerRow = 0
    
    ' 1. Ищем строку с заголовками (где есть "Время отбора")
    Dim r As Long, c As Long
    For r = 1 To 25
        For c = 1 To 40
            If InStr(1, CleanText(ws.Cells(r, c).Text), "время отбора", vbTextCompare) > 0 Then
                headerRow = r
                Exit For
            End If
        Next c
        If headerRow > 0 Then Exit For
    Next r
    
    If headerRow = 0 Then
        MsgBox "Не найдена шапка таблицы (столбец 'Время отбора').", vbExclamation
        Exit Sub
    End If
    
    ' 2. Определяем номера столбцов
    Dim colTime As Long, colBrix As Long, colBrixCorr As Long, colAcid As Long
    Dim colPH As Long, colOxy As Long, colColorCN As Long
    Dim colColorL As Long, colColorA As Long, colColorB As Long
    Dim colW1 As Long, colW2 As Long, colArb As Long
    Dim colPeroxDate As Long, colPeroxTime As Long, colPeroxConc As Long
    
    Dim hText As String
    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    
    For c = 1 To lastCol
        hText = LCase(CleanText(ws.Cells(headerRow, c).Text))
        
        If InStr(hText, "время отбора") > 0 And colTime = 0 Then
            colTime = c
        ElseIf InStr(hText, "brix") > 0 And (InStr(hText, "скор") > 0 Or InStr(hText, "кор") > 0) Then
            colBrixCorr = c
        ElseIf InStr(hText, "brix") > 0 And colBrix = 0 Then
            colBrix = c
        ElseIf InStr(hText, "кисл") > 0 And InStr(hText, "кислород") = 0 Then
            colAcid = c
        ElseIf hText = "ph" Or InStr(hText, "рн") > 0 Then
            colPH = c
        ElseIf InStr(hText, "кислород") > 0 Then
            colOxy = c
        ElseIf InStr(hText, "цвет") > 0 Then
            colColorCN = c
        ElseIf InStr(hText, "color l") > 0 Then
            colColorL = c
        ElseIf InStr(hText, "color a") > 0 Then
            colColorA = c
        ElseIf InStr(hText, "color b") > 0 Then
            colColorB = c
        ElseIf InStr(hText, "вес 1") > 0 Then
            colW1 = c
        ElseIf InStr(hText, "вес 2") > 0 Then
            colW2 = c
        ElseIf InStr(hText, "арбитраж") > 0 Then
            colArb = c
        ElseIf hText = "дата" Then
            colPeroxDate = c
        ElseIf hText = "время" And colTime > 0 Then
            colPeroxTime = c
        ElseIf InStr(hText, "концент") > 0 Or InStr(hText, "h2o2") > 0 Then
            colPeroxConc = c
        End If
    Next c
    
    ' 3. Собираем пробы (samples)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, colTime).End(xlUp).Row
    
    Dim samplesJson As String
    samplesJson = ""
    Dim tVal As String, tLower As String
    
    For r = headerRow + 1 To lastRow
        tVal = CleanText(ws.Cells(r, colTime).Text)
        tLower = LCase(tVal)
        
        ' Игнорируем пустые строки и варианты у/б
        If tVal <> "" And InStr(tLower, "у/б") = 0 And InStr(tLower, "у.б") = 0 And tLower <> "уб" Then
            If samplesJson <> "" Then samplesJson = samplesJson & "," & vbCrLf
            
            samplesJson = samplesJson & "    {" & vbCrLf
            samplesJson = samplesJson & "      ""time"": """ & tVal & """," & vbCrLf
            samplesJson = samplesJson & "      ""brix"": " & FormatJsonNum(ws, r, colBrix) & "," & vbCrLf
            samplesJson = samplesJson & "      ""brix_corr"": " & FormatJsonNum(ws, r, colBrixCorr) & "," & vbCrLf
            samplesJson = samplesJson & "      ""acidity"": " & FormatJsonNum(ws, r, colAcid) & "," & vbCrLf
            samplesJson = samplesJson & "      ""ph"": " & FormatJsonNum(ws, r, colPH) & "," & vbCrLf
            samplesJson = samplesJson & "      ""oxygen"": " & FormatJsonNum(ws, r, colOxy) & "," & vbCrLf
            samplesJson = samplesJson & "      ""color_cn"": " & FormatJsonNum(ws, r, colColorCN) & "," & vbCrLf
            samplesJson = samplesJson & "      ""color_l"": " & FormatJsonNum(ws, r, colColorL) & "," & vbCrLf
            samplesJson = samplesJson & "      ""color_a"": " & FormatJsonNum(ws, r, colColorA) & "," & vbCrLf
            samplesJson = samplesJson & "      ""color_b"": " & FormatJsonNum(ws, r, colColorB) & "," & vbCrLf
            samplesJson = samplesJson & "      ""weight_1"": " & FormatJsonNum(ws, r, colW1) & "," & vbCrLf
            samplesJson = samplesJson & "      ""weight_2"": " & FormatJsonNum(ws, r, colW2) & "," & vbCrLf
            
            Dim isArb As String
            isArb = "false"
            If colArb > 0 Then
                If InStr(1, ws.Cells(r, colArb).Text, "отобран", vbTextCompare) > 0 Then isArb = "true"
            End If
            samplesJson = samplesJson & "      ""arbitration_sample"": " & isArb & vbCrLf
            samplesJson = samplesJson & "    }"
        End If
    Next r
    
    ' 4. Собираем перекись (peroxide)
    Dim peroxideJson As String
    peroxideJson = ""
    
    If colPeroxTime > 0 And colPeroxConc > 0 Then
        Dim lastPeroxRow As Long
        lastPeroxRow = ws.Cells(ws.Rows.Count, colPeroxTime).End(xlUp).Row
        
        For r = headerRow + 1 To lastPeroxRow
            Dim pTime As String, pDate As String, pConc As String
            pTime = CleanText(ws.Cells(r, colPeroxTime).Text)
            pConc = FormatJsonNum(ws, r, colPeroxConc)
            
            If pTime <> "" And pConc <> "null" Then
                pDate = ""
                If colPeroxDate > 0 Then pDate = CleanText(ws.Cells(r, colPeroxDate).Text)
                
                If peroxideJson <> "" Then peroxideJson = peroxideJson & "," & vbCrLf
                peroxideJson = peroxideJson & "    {" & vbCrLf
                peroxideJson = peroxideJson & "      ""date"": """ & pDate & """," & vbCrLf
                peroxideJson = peroxideJson & "      ""time"": """ & pTime & """," & vbCrLf
                peroxideJson = peroxideJson & "      ""concentration"": " & pConc & vbCrLf
                peroxideJson = peroxideJson & "    }"
            End If
        Next r
    End If
    
    ' 5. Формируем итоговый JSON и сохраняем в UTF-8
    Dim finalJson As String
    finalJson = "{" & vbCrLf & _
                "  ""samples"": [" & vbCrLf & samplesJson & vbCrLf & "  ]," & vbCrLf & _
                "  ""peroxide"": [" & vbCrLf & peroxideJson & vbCrLf & "  ]" & vbCrLf & _
                "}"
                
    Dim filePath As String
    filePath = Environ("USERPROFILE") & "\Documents\sap_data.json"
    
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText finalJson
    stream.SaveToFile filePath, 2
    stream.Close
    
    MsgBox "Готово! Файл сохранён:" & vbCrLf & filePath, vbInformation
End Sub

' Убирает переносы строк и лишние пробелы
Private Function CleanText(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    CleanText = Trim(Application.WorksheetFunction.Trim(s))
End Function

' Преобразует число для JSON (запятая -> точка, прочерки и пустоты -> null)
Private Function FormatJsonNum(ws As Worksheet, r As Long, c As Long) As String
    If c = 0 Then
        FormatJsonNum = "null"
        Exit Function
    End If
    Dim val As String
    val = CleanText(ws.Cells(r, c).Text)
    If val = "" Or val = "-" Or val = "—" Then
        FormatJsonNum = "null"
    Else
        val = Replace(val, ",", ".")
        val = Replace(val, " ", "")
        If IsNumeric(val) Then
            FormatJsonNum = val
        Else
            FormatJsonNum = "null"
        End If
    End If
End Function

2.06
2.1
2.09
2.07
2.09
2.12
2.05
2.09
2.04
2.13
2.06
2.09
2.02
2.02
2.13
2.07
2.11
2.05
2.09
2.08
2.13
2.09
2.15
2.11
2.05
2.09
2.18
2.09
2.09
2.05
2.05
2.08
2.08
2.07
2.08
2.06
2.15
2.05
2.13
2.16
2.09
2.09
2.18
2.07
2.16
2.09
2.17
2.08
2.08

