Option Explicit

' ==========================================
' 模組名稱：Realtek 庫存檢查工具 (VSR 背景直連版 - HTML Table)
' 版本狀態：將異常明細改為完整 HTML 表格呈現 (含標題列)
' 更新日期：2026/07/01
'
' 功能：
' 1. 掃描 Shipping Notice-Realtek 資料夾
' 2. 檢查附件 Excel / CSV 的 Date Code 是否超過一年
' 3. 將異常明細整理為 HTML 表格
' 4. 根據 Excel「部門」欄位產生信件開頭
'
' 部門 Dear 對照：
' CN -> Dear Ivy, Katrina,
' CM -> Dear Irene,
' MM -> Dear Penny, Aries,
' PC -> Dear Serena,
' SI -> Dear Serena,
' ==========================================

' 設定異常通知收件人
Private Const ALERT_RECEIVER As String = "zolandli@gmitec.com;B2110@gmitec.com;B2200@gmitec.com;julialiao@gmitec.com;rebeccaliu@gmitec.com;stephenlai@gmitec.com;kikowang@gmitec.com;allenwang@gmitec.com"

' 指定檢查資料夾
Private Const TARGET_FOLDER_NAME As String = "Shipping Notice-Realtek"

' 範本固定欄位備援
Private Const FALLBACK_DEPT_COL As Long = 4       ' D 欄：部門
Private Const FALLBACK_DATECODE_COL As Long = 22 ' V 欄：Date Code

' === 功能 1：手動觸發 - 背景掃描指定資料夾 ===
Public Sub Manual_Scan_Realtek_Folder_Now()
    Dim objNS As Outlook.NameSpace
    Dim objInbox As Outlook.Folder
    Dim targetFolder As Outlook.Folder
    Dim items As Outlook.items
    Dim Item As Object
    Dim i As Integer
    Dim checkCount As Integer
    Dim limitDate As Date
    
    Set objNS = Application.GetNamespace("MAPI")
    Set objInbox = objNS.GetDefaultFolder(olFolderInbox)
    
    On Error Resume Next
    Set targetFolder = objInbox.Folders(TARGET_FOLDER_NAME)
    On Error GoTo 0
    
    If targetFolder Is Nothing Then
        MsgBox "錯誤：找不到 [" & TARGET_FOLDER_NAME & "] 資料夾！" & vbCrLf & _
               "請確認該資料夾位於 [收件匣] 的下一層。", vbCritical
        Exit Sub
    End If
    
    limitDate = DateAdd("d", -0, Date)
    
    Set items = targetFolder.items
    items.Sort "[ReceivedTime]", True
    
    checkCount = 0
    
    For i = 1 To items.Count
        Set Item = items(i)
        
        If Item.ReceivedTime < limitDate Then Exit For
        
        If Item.Class = olMail Then
            Call Check_Realtek_Auto(Item)
            checkCount = checkCount + 1
        End If
        
        DoEvents
    Next i
    
    Debug.Print "背景掃描完成。已檢查最近 " & checkCount & " 封信件。"
    
    Set Item = Nothing
    Set items = Nothing
    Set targetFolder = Nothing
    Set objInbox = Nothing
    Set objNS = Nothing
End Sub

' === 功能 2：自動檢查接口 ===
Public Sub Check_Realtek_Auto(Item As Object)
    If Not TypeOf Item Is Outlook.mailItem Then Exit Sub
    
    If (InStr(1, Item.Subject, "Realtek Shipping Notice", vbTextCompare) > 0) And _
       (InStr(1, Item.SenderEmailAddress, "REALTEK", vbTextCompare) > 0) And _
       (Item.Parent.Name = TARGET_FOLDER_NAME) Then
        
        Call Process_Mail_Logic(Item)
    End If
End Sub

' === 核心邏輯：處理單一信件 ===
Private Sub Process_Mail_Logic(msg As Outlook.mailItem)
    Dim att As Outlook.attachment
    Dim saveFolder As String
    Dim savePath As String
    Dim xlApp As Object
    Dim xlWb As Object
    Dim xlWs As Object
    
    Dim lastRow As Long
    Dim lastCol As Long
    Dim i As Long
    Dim c As Long
    
    Dim dateCode As String
    Dim cellValue As String
    Dim calcDateStr As String
    Dim dateCodeColIndex As Long
    Dim deptColIndex As Long
    Dim deptCode As String
    Dim greetingText As String
    Dim deptCodes As Object
    Dim isOldStock As Boolean
    
    Dim htmlTable As String
    Dim tableHeader As String
    Dim tableRows As String
    Dim rowStyle As String
    
    On Error GoTo ErrorHandler
    
    If msg.Attachments.Count > 0 Then
        saveFolder = Environ("Temp") & "\"
        
        For Each att In msg.Attachments
            If InStr(1, att.FileName, ".xls", vbTextCompare) > 0 Or _
               InStr(1, att.FileName, ".csv", vbTextCompare) > 0 Then
                
                isOldStock = False
                tableRows = ""
                tableHeader = ""
                htmlTable = ""
                greetingText = "Dears,"
                
                Set deptCodes = CreateObject("Scripting.Dictionary")
                deptCodes.CompareMode = vbTextCompare
                
                savePath = saveFolder & att.FileName
                att.SaveAsFile savePath
                
                Set xlApp = CreateObject("Excel.Application")
                xlApp.Visible = False
                Set xlWb = xlApp.Workbooks.Open(savePath, ReadOnly:=True)
                Set xlWs = xlWb.Sheets(1)
                
                dateCodeColIndex = FindHeaderColumn(xlWs, "Date Code")
                deptColIndex = FindHeaderColumn(xlWs, "部門")
                
                ' 如果欄位名稱找不到，使用 Realtek Shipping Notice 範本固定欄位備援
                If dateCodeColIndex = 0 Then dateCodeColIndex = FALLBACK_DATECODE_COL
                If deptColIndex = 0 Then deptColIndex = FALLBACK_DEPT_COL
                
                If dateCodeColIndex > 0 Then
                    lastRow = xlWs.Cells(xlWs.Rows.Count, dateCodeColIndex).End(-4162).Row ' xlUp
                    lastCol = xlWs.Cells(1, xlWs.Columns.Count).End(-4159).Column          ' xlToLeft
                    
                    tableHeader = "<tr style='background-color: #595959; color: white; font-weight: bold;'>"
                    
                    For c = 1 To lastCol
                        cellValue = HtmlEncode(Trim(CStr(xlWs.Cells(1, c).value)))
                        If cellValue = "" Then cellValue = "&nbsp;"
                        
                        tableHeader = tableHeader & "<td style='font-family: Noto Sans TC, Microsoft JhengHei, Arial, sans-serif; padding: 3px; border: 1px solid black; white-space: nowrap; vertical-align: middle; text-align: center;'>" & cellValue & "</td>"
                        
                    Next c
                    
                    tableHeader = tableHeader & "</tr>"
                    
                    For i = 2 To lastRow
                        dateCode = Trim(CStr(xlWs.Cells(i, dateCodeColIndex).value))
                        calcDateStr = ""
                        
                        If Len(dateCode) >= 3 Then
                            If IsDateCodeTooOld(dateCode, calcDateStr) Then
                                isOldStock = True
                                
                                If deptColIndex > 0 Then
                                    deptCode = Trim(CStr(xlWs.Cells(i, deptColIndex).value))
                                    
                                    If deptCode <> "" Then
                                        If Not deptCodes.Exists(UCase(deptCode)) Then
                                            deptCodes.Add UCase(deptCode), True
                                        End If
                                    End If
                                End If
                                
                                rowStyle = "background-color: #FFFFFF;"
                                tableRows = tableRows & "<tr style='" & rowStyle & "'>"
                                
                                For c = 1 To lastCol
                                    cellValue = HtmlEncode(Trim(CStr(xlWs.Cells(i, c).value)))
                                    If cellValue = "" Then cellValue = "&nbsp;"
                                    
                                    If c = dateCodeColIndex Then
                                        cellValue = "<span style='color: red; font-weight: bold;'>" & _
                                                    cellValue & " (" & HtmlEncode(calcDateStr) & ")</span>"
                                    End If
                                    
                                    tableRows = tableRows & "<td style='font-family: Noto Sans TC, Microsoft JhengHei, Arial, sans-serif; padding: 3px; border: 1px solid black; white-space: nowrap; vertical-align: middle;'>" & cellValue & "</td>"
                                Next c
                                
                                tableRows = tableRows & "</tr>"
                            End If
                        End If
                    Next i
                End If
                
                xlWb.Close False
                xlApp.Quit
                
                Set xlWs = Nothing
                Set xlWb = Nothing
                Set xlApp = Nothing
                
                If isOldStock Then
                    htmlTable = "<table style='border-collapse: collapse; border: 1px solid black; font-family: Noto Sans TC, Microsoft JhengHei, Arial, sans-serif; font-size: 9pt; width: auto;'>" & _
            tableHeader & tableRows & "</table>"
                    greetingText = GetGreetingTextByDepartments(deptCodes)
                    
                    msg.categories = "庫存異常"
                    msg.Save
                    
                    Call Send_Anomaly_Alert_HTML(msg.Subject, att.FileName, htmlTable, savePath, greetingText)
                End If
                
                If Dir(savePath) <> "" Then Kill savePath
                
                Set deptCodes = Nothing
            End If
        Next att
    End If
    
    Exit Sub

ErrorHandler:
    If Not xlWb Is Nothing Then
        xlWb.Close False
        Set xlWb = Nothing
    End If
    
    If Not xlApp Is Nothing Then
        xlApp.Quit
        Set xlApp = Nothing
    End If
    
    Debug.Print "Error processing " & msg.Subject & ": " & Err.Description
    
    If savePath <> "" Then
        If Dir(savePath) <> "" Then Kill savePath
    End If
End Sub

' === 建立並發送異常通知信 ===
Private Sub Send_Anomaly_Alert_HTML(originalSubject As String, attName As String, htmlTableContent As String, attachmentPath As String, greetingText As String)
    Dim outApp As Object
    Dim outMail As Object
    Dim htmlBody As String
    
    If Trim(greetingText) = "" Then
        greetingText = "Dears,"
    End If
    
    Set outApp = Application
    Set outMail = outApp.CreateItem(0)
    ' htmlBody = "<div style='font-family: Calibri, sans-serif; font-size: 11pt;'>" & _'
    htmlBody = "<div style='font-family: Noto Sans TC, Microsoft JhengHei, Calibri, sans-serif; font-size: 10pt;'>" & _
           "<div style='font-size: 14px; font-weight: bold; margin-bottom: 12px;'>" & _
           HtmlEncode(greetingText) & _
           "</div>" & _
           "<b>Date Code 系統自動監控報告：</b><br>" & _
               "<ul>" & _
               "<li>偵測時間：" & Format(Now, "yyyy/mm/dd hh:mm") & "</li>" & _
               "<li>附件來源：" & HtmlEncode(attName) & "</li>" & _
               "<li>判定標準：Date Code 日期早於 <span style='color: red;'>" & Format(DateAdd("yyyy", -1, Date), "yyyy/mm/dd") & "</span></li>" & _
               "</ul><br>" & _
               "<b>異常明細 (請確認 PSI 庫存狀態)：</b><br><br>" & _
               htmlTableContent & _
               "<br><br>" & _
               "<hr>" & _
               "<span style='font-size: 9pt; color: gray;'>此信件由 Outlook VBA 自動發送。</span>" & _
               "</div>"

    With outMail
        .To = ALERT_RECEIVER
        .Subject = "[D/C異常警示] " & originalSubject
        .htmlBody = htmlBody
        
        If attachmentPath <> "" Then
            If Dir(attachmentPath) <> "" Then
                .Attachments.Add attachmentPath
            End If
        End If
        
        .Send
    End With
End Sub

' === 尋找表頭欄位 ===
Private Function FindHeaderColumn(ws As Object, headerName As String) As Long
    Dim foundCell As Object
    
    FindHeaderColumn = 0
    
    On Error Resume Next
    Set foundCell = ws.Rows(1).Find(What:=headerName, LookIn:=-4163, LookAt:=1)
    On Error GoTo 0
    
    If Not foundCell Is Nothing Then
        FindHeaderColumn = foundCell.Column
    End If
End Function

' === 根據 Excel「部門」欄位產生信件開頭 ===
Private Function GetGreetingTextByDepartments(deptCodes As Object) As String
    Dim nameDict As Object
    
    Set nameDict = CreateObject("Scripting.Dictionary")
    nameDict.CompareMode = vbTextCompare
    
    If deptCodes Is Nothing Then
        GetGreetingTextByDepartments = "Dears,"
        Exit Function
    End If
    
    ' 固定部門順序，避免 Excel 列順不同造成 Dear 名單順序飄動
    If deptCodes.Exists("CN") Then
        AddUniqueName nameDict, "Ivy"
        AddUniqueName nameDict, "Katrina"
    End If
    
    If deptCodes.Exists("CM") Then
        AddUniqueName nameDict, "Irene"
    End If
    
    If deptCodes.Exists("MM") Then
        AddUniqueName nameDict, "Penny"
        AddUniqueName nameDict, "Aries"
    End If
    
    If deptCodes.Exists("PC") Then
        AddUniqueName nameDict, "Serena"
    End If
    
    If deptCodes.Exists("SI") Then
        AddUniqueName nameDict, "Serena"
    End If
    
    If nameDict.Count = 0 Then
        GetGreetingTextByDepartments = "Dears,"
    Else
        GetGreetingTextByDepartments = "Dear " & JoinDictionaryKeys(nameDict, ", ") & ","
    End If
End Function

' === 避免同一個人重複出現在 Dear 名單 ===
Private Sub AddUniqueName(targetDict As Object, personName As String)
    If Not targetDict.Exists(personName) Then
        targetDict.Add personName, True
    End If
End Sub

' === 將 Dictionary 的 Key 串成文字 ===
Private Function JoinDictionaryKeys(targetDict As Object, delimiter As String) As String
    Dim key As Variant
    Dim result As String
    
    result = ""
    
    For Each key In targetDict.Keys
        If result <> "" Then
            result = result & delimiter
        End If
        
        result = result & CStr(key)
    Next key
    
    JoinDictionaryKeys = result
End Function

' === 判斷 Date Code 是否超過一年 ===
Private Function IsDateCodeTooOld(dc As String, ByRef calcDateStr As String) As Boolean
    Dim yearChar As String
    Dim weekNum As Integer
    Dim itemYear As Integer
    Dim itemDate As Date
    Dim oneYearAgo As Date
    
    On Error GoTo CalcError
    
    dc = Trim(dc)
    
    If Len(dc) < 3 Then GoTo CalcError
    
    yearChar = UCase(Left(dc, 1))
    weekNum = CInt(Mid(dc, 2, 2))
    
    itemYear = 2025 + (Asc(yearChar) - 80)
    itemDate = DateSerial(itemYear, 1, 1) + ((weekNum - 1) * 7)
    oneYearAgo = DateAdd("yyyy", -1, Date)
    
    calcDateStr = Format(itemDate, "yyyy/mm/dd")
    
    If itemDate < oneYearAgo Then
        IsDateCodeTooOld = True
    Else
        IsDateCodeTooOld = False
    End If
    
    Exit Function

CalcError:
    IsDateCodeTooOld = False
    calcDateStr = "格式錯誤"
End Function

' === HTML 特殊字元處理，避免 Excel 內容破壞 HTML 表格 ===
Private Function HtmlEncode(textValue As String) As String
    Dim result As String
    
    result = textValue
    result = Replace(result, "&", "&amp;")
    result = Replace(result, "<", "&lt;")
    result = Replace(result, ">", "&gt;")
    result = Replace(result, """", "&quot;")
    
    HtmlEncode = result
End Function




