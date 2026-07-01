Option Explicit

' ==========================================
' 模組名稱：Realtek 庫存檢查工具 (VSR 背景直連版 - HTML Table)
' 版本狀態：將異常明細改為完整 HTML 表格呈現 (含標題列)
' 更新日期：2026/02/11
' ==========================================

' 設定異常通知收件人
'Private Const ALERT_RECEIVER As String = "zolandli@gmitec.com;B2110@gmitec.com;julialiao@gmitec.com;rebeccaliu@gmitec.com;stephenlai@gmitec.com;julialiao@gmitec.com;kikowang@gmitec.com;allenwang@gmitec.com"
Private Const ALERT_RECEIVER As String = "zolandli@gmitec.com;B2110@gmitec.com;julialiao@gmitec.com;rebeccaliu@gmitec.com;stephenlai@gmitec.com;julialiao@gmitec.com;kikowang@gmitec.com;allenwang@gmitec.com"


' 指定檢查資料夾
Private Const TARGET_FOLDER_NAME As String = "Shipping Notice-Realtek"

' === 功能 1：手動觸發 - 背景掃描指定資料夾 ===
Public Sub Manual_Scan_Realtek_Folder_Now()
    Dim objNS As Outlook.NameSpace
    Dim objInbox As Outlook.folder
    Dim targetFolder As Outlook.folder
    Dim items As Outlook.items
    Dim Item As Object
    Dim i As Integer
    Dim checkCount As Integer
    Dim limitDate As Date
    
    ' 1. 取得目標資料夾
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
    
    ' 2. 設定檢查範圍 (過去 7 天)
    limitDate = DateAdd("d", -0, Date)
    
    ' 3. 取得信件並排序
    Set items = targetFolder.items
    items.Sort "[ReceivedTime]", True
    
    checkCount = 0
    
    ' 4. 背景迴圈檢查
    For i = 1 To items.count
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
    
    ' 嚴格檢查：標題、寄件者、資料夾位置
    If (InStr(1, Item.subject, "Realtek Shipping Notice", vbTextCompare) > 0) And _
       (InStr(1, Item.SenderEmailAddress, "REALTEK", vbTextCompare) > 0) And _
       (Item.Parent.Name = TARGET_FOLDER_NAME) Then
        
        Call Process_Mail_Logic(Item)
    End If
End Sub

' === 核心邏輯：處理單一信件 (產出 HTML 表格) ===
Private Sub Process_Mail_Logic(msg As Outlook.mailItem)
    Dim att As Outlook.Attachment
    Dim saveFolder As String
    Dim savePath As String
    Dim xlApp As Object
    Dim xlWb As Object
    Dim xlWs As Object
    Dim lastRow As Long
    Dim lastCol As Long ' 新增：最後一欄
    Dim i As Long
    Dim c As Long ' 新增：欄位迴圈
    Dim dateCode As String
    Dim cellValue As String
    Dim calcDateStr As String
    Dim colIndex As Integer
    Dim isOldStock As Boolean
    
    ' HTML 相關變數
    Dim htmlTable As String
    Dim tableHeader As String
    Dim tableRows As String
    Dim rowStyle As String
    
    On Error GoTo ErrorHandler
    
    isOldStock = False
    tableRows = ""
    tableHeader = ""
    
    If msg.Attachments.count > 0 Then
        saveFolder = Environ("Temp") & "\"
        
        For Each att In msg.Attachments
            If InStr(1, att.fileName, ".xls", vbTextCompare) > 0 Or InStr(1, att.fileName, ".csv", vbTextCompare) > 0 Then
                
                savePath = saveFolder & att.fileName
                att.SaveAsFile savePath
                
                Set xlApp = CreateObject("Excel.Application")
                xlApp.Visible = False
                Set xlWb = xlApp.Workbooks.Open(savePath, ReadOnly:=True)
                Set xlWs = xlWb.Sheets(1)
                
                ' 找 Date Code 欄位
                colIndex = 0
                On Error Resume Next
                colIndex = xlWs.Rows(1).Find(What:="Date Code", LookIn:=-4163, LookAt:=1).Column
                On Error GoTo ErrorHandler
                
                If colIndex > 0 Then
                    lastRow = xlWs.Cells(xlWs.Rows.count, colIndex).End(-4162).Row
                    ' 取得最後一欄 (為了抓整列資料)
                    lastCol = xlWs.Cells(1, xlWs.Columns.count).End(-4159).Column ' xlToLeft
                    
                    ' === 1. 建構 HTML 表頭 ===
                    tableHeader = "<tr style='background-color: #595959; color: white; font-weight: bold;'>"
                    For c = 1 To lastCol
                        cellValue = Trim(xlWs.Cells(1, c).Value)
                        If cellValue = "" Then cellValue = "&nbsp;"
                        tableHeader = tableHeader & "<td style='padding: 5px; border: 1px solid black;'>" & cellValue & "</td>"
                    Next c
                    tableHeader = tableHeader & "</tr>"
                    
                    ' === 2. 檢查並建構內容列 ===
                    For i = 2 To lastRow
                        dateCode = Trim(xlWs.Cells(i, colIndex).Value)
                        calcDateStr = ""
                        If Len(dateCode) >= 3 Then
                            If IsDateCodeTooOld(dateCode, calcDateStr) Then
                                isOldStock = True
                                
                                ' 發現異常，開始組裝這一列的 HTML
                                rowStyle = "background-color: #FFFFFF;" ' 預設白底
                                tableRows = tableRows & "<tr style='" & rowStyle & "'>"
                                
                                For c = 1 To lastCol
                                    cellValue = Trim(xlWs.Cells(i, c).Value)
                                    If cellValue = "" Then cellValue = "&nbsp;"
                                    
                                    ' 如果是 Date Code 欄位，標記紅色粗體
                                    If c = colIndex Then
                                        cellValue = "<span style='color: red; font-weight: bold;'>" & cellValue & " (" & calcDateStr & ")</span>"
                                    End If
                                    
                                    tableRows = tableRows & "<td style='padding: 5px; border: 1px solid black;'>" & cellValue & "</td>"
                                Next c
                                
                                tableRows = tableRows & "</tr>"
                            End If
                        End If
                    Next i
                End If
                
                xlWb.Close False
                xlApp.Quit
                Set xlApp = Nothing
                
                ' === 結果處置 ===
                If isOldStock Then
                    ' 組合完整表格
                    htmlTable = "<table style='border-collapse: collapse; border: 1px solid black; font-family: Calibri, sans-serif; font-size: 10pt; width: 100%;'>" & _
                                tableHeader & tableRows & "</table>"
                    
                    msg.Categories = "庫存異常"
                    msg.Save
                    Call Send_Anomaly_Alert_HTML(msg.subject, att.fileName, htmlTable, savePath)
                End If
                
                If Dir(savePath) <> "" Then Kill savePath
                
            End If
        Next att
    End If
    
    Exit Sub

ErrorHandler:
    If Not xlApp Is Nothing Then
        xlApp.Quit
        Set xlApp = Nothing
    End If
    Debug.Print "Error processing " & msg.subject & ": " & Err.Description
    If savePath <> "" Then
        If Dir(savePath) <> "" Then Kill savePath
    End If
End Sub

' === 建立並發送異常通知信 (HTML 版本) ===
Private Sub Send_Anomaly_Alert_HTML(originalSubject As String, attName As String, htmlTableContent As String, attachmentPath As String)
    Dim outApp As Object
    Dim outMail As Object
    Dim htmlBody As String
    
    Set outApp = Application
    Set outMail = outApp.CreateItem(0) ' 0 = olMailItem
    
    ' 建構 HTML 郵件內文
    htmlBody = "<div style='font-family: Calibri, sans-serif; font-size: 11pt;'>" & _
               "Dears,<br><br>" & _
               "<b>Date Code 系統自動監控報告：</b><br>" & _
               "<ul>" & _
               "<li>偵測時間：" & Format(Now, "yyyy/mm/dd hh:mm") & "</li>" & _
               "<li>附件來源：" & attName & "</li>" & _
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
        .subject = "[D/C異常警示] " & originalSubject
        .htmlBody = htmlBody ' 使用 HTMLBody
        
        If attachmentPath <> "" Then
            If Dir(attachmentPath) <> "" Then
                .Attachments.Add attachmentPath
            End If
        End If
        
        .Send
    End With
End Sub

' === 判斷日期邏輯 ===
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
