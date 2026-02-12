Option Explicit

' ==========================================
' 模組名稱：附件下載與歷史回溯模組
' 說明：負責 .xlsx 附件的下載儲存、重複檢查、歷史補下載
' 更新日期：2026/02/12
' ==========================================

' ==========================================
' 回溯檢查過去 N 天的信件，補下載遺漏的 .xlsx 附件
' 由 ThisOutlookSession.Application_Startup() 呼叫
' ==========================================
Public Sub CheckHistoryForMissingAttachments()
    Dim objNS As Outlook.NameSpace
    Dim objInbox As Outlook.folder
    Dim objFolderPO As Outlook.folder
    Dim objFolderRealtekShip As Outlook.folder
    Dim objFolderRaymxShip As Outlook.folder

    Set objNS = Application.GetNamespace("MAPI")
    Set objInbox = objNS.GetDefaultFolder(olFolderInbox)

    ' 檢查 PO Backlog（過去 5 天）
    On Error Resume Next
    Set objFolderPO = objInbox.Folders("PO Backlog")
    If Not objFolderPO Is Nothing Then
        ProcessFolderHistory objFolderPO, "C:\Users\User\Documents\PO Backlog", 5
        ProcessFolderHistory objFolderPO, "\\192.168.1.235\會議記錄\B2000\Shipping Notice & PO Backlog\PO Backlog", 5
    End If

    ' 檢查 Shipping Notice-Realtek（過去 5 天）
    Set objFolderRealtekShip = objInbox.Folders("Shipping Notice-Realtek")
    If Not objFolderRealtekShip Is Nothing Then
        ProcessFolderHistory objFolderRealtekShip, "C:\Users\User\Documents\Shipping Notice", 5
        ProcessFolderHistory objFolderRealtekShip, "\\192.168.1.235\會議記錄\B2000\Shipping Notice & PO Backlog\Shipping Notice", 5
    End If
    

    ' 檢查 Shipping Notice-Raymx（過去 5 天）
    Set objFolderRaymxShip = objInbox.Folders("Shipping Notice-Raymx")
    If Not objFolderRaymxShip Is Nothing Then
        ProcessFolderHistory objFolderRaymxShip, "C:\Users\User\Documents\Shipping Notice", 5
    End If
    On Error GoTo 0

    ' 清理物件C
    Set objFolderRaymxShip = Nothing
    Set objFolderRealtekShip = Nothing
    Set objFolderPO = Nothing
    Set objInbox = Nothing
    Set objNS = Nothing
End Sub

' ==========================================
' 處理單一資料夾的歷史信件
' ==========================================
Private Sub ProcessFolderHistory(objFolder As Outlook.folder, savePath As String, days As Integer)
    Dim sortedItems As Outlook.items
    Dim Item As Object
    Dim objMailItem As Outlook.mailItem
    Dim i As Long
    Dim cutoffDate As Date

    ' 設定截止日期 (現在時間往前推 N 天)
    cutoffDate = DateAdd("d", -days, Now)

    ' 取得資料夾項目並按接收時間倒序排列 (從最新的開始)
    Set sortedItems = objFolder.items
    sortedItems.Sort "[ReceivedTime]", True

    For i = 1 To sortedItems.count
        Set Item = sortedItems(i)

        ' 確保是信件
        If TypeOf Item Is Outlook.mailItem Then
            Set objMailItem = Item

            ' 如果信件時間早於截止日期，因為已排序，後面都不用看了，直接跳出
            If objMailItem.ReceivedTime < cutoffDate Then Exit For

            ' 呼叫存檔函數（只下載 .xlsx）
            ProcessEmailAttachments objMailItem, savePath
        End If
    Next i

    ' 清理物件
    Set objMailItem = Nothing
    Set Item = Nothing
    Set sortedItems = Nothing
End Sub

' ==========================================
' 共用函數: 處理附件儲存邏輯
' 重點：只下載 .xlsx 格式的附件
' 由 ThisOutlookSession 的各 _ItemAdd 事件呼叫
' ==========================================
Public Sub ProcessEmailAttachments(Item As Object, strPath As String)
    Dim objMail As Outlook.mailItem
    Dim objAtt As Outlook.Attachment
    Dim strFileName As String
    Dim strFullFilePath As String
    Dim fso As Object

    ' 確保路徑結尾有反斜線
    If Right(strPath, 1) <> "\" Then strPath = strPath & "\"

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 檢查目標資料夾是否存在，若不存在則建立
    If Not fso.FolderExists(strPath) Then
        On Error Resume Next
        fso.CreateFolder strPath
        If Err.Number <> 0 Then
            Debug.Print "無法建立資料夾: " & strPath & " - " & Err.Description
            Exit Sub
        End If
        On Error GoTo 0
    End If

    ' 確保是郵件項目
    If TypeOf Item Is Outlook.mailItem Then
        Set objMail = Item

        ' 檢查是否有附件
        If objMail.Attachments.count > 0 Then
            ' 遍歷所有附件
            For Each objAtt In objMail.Attachments
                strFileName = objAtt.fileName

                ' ==========================================
                ' 關鍵篩選：只處理 .xlsx 檔案
                ' ==========================================
                If LCase(Right(strFileName, 5)) = ".xlsx" Then
                    strFullFilePath = strPath & strFileName

                    ' 檢查檔案是否已存在
                    If Not fso.FileExists(strFullFilePath) Then
                        ' 檔案不存在，執行下載
                        On Error Resume Next
                        objAtt.SaveAsFile strFullFilePath

                        If Err.Number = 0 Then
                            Debug.Print "已下載: " & strFileName & " → " & strPath
                        Else
                            Debug.Print "儲存失敗: " & strFileName & " - " & Err.Description
                        End If
                        On Error GoTo 0
                    Else
                        ' 檔案已存在，跳過
                        Debug.Print "跳過（已存在）: " & strFileName
                    End If
                Else
                    ' 不是 .xlsx 檔案，跳過
                    Debug.Print "跳過（非xlsx）: " & strFileName
                End If
            Next objAtt
        End If
    End If

    ' 清理物件
    Set fso = Nothing
    Set objAtt = Nothing
    Set objMail = Nothing
End Sub
