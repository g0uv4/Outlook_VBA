Option Explicit

' ==========================================
' Module2 - Outlook 附件自動下載模組
' 功能：
'   1. 回補最近 N 天內漏抓的 .xlsx 附件
'   2. 處理新進郵件時，自動下載 .xlsx 附件
' 說明：
'   - 由 ThisOutlookSession 呼叫
'   - 已存在的同名檔案不覆蓋，直接跳過
' 更新日期：2026/04/01
' ==========================================

Private Const HISTORY_LOOKBACK_DAYS As Long = 5
Private Const FOLDER_PO_BACKLOG As String = "PO Backlog"
Private Const FOLDER_SHIPPING_REALTEK As String = "Shipping Notice-Realtek"
Private Const FOLDER_SHIPPING_RAYMX As String = "Shipping Notice-Raymx"

Private Const SAVE_PATH_PO_BACKLOG As String = "C:\Users\User\Documents\[VBA]PO Backlog"
Private Const SAVE_PATH_SHIPPING As String = "C:\Users\User\Documents\[VBA]Shipping Notice"

' 網路磁碟儲存位置
' PO Backlog 與 Shipping Notice 各自對應到不同子資料夾
Private Const NETWORK_PATH_PO_BACKLOG As String = "\\192.168.1.235\會議記錄\B2000\Shipping Notice & PO Backlog\PO Backlog"
Private Const NETWORK_PATH_SHIPPING As String = "\\192.168.1.235\會議記錄\B2000\Shipping Notice & PO Backlog\Shipping Notice"

' ==========================================
' 啟動時回補最近 N 天內的 .xlsx 附件
' 由 ThisOutlookSession.Application_Startup() 呼叫
' ==========================================
Public Sub CheckHistoryForMissingAttachments()
    Dim objNS As Outlook.NameSpace
    Dim objInbox As Outlook.Folder
    Dim objFolderPO As Outlook.Folder
    Dim objFolderRealtekShip As Outlook.Folder
    Dim objFolderRaymxShip As Outlook.Folder
    Dim fso As Object

    On Error GoTo ErrorHandler

    ' 單次建立 FSO，整批重用，避免在每個資料夾/每封郵件反覆建立 COM 物件
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set objNS = Application.GetNamespace("MAPI")
    Set objInbox = objNS.GetDefaultFolder(olFolderInbox)

    ' PO Backlog
    Set objFolderPO = GetChildFolder(objInbox, FOLDER_PO_BACKLOG)
    If Not objFolderPO Is Nothing Then
        ProcessFolderHistory objFolderPO, SAVE_PATH_PO_BACKLOG, HISTORY_LOOKBACK_DAYS, fso
    End If

    ' Shipping Notice-Realtek
    Set objFolderRealtekShip = GetChildFolder(objInbox, FOLDER_SHIPPING_REALTEK)
    If Not objFolderRealtekShip Is Nothing Then
        ProcessFolderHistory objFolderRealtekShip, SAVE_PATH_SHIPPING, HISTORY_LOOKBACK_DAYS, fso
    End If

    ' Shipping Notice-Raymx
    Set objFolderRaymxShip = GetChildFolder(objInbox, FOLDER_SHIPPING_RAYMX)
    If Not objFolderRaymxShip Is Nothing Then
        ProcessFolderHistory objFolderRaymxShip, SAVE_PATH_SHIPPING, HISTORY_LOOKBACK_DAYS, fso
    End If

CleanExit:
    Set objFolderRaymxShip = Nothing
    Set objFolderRealtekShip = Nothing
    Set objFolderPO = Nothing
    Set objInbox = Nothing
    Set objNS = Nothing
    Set fso = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "CheckHistoryForMissingAttachments error: " & Err.Description
    Resume CleanExit
End Sub

' ==========================================
' 高效處理單一資料夾的歷史郵件
' 做法：
'   1. 先用 Restrict 篩出最近 N 天郵件
'   2. 再依 ReceivedTime 由新到舊處理
' 這樣比先排序整個資料夾再逐封掃描更快
' ==========================================
Private Sub ProcessFolderHistory(ByVal objFolder As Outlook.Folder, ByVal savePath As String, ByVal days As Long, ByVal fso As Object)
    Dim filteredItems As Outlook.Items
    Dim folderItems As Outlook.Items
    Dim cutoffDate As Date
    Dim filterText As String
    Dim itemObject As Object
    Dim rawTargetPaths As Collection
    Dim targetPaths As Collection
    Dim i As Long

    On Error GoTo ErrorHandler

    ' 先組出本機與網路的目標路徑，再過濾成實際可寫入的資料夾
    Set rawTargetPaths = BuildTargetFolderPaths(savePath)
    Set targetPaths = PrepareWritableTargetPaths(rawTargetPaths, fso)
    If targetPaths.Count = 0 Then Exit Sub

    ' 只篩出最近 N 天的郵件，不掃整個資料夾
    cutoffDate = DateAdd("d", -days, Now)
    filterText = BuildReceivedTimeFilter(cutoffDate)

    Set folderItems = objFolder.Items
    Set filteredItems = folderItems.Restrict(filterText)
    filteredItems.Sort "[ReceivedTime]", True

    For i = 1 To filteredItems.Count
        Set itemObject = filteredItems.Item(i)
        ' 統一交給附件處理程序
        ProcessEmailAttachmentsInternal itemObject, targetPaths, fso
    Next i

CleanExit:
    Set itemObject = Nothing
    Set filteredItems = Nothing
    Set folderItems = Nothing
    Set rawTargetPaths = Nothing
    Set targetPaths = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "ProcessFolderHistory error [" & objFolder.Name & "]: " & Err.Description
    Resume CleanExit
End Sub

' ==========================================
' 新郵件事件的公開入口
' 只處理 .xlsx 附件
' 由 ThisOutlookSession 的 *_ItemAdd 事件呼叫
' ==========================================
Public Sub ProcessEmailAttachments(ByVal Item As Object, ByVal strPath As String)
    Dim fso As Object
    Dim rawTargetPaths As Collection
    Dim targetPaths As Collection

    On Error GoTo ErrorHandler

    ' 單封郵件處理時，仍只建立一次 FSO 並重用到整個附件迴圈
    Set fso = CreateObject("Scripting.FileSystemObject")

    Set rawTargetPaths = BuildTargetFolderPaths(strPath)
    Set targetPaths = PrepareWritableTargetPaths(rawTargetPaths, fso)
    If targetPaths.Count = 0 Then Exit Sub

    ProcessEmailAttachmentsInternal Item, targetPaths, fso

CleanExit:
    Set rawTargetPaths = Nothing
    Set targetPaths = Nothing
    Set fso = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "ProcessEmailAttachments error: " & Err.Description
    Resume CleanExit
End Sub

' ==========================================
' 內部附件處理主程序
' 啟動回補與新郵件事件都共用這一段
' ==========================================
Private Sub ProcessEmailAttachmentsInternal(ByVal Item As Object, ByVal targetPaths As Collection, ByVal fso As Object)
    Dim objMail As Outlook.MailItem
    Dim objAtt As Outlook.Attachment
    Dim strFileName As String

    On Error GoTo ErrorHandler

    ' 只處理 MailItem；其他 Outlook 物件直接略過
    If Item Is Nothing Then Exit Sub
    If Not TypeOf Item Is Outlook.MailItem Then Exit Sub
    If targetPaths Is Nothing Then Exit Sub
    If targetPaths.Count = 0 Then Exit Sub

    Set objMail = Item

    ' 沒有附件就直接結束
    If objMail.Attachments.Count = 0 Then Exit Sub

    For Each objAtt In objMail.Attachments
        strFileName = objAtt.FileName

        If IsExcelWorkbook(strFileName, fso) Then
            SaveAttachmentToTargets objAtt, strFileName, targetPaths, fso
        End If
    Next objAtt

CleanExit:
    Set objAtt = Nothing
    Set objMail = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "ProcessEmailAttachmentsInternal error: " & Err.Description
    Resume CleanExit
End Sub

' ==========================================
' 根據傳入的主要路徑，組出所有目標資料夾
' 目前規則：
'   1. 一定先存本機資料夾
'   2. 若是 PO Backlog 或 Shipping Notice，再同步存到對應網路子資料夾
' ==========================================
Private Function BuildTargetFolderPaths(ByVal primaryPath As String) As Collection
    Dim normalizedPrimaryPath As String
    Dim secondaryPath As String

    Set BuildTargetFolderPaths = New Collection

    normalizedPrimaryPath = NormalizeFolderPath(primaryPath)
    If Len(normalizedPrimaryPath) = 0 Then Exit Function

    AddUniqueFolderPath BuildTargetFolderPaths, normalizedPrimaryPath

    secondaryPath = ResolveSecondaryFolderPath(normalizedPrimaryPath)
    If Len(secondaryPath) > 0 Then
        AddUniqueFolderPath BuildTargetFolderPaths, secondaryPath
    End If
End Function

' ==========================================
' 將主要本機路徑對應到網路磁碟子資料夾
' ==========================================
Private Function ResolveSecondaryFolderPath(ByVal primaryPath As String) As String
    Dim normalizedPrimaryPath As String

    normalizedPrimaryPath = UCase$(NormalizeFolderPath(primaryPath))

    If normalizedPrimaryPath = UCase$(NormalizeFolderPath(SAVE_PATH_PO_BACKLOG)) Then
        ResolveSecondaryFolderPath = NormalizeFolderPath(NETWORK_PATH_PO_BACKLOG)
    ElseIf normalizedPrimaryPath = UCase$(NormalizeFolderPath(SAVE_PATH_SHIPPING)) Then
        ResolveSecondaryFolderPath = NormalizeFolderPath(NETWORK_PATH_SHIPPING)
    End If
End Function

' ==========================================
' 篩出真正可寫入的資料夾
' 若某個目標資料夾建立失敗，僅略過該路徑，不影響其他路徑
' ==========================================
Private Function PrepareWritableTargetPaths(ByVal rawTargetPaths As Collection, ByVal fso As Object) As Collection
    Dim onePath As Variant

    Set PrepareWritableTargetPaths = New Collection
    If rawTargetPaths Is Nothing Then Exit Function

    For Each onePath In rawTargetPaths
        If EnsureFolderExists(CStr(onePath), fso) Then
            AddUniqueFolderPath PrepareWritableTargetPaths, CStr(onePath)
        Else
            Debug.Print "Skip unavailable target folder: " & CStr(onePath)
        End If
    Next onePath
End Function

' ==========================================
' 附件儲存到所有目標資料夾
' 每個路徑各自判斷是否已存在，彼此互不影響
' ==========================================
Private Sub SaveAttachmentToTargets(ByVal objAtt As Outlook.Attachment, ByVal fileName As String, ByVal targetPaths As Collection, ByVal fso As Object)
    Dim onePath As Variant
    Dim fullFilePath As String

    For Each onePath In targetPaths
        fullFilePath = CombinePath(CStr(onePath), fileName)

        If Not fso.FileExists(fullFilePath) Then
            On Error Resume Next
            objAtt.SaveAsFile fullFilePath

            If Err.Number = 0 Then
                Debug.Print "Saved attachment: " & fileName & " -> " & CStr(onePath)
            Else
                Debug.Print "Save attachment failed [" & fullFilePath & "]: " & Err.Description
                Err.Clear
            End If
            On Error GoTo 0
        Else
            Debug.Print "Skipped existing attachment: " & fileName & " -> " & CStr(onePath)
        End If
    Next onePath
End Sub

' ==========================================
' 加入資料夾路徑前先去重，避免同一路徑被重複處理
' ==========================================
Private Sub AddUniqueFolderPath(ByVal targetPaths As Collection, ByVal folderPath As String)
    If targetPaths Is Nothing Then Exit Sub
    If Len(folderPath) = 0 Then Exit Sub
    If FolderPathExists(targetPaths, folderPath) Then Exit Sub

    targetPaths.Add folderPath
End Sub

' ==========================================
' 檢查 Collection 中是否已存在相同資料夾路徑
' Windows 路徑大小寫不敏感，因此用不區分大小寫比較
' ==========================================
Private Function FolderPathExists(ByVal targetPaths As Collection, ByVal folderPath As String) As Boolean
    Dim onePath As Variant

    If targetPaths Is Nothing Then Exit Function

    For Each onePath In targetPaths
        If StrComp(CStr(onePath), folderPath, vbTextCompare) = 0 Then
            FolderPathExists = True
            Exit Function
        End If
    Next onePath
End Function

' ==========================================
' 安全取得子資料夾
' 若資料夾不存在或 Outlook 回傳錯誤，不往外丟錯，避免中斷事件流程
' ==========================================
Private Function GetChildFolder(ByVal parentFolder As Outlook.Folder, ByVal folderName As String) As Outlook.Folder
    On Error Resume Next
    Set GetChildFolder = parentFolder.Folders(folderName)
    If Err.Number <> 0 Then
        Debug.Print "GetChildFolder error [" & folderName & "]: " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
End Function

' ==========================================
' 建立 ReceivedTime 的 Restrict 篩選條件
' Outlook Restrict 對日期格式較敏感，因此集中由這裡產生
' ==========================================
Private Function BuildReceivedTimeFilter(ByVal cutoffDate As Date) As String
    BuildReceivedTimeFilter = "[ReceivedTime] >= '" & Format$(cutoffDate, "ddddd h:nn AMPM") & "'"
End Function

' ==========================================
' 正規化資料夾路徑
' 移除尾端多餘的 "\"，避免組路徑時出現重複分隔符號
' ==========================================
Private Function NormalizeFolderPath(ByVal rawPath As String) As String
    Dim normalizedPath As String

    normalizedPath = Trim$(rawPath)

    Do While Len(normalizedPath) > 0 And Right$(normalizedPath, 1) = "\"
        normalizedPath = Left$(normalizedPath, Len(normalizedPath) - 1)
    Loop

    NormalizeFolderPath = normalizedPath
End Function

' ==========================================
' 確保目標資料夾存在
' 若不存在則建立；建立失敗時回傳 False
' ==========================================
Private Function EnsureFolderExists(ByVal folderPath As String, ByVal fso As Object) As Boolean
    On Error GoTo ErrorHandler

    If Len(folderPath) = 0 Then Exit Function

    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If

    EnsureFolderExists = True
    Exit Function

ErrorHandler:
    Debug.Print "EnsureFolderExists error [" & folderPath & "]: " & Err.Description
End Function

' ==========================================
' 組出完整檔案路徑
' ==========================================
Private Function CombinePath(ByVal folderPath As String, ByVal fileName As String) As String
    CombinePath = folderPath & "\" & fileName
End Function

' ==========================================
' 判斷附件是否為 .xlsx
' 使用 FSO 取副檔名，比直接切字串更穩定
' ==========================================
Private Function IsExcelWorkbook(ByVal fileName As String, ByVal fso As Object) As Boolean
    IsExcelWorkbook = (LCase$(Trim$(fso.GetExtensionName(fileName))) = "xlsx")
End Function
