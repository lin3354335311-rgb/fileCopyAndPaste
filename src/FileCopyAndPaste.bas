Attribute VB_Name = "FileCopyAndPaste"
Option Explicit

Private Const HEADER_ROW As Long = 1
Private Const FIRST_DATA_ROW As Long = 2
Private Const BUTTON_NAME As String = "btnCopyAndPaste"
Private Const BUTTON_CAPTION As String = "コピー＆ペースト"

Private Const COL_NO As String = "No."
Private Const COL_CATEGORY As String = "カテゴリ"
Private Const COL_SOURCE_PATH As String = "コピー元ファイル格納パス"
Private Const COL_SOURCE_FILE As String = "コピー元ファイル名"
Private Const COL_DESTINATION_PATH As String = "コピー先ファイル格納パス"
Private Const COL_STATUS As String = "ステータス"
Private Const COL_REMARKS As String = "備考"

Private Const STATUS_DONE As String = "完了"
Private Const STATUS_FAILED As String = "失敗"
Private Const STATUS_ERROR As String = "エラー"

Public Sub SetupCopyAndPasteButton()
    Dim ws As Worksheet
    Dim targetCell As Range
    Dim buttonLeft As Double
    Dim buttonTop As Double
    Dim buttonWidth As Double
    Dim buttonHeight As Double
    Dim button As Button

    Set ws = ActiveSheet
    Set targetCell = ws.Range("I2")

    On Error Resume Next
    ws.Buttons(BUTTON_NAME).Delete
    On Error GoTo 0

    buttonLeft = targetCell.Left
    buttonTop = targetCell.Top
    buttonWidth = 120
    buttonHeight = 28

    Set button = ws.Buttons.Add(buttonLeft, buttonTop, buttonWidth, buttonHeight)
    button.Name = BUTTON_NAME
    button.OnAction = "'" & ThisWorkbook.Name & "'!CopyAndPasteFiles"
    button.Characters.Text = BUTTON_CAPTION
End Sub

Public Sub CopyAndPasteFiles()
    Dim ws As Worksheet
    Dim headerMap As Object
    Dim lastRow As Long
    Dim currentRow As Long

    On Error GoTo UnexpectedError

    Set ws = ActiveSheet
    Set headerMap = GetHeaderMap(ws)

    If headerMap Is Nothing Then
        Exit Sub
    End If

    lastRow = GetLastDataRow(ws, headerMap)
    If lastRow < FIRST_DATA_ROW Then
        MsgBox "処理対象のデータがありません。", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    For currentRow = FIRST_DATA_ROW To lastRow
        ProcessCopyRow ws, currentRow, headerMap
    Next currentRow

    Application.ScreenUpdating = True
    MsgBox "コピー処理が完了しました。", vbInformation
    Exit Sub

UnexpectedError:
    Application.ScreenUpdating = True
    MsgBox "処理中に予期しないエラーが発生しました。" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Sub ProcessCopyRow(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal headerMap As Object)
    Dim sourceFolder As String
    Dim sourceFile As String
    Dim destinationFolder As String
    Dim sourcePath As String
    Dim destinationPath As String
    Dim validationMessage As String

    sourceFolder = TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_PATH)).Value)
    sourceFile = TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_FILE)).Value)
    destinationFolder = TrimCell(ws.Cells(rowNumber, headerMap(COL_DESTINATION_PATH)).Value)

    If IsBlankRow(ws, rowNumber, headerMap) Then
        ws.Cells(rowNumber, headerMap(COL_STATUS)).Value = vbNullString
        ws.Cells(rowNumber, headerMap(COL_REMARKS)).Value = vbNullString
        Exit Sub
    End If

    validationMessage = ValidateRow(ws, rowNumber, headerMap)
    If Len(validationMessage) > 0 Then
        WriteResult ws, rowNumber, headerMap, STATUS_ERROR, validationMessage
        Exit Sub
    End If

    If Dir$(sourceFolder, vbDirectory) = vbNullString Then
        WriteResult ws, rowNumber, headerMap, STATUS_ERROR, "コピー元フォルダが見つかりません。"
        Exit Sub
    End If

    If Dir$(destinationFolder, vbDirectory) = vbNullString Then
        WriteResult ws, rowNumber, headerMap, STATUS_ERROR, "コピー先フォルダが見つかりません。"
        Exit Sub
    End If

    sourcePath = BuildPath(sourceFolder, sourceFile)

    If Dir$(sourcePath, vbNormal Or vbHidden Or vbReadOnly Or vbSystem) = vbNullString Then
        WriteResult ws, rowNumber, headerMap, STATUS_ERROR, "コピー元ファイルが見つかりません。"
        Exit Sub
    End If

    destinationPath = BuildPath(destinationFolder, sourceFile)

    If StrComp(sourcePath, destinationPath, vbTextCompare) = 0 Then
        WriteResult ws, rowNumber, headerMap, STATUS_ERROR, "コピー元ファイルとコピー先ファイルが同一です。"
        Exit Sub
    End If

    On Error GoTo CopyFailed

    If Dir$(destinationPath, vbNormal Or vbHidden Or vbReadOnly Or vbSystem) <> vbNullString Then
        SetAttr destinationPath, vbNormal
        Kill destinationPath
    End If

    FileCopy sourcePath, destinationPath
    WriteResult ws, rowNumber, headerMap, STATUS_DONE, vbNullString
    Exit Sub

CopyFailed:
    WriteResult ws, rowNumber, headerMap, STATUS_FAILED, Err.Description
    Err.Clear
End Sub

Private Function GetHeaderMap(ByVal ws As Worksheet) As Object
    Dim requiredHeaders As Variant
    Dim headerName As Variant
    Dim headerColumn As Long
    Dim headerMap As Object

    requiredHeaders = Array( _
        COL_NO, _
        COL_CATEGORY, _
        COL_SOURCE_PATH, _
        COL_SOURCE_FILE, _
        COL_DESTINATION_PATH, _
        COL_STATUS, _
        COL_REMARKS)

    Set headerMap = CreateObject("Scripting.Dictionary")

    For Each headerName In requiredHeaders
        headerColumn = FindHeaderColumn(ws, CStr(headerName))

        If headerColumn = 0 Then
            MsgBox "必須列が見つかりません: " & CStr(headerName), vbExclamation
            Set GetHeaderMap = Nothing
            Exit Function
        End If

        headerMap.Add CStr(headerName), headerColumn
    Next headerName

    Set GetHeaderMap = headerMap
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim headerCell As Range

    Set headerCell = ws.Rows(HEADER_ROW).Find(What:=headerName, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)

    If headerCell Is Nothing Then
        FindHeaderColumn = 0
    Else
        FindHeaderColumn = headerCell.Column
    End If
End Function

Private Function GetLastDataRow(ByVal ws As Worksheet, ByVal headerMap As Object) As Long
    Dim columnsToInspect As Variant
    Dim columnName As Variant
    Dim currentLastRow As Long

    columnsToInspect = Array(COL_NO, COL_CATEGORY, COL_SOURCE_PATH, COL_SOURCE_FILE, COL_DESTINATION_PATH)

    For Each columnName In columnsToInspect
        currentLastRow = ws.Cells(ws.Rows.Count, headerMap(CStr(columnName))).End(xlUp).Row
        If currentLastRow > GetLastDataRow Then
            GetLastDataRow = currentLastRow
        End If
    Next columnName
End Function

Private Function IsBlankRow(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal headerMap As Object) As Boolean
    IsBlankRow = Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_NO)).Value)) = 0 _
        And Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_CATEGORY)).Value)) = 0 _
        And Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_PATH)).Value)) = 0 _
        And Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_FILE)).Value)) = 0 _
        And Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_DESTINATION_PATH)).Value)) = 0
End Function

Private Function ValidateRow(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal headerMap As Object) As String
    Dim missingFields As Collection
    Dim item As Variant
    Dim message As String

    Set missingFields = New Collection

    If Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_NO)).Value)) = 0 Then
        missingFields.Add COL_NO
    End If

    If Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_CATEGORY)).Value)) = 0 Then
        missingFields.Add COL_CATEGORY
    End If

    If Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_PATH)).Value)) = 0 Then
        missingFields.Add COL_SOURCE_PATH
    End If

    If Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_SOURCE_FILE)).Value)) = 0 Then
        missingFields.Add COL_SOURCE_FILE
    End If

    If Len(TrimCell(ws.Cells(rowNumber, headerMap(COL_DESTINATION_PATH)).Value)) = 0 Then
        missingFields.Add COL_DESTINATION_PATH
    End If

    For Each item In missingFields
        If Len(message) > 0 Then
            message = message & "、"
        End If
        message = message & CStr(item)
    Next item

    If Len(message) > 0 Then
        ValidateRow = "必須項目が未入力です: " & message
    End If
End Function

Private Function BuildPath(ByVal folderPath As String, ByVal fileName As String) As String
    If Right$(folderPath, 1) = "\" Or Right$(folderPath, 1) = "/" Then
        BuildPath = folderPath & fileName
    Else
        BuildPath = folderPath & Application.PathSeparator & fileName
    End If
End Function

Private Function TrimCell(ByVal cellValue As Variant) As String
    TrimCell = Trim$(CStr(cellValue))
End Function

Private Sub WriteResult(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal headerMap As Object, ByVal statusValue As String, ByVal remarksValue As String)
    ws.Cells(rowNumber, headerMap(COL_STATUS)).Value = statusValue
    ws.Cells(rowNumber, headerMap(COL_REMARKS)).Value = remarksValue
End Sub
