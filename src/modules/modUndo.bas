Attribute VB_Name = "modUndo"
Option Explicit

Private mEntries As Collection
Private mPending As Collection
Private mBusy As Boolean
Private mWatcher As clsUndoWatcher
Private mInvalidated As Boolean

Public Sub BeginUndo()
    If mBusy Then Err.Raise vbObjectError + 120, , "別の処理を実行中です。"
    mBusy = True
    Set mPending = New Collection
End Sub

Public Sub AddUndo(ByVal entry As clsUndoEntry)
    mPending.Add entry
End Sub

Public Sub CommitUndo()
    If Not mPending Is Nothing Then
        If mPending.Count > 0 Then
            Set mEntries = mPending
            mInvalidated = False
        End If
    End If
    Set mPending = Nothing
    mBusy = False
    If mWatcher Is Nothing Then
        Set mWatcher = New clsUndoWatcher
        Set mWatcher.App = Application
    End If
End Sub

Public Sub RollbackUndo()
    Dim i As Long, description As String, failed As String
    If mPending Is Nothing Then Exit Sub
    For i = mPending.Count To 1 Step -1
        failed = TryRestore(mPending(i))
        If Len(failed) > 0 Then description = description & failed & vbCrLf
    Next
    Set mPending = Nothing
    mBusy = False
    If Len(description) > 0 Then Err.Raise vbObjectError + 123, , description
End Sub

Private Function TryRestore(ByVal entry As clsUndoEntry) As String
    On Error GoTo Failed
    entry.Restore
    Exit Function
Failed:
    TryRestore = entry.OriginalAddress & ": " & Err.Description
End Function

Public Sub UndoLast()
    Dim entry As clsUndoEntry, state As New clsAppState, i As Long
    Dim description As String
    On Error GoTo Failed
    If mBusy Then Err.Raise vbObjectError + 121, , "別の処理を実行中です。"
    If mEntries Is Nothing Then
        If mInvalidated Then ShowError "対象セルの編集またはブックの終了により、元に戻す操作は無効になりました。"
        Exit Sub
    End If
    ' 一つでも変更されていれば、何も復元しない。
    For Each entry In mEntries
        If Not entry.SafeToRestore Then
            Err.Raise vbObjectError + 122, , "対象セルが編集・移動されたか、復元できない状態です。元に戻す操作を中止しました。"
        End If
    Next
    state.Begin
    ' 復元途中の Esc を防ぐ。検証中は既存状態のまま。
    Application.EnableCancelKey = xlDisabled
    For i = mEntries.Count To 1 Step -1
        mEntries(i).Restore
    Next
    Set mEntries = Nothing
    state.Restore
    Exit Sub
Failed:
    description = Err.Description
    state.Restore
    ShowError description
End Sub

Public Function HasUndo() As Boolean
    If Not mEntries Is Nothing Then HasUndo = (mEntries.Count > 0)
End Function

Public Function CanRestoreUndo() As Boolean
    Dim entry As clsUndoEntry
    If mEntries Is Nothing Or mBusy Then Exit Function
    For Each entry In mEntries
        If Not entry.SafeToRestore Then Exit Function
    Next
    CanRestoreUndo = (mEntries.Count > 0)
End Function

Public Sub InvalidateUndoFor(ByVal target As Excel.Range)
    Dim entry As clsUndoEntry
    If mEntries Is Nothing Or mBusy Then Exit Sub
    For Each entry In mEntries
        If entry.Cell.Parent Is target.Parent Then
            If Not Application.Intersect(entry.Cell, target) Is Nothing Then
                ' 同じ値を再入力した場合も編集として扱う。
                Set mEntries = Nothing
                mInvalidated = True
                Exit Sub
            End If
        End If
    Next
End Sub

Public Sub InvalidateUndoWorkbook(ByVal book As Excel.Workbook)
    Dim entry As clsUndoEntry
    If mEntries Is Nothing Then Exit Sub
    For Each entry In mEntries
        If entry.Cell.Parent.Parent Is book Then
            Set mEntries = Nothing
            mInvalidated = True
            Exit Sub
        End If
    Next
End Sub

Public Function NewUndoEntry(ByVal cell As Excel.Range, ByVal text As String) As clsUndoEntry
    Dim entry As New clsUndoEntry
    Set entry.Cell = cell
    entry.ExpectedText = text
    entry.OriginalAddress = cell.Address
    entry.MergeAddress = cell.MergeArea.Address
    Set NewUndoEntry = entry
End Function
