Option Explicit

Dim fso, wshShell, items, parentFolder, baseName, targetFolder, counter, i, itemPath
Dim shellApp, win, winPath, targetName, folderItem, attempt

If WScript.Arguments.Count = 0 Then
    WScript.Quit
End If

Set fso = CreateObject("Scripting.FileSystemObject")
Set wshShell = CreateObject("WScript.Shell")

If WScript.Arguments.Count >= 2 And LCase(WScript.Arguments(0)) = "/ctx" Then
    items = CollectContextMenuBatch(WScript.Arguments(1))
    If Not IsArray(items) Then WScript.Quit
    If UBound(items) < 0 Then WScript.Quit
Else
    ReDim items(WScript.Arguments.Count - 1)
    For i = 0 To WScript.Arguments.Count - 1
        items(i) = NormalizePath(WScript.Arguments(i))
    Next
End If

parentFolder = fso.GetParentFolderName(items(0))
If Len(parentFolder) = 0 Then WScript.Quit

baseName = "New folder"
targetFolder = fso.BuildPath(parentFolder, baseName)
counter = 1
Do While fso.FolderExists(targetFolder) Or fso.FileExists(targetFolder)
    targetFolder = fso.BuildPath(parentFolder, baseName & " (" & counter & ")")
    counter = counter + 1
Loop

fso.CreateFolder(targetFolder)

For i = 0 To UBound(items)
    itemPath = items(i)
    If Len(itemPath) > 0 And LCase(itemPath) <> LCase(targetFolder) Then
        If fso.FileExists(itemPath) Then
            fso.MoveFile itemPath, fso.BuildPath(targetFolder, fso.GetFileName(itemPath))
        ElseIf fso.FolderExists(itemPath) Then
            fso.MoveFolder itemPath, fso.BuildPath(targetFolder, fso.GetFileName(itemPath))
        End If
    End If
Next

targetName = fso.GetFileName(targetFolder)
WScript.Sleep 300

On Error Resume Next
Set shellApp = CreateObject("Shell.Application")
For Each win In shellApp.Windows
    Err.Clear
    winPath = win.Document.Folder.Self.Path
    If Err.Number = 0 Then
        If Right(winPath, 1) = "\" And Len(winPath) > 3 Then
            winPath = Left(winPath, Len(winPath) - 1)
        End If
        If LCase(winPath) = LCase(parentFolder) Then
            Set folderItem = Nothing
            For attempt = 1 To 5
                Set folderItem = win.Document.Folder.ParseName(targetName)
                If Not folderItem Is Nothing Then Exit For
                WScript.Sleep 150
            Next
            If Not folderItem Is Nothing Then
                ' 31 = SVSI_EDIT (3) Or SVSI_DESELECTOTHERS (4) Or SVSI_ENSUREVISIBLE (8) Or SVSI_FOCUSED (16)
                win.Document.SelectItem folderItem, 31
            End If
            Exit For
        End If
    End If
Next
On Error GoTo 0

Function NormalizePath(p)
    Dim res
    res = Trim(p)
    If Right(res, 1) = "\" And Len(res) > 3 Then
        res = Left(res, Len(res) - 1)
    End If
    NormalizePath = res
End Function

Function HashString(str)
    Dim idx, ch, h1, h2
    h1 = CLng(5381)
    h2 = CLng(216613)
    For idx = 1 To Len(str)
        ch = AscW(Mid(str, idx, 1))
        If ch < 0 Then ch = ch + 65536
        h1 = ((h1 * 33) + ch) Mod 16777213
        h2 = ((h2 * 31) + ch) Mod 16777199
    Next
    HashString = Right("000000" & Hex(h1), 6) & Right("000000" & Hex(h2), 6)
End Function

Function CollectContextMenuBatch(rawPath)
    Dim cleanPath, pFolder, batchRoot, batchDir, itemFile, lockPath
    Dim ts, isLeader, attempt, lockFileObj
    Dim lastCount, curCount, stableChecks, elapsedMs
    Dim folderObj, f, dict, lineText

    cleanPath = NormalizePath(rawPath)
    pFolder = fso.GetParentFolderName(cleanPath)
    If Len(pFolder) = 0 Then
        CollectContextMenuBatch = Empty
        Exit Function
    End If

    batchRoot = fso.BuildPath(wshShell.ExpandEnvironmentStrings("%TEMP%"), "move2NewFolder_batch")
    batchDir = fso.BuildPath(batchRoot, HashString(LCase(pFolder)))

    On Error Resume Next
    If Not fso.FolderExists(batchRoot) Then fso.CreateFolder(batchRoot)
    If Not fso.FolderExists(batchDir) Then fso.CreateFolder(batchDir)
    On Error GoTo 0

    Randomize Timer
    For attempt = 1 To 50
        itemFile = fso.BuildPath(batchDir, "item_" & Replace(CStr(Timer), ".", "_") & "_" & CStr(Int(Rnd * 1000000)) & ".item")
        On Error Resume Next
        Err.Clear
        Set ts = fso.CreateTextFile(itemFile, False, True)
        If Err.Number = 0 Then
            ts.Write cleanPath
            ts.Close
            On Error GoTo 0
            Exit For
        End If
        On Error GoTo 0
    Next

    lockPath = fso.BuildPath(batchDir, "leader.lock")
    isLeader = TryAcquireLock(lockPath)
    If Not isLeader Then
        On Error Resume Next
        If fso.FileExists(lockPath) Then
            Set lockFileObj = fso.GetFile(lockPath)
            If Err.Number = 0 Then
                If DateDiff("s", lockFileObj.DateLastModified, Now) > 10 Then
                    fso.DeleteFile lockPath, True
                    isLeader = TryAcquireLock(lockPath)
                End If
            End If
        End If
        On Error GoTo 0
    End If

    If Not isLeader Then
        WScript.Quit
    End If

    lastCount = 0
    stableChecks = 0
    elapsedMs = 0
    Do While elapsedMs < 1500
        WScript.Sleep 125
        elapsedMs = elapsedMs + 125
        curCount = CountItemFiles(batchDir)
        If curCount > 0 And curCount = lastCount Then
            stableChecks = stableChecks + 1
            If stableChecks >= 2 Then Exit Do
        Else
            stableChecks = 0
            lastCount = curCount
        End If
    Loop

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    On Error Resume Next
    Set folderObj = fso.GetFolder(batchDir)
    For Each f In folderObj.Files
        If LCase(fso.GetExtensionName(f.Name)) = "item" Then
            Err.Clear
            Set ts = fso.OpenTextFile(f.Path, 1, False, -1)
            If Err.Number = 0 Then
                If Not ts.AtEndOfStream Then
                    lineText = NormalizePath(ts.ReadAll)
                    If Len(lineText) > 0 And Not dict.Exists(lineText) Then
                        dict.Add lineText, True
                    End If
                End If
                ts.Close
            End If
            fso.DeleteFile f.Path, True
        End If
    Next
    fso.DeleteFile lockPath, True
    fso.DeleteFolder batchDir, True
    On Error GoTo 0

    If dict.Count > 0 Then
        CollectContextMenuBatch = dict.Keys
    Else
        CollectContextMenuBatch = Empty
    End If
End Function

Function TryAcquireLock(lockPath)
    Dim ts
    On Error Resume Next
    Err.Clear
    Set ts = fso.CreateTextFile(lockPath, False, False)
    If Err.Number = 0 Then
        ts.Write CStr(Now)
        ts.Close
        TryAcquireLock = True
    Else
        TryAcquireLock = False
    End If
    On Error GoTo 0
End Function

Function CountItemFiles(dirPath)
    Dim folderObj, f, cnt
    cnt = 0
    On Error Resume Next
    Set folderObj = fso.GetFolder(dirPath)
    If Err.Number = 0 Then
        For Each f In folderObj.Files
            If LCase(fso.GetExtensionName(f.Name)) = "item" Then
                cnt = cnt + 1
            End If
        Next
    End If
    On Error GoTo 0
    CountItemFiles = cnt
End Function
