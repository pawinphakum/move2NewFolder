Option Explicit

Dim fso, args, baseName, parentFolder, targetFolder, counter, i, itemPath
Dim shellApp, win, winPath, targetName, folderItem, attempt

If WScript.Arguments.Count = 0 Then
    WScript.Quit
End If

Set fso = CreateObject("Scripting.FileSystemObject")

args = WScript.Arguments(0)
parentFolder = fso.GetParentFolderName(args)

baseName = "New folder"
targetFolder = fso.BuildPath(parentFolder, baseName)
counter = 1
Do While fso.FolderExists(targetFolder) Or fso.FileExists(targetFolder)
    targetFolder = fso.BuildPath(parentFolder, baseName & " (" & counter & ")")
    counter = counter + 1
Loop

fso.CreateFolder(targetFolder)

For i = 0 To WScript.Arguments.Count - 1
    itemPath = WScript.Arguments(i)
    If fso.FileExists(itemPath) Then
        fso.MoveFile itemPath, fso.BuildPath(targetFolder, fso.GetFileName(itemPath))
    ElseIf fso.FolderExists(itemPath) Then
        fso.MoveFolder itemPath, fso.BuildPath(targetFolder, fso.GetFileName(itemPath))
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