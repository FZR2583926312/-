Option Explicit

Dim fso, shell, baseDir, inputDoc, outputDocx
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
baseDir = fso.GetAbsolutePathName(".")
inputDoc = FindBackupDoc(fso.GetFolder(baseDir))

If inputDoc = "" Then
    WScript.Echo "ERROR: backup doc not found"
    WScript.Quit 1
End If

outputDocx = fso.BuildPath(baseDir, "case_backup_tables_source.docx")

Dim wordApp, doc
Set wordApp = CreateObject("Word.Application")
wordApp.Visible = False
wordApp.DisplayAlerts = 0

Set doc = wordApp.Documents.Open(inputDoc, False, True)
doc.SaveAs2 outputDocx, 16
doc.Close False
wordApp.Quit

WScript.Echo outputDocx

Function FindBackupDoc(folder)
    Dim fileItem, subFolder, result
    FindBackupDoc = ""

    For Each fileItem In folder.Files
        If LCase(fileItem.Name) = LCase("backup.doc") Then
            FindBackupDoc = fileItem.Path
            Exit Function
        End If
        If InStr(1, LCase(fileItem.Name), ".backup.doc", vbTextCompare) > 0 Then
            FindBackupDoc = fileItem.Path
            Exit Function
        End If
    Next

    For Each subFolder In folder.SubFolders
        result = FindBackupDoc(subFolder)
        If result <> "" Then
            FindBackupDoc = result
            Exit Function
        End If
    Next
End Function
