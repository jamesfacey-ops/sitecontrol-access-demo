Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' SAVE TO SHAREPOINT (BACKUP)
' Copies this database file into the SharePoint document library folder that is
' synced to this PC by OneDrive, named  <DatabaseName>_YYYY-MM-DD.accdb
' (later backups the same day get _HHMM / _HHMMSS / a counter, so nothing is ever overwritten).
'
' Setup (once): in SharePoint open the backup library -> Sync (or "Add shortcut
' to My files"), then put the local folder path OneDrive creates into
' tblConfig.SharePointBackupFolder, e.g.
'   C:\Users\sitecontrol\<Company>\Site Control - Backups
'
' Main menu button runs macro mcrBackupSharePoint -> BackupToSharePoint()
' ---------------------------------------------------------------------------

Public Function BackupToSharePoint(Optional ByVal quiet As Boolean = False) As String
    On Error GoTo eh
    Dim fso As Object, folder As String, src As String, baseName As String, ext As String
    Dim dest As String, msg As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = Trim(Cfg("SharePointBackupFolder", ""))
    If Right(folder, 1) = "\" Then folder = Left(folder, Len(folder) - 1)

    If Len(folder) = 0 Then
        msg = "SharePoint backup folder is not set up yet." & vbCrLf & vbCrLf & _
              "Sync the SharePoint backup library to this PC with OneDrive, then enter its " & _
              "local folder path in tblConfig -> SharePointBackupFolder."
        GoTo done
    End If
    If Not fso.FolderExists(folder) Then
        msg = "Can't find the SharePoint backup folder:" & vbCrLf & folder & vbCrLf & vbCrLf & _
              "Check OneDrive is signed in and the library is still synced to this PC."
        GoTo done
    End If

    ' commit any half-edited record on the open form first
    On Error Resume Next
    If Not Screen.ActiveForm Is Nothing Then
        If Screen.ActiveForm.Dirty Then Screen.ActiveForm.Dirty = False
    End If
    On Error GoTo eh

    src = CurrentProject.FullName
    baseName = fso.GetBaseName(src)
    ext = "." & fso.GetExtensionName(src)
    dest = folder & "\" & baseName & "_" & Format(Date, "yyyy-mm-dd") & ext
    ' Never overwrite: first backup of the day = _YYYY-MM-DD, later ones get _HHMM,
    ' then _HHMMSS, then a counter, so repeated clicks can't collide.
    If fso.FileExists(dest) Then dest = folder & "\" & baseName & "_" & Format(Date, "yyyy-mm-dd") & "_" & Format(Now, "hhnn") & ext
    If fso.FileExists(dest) Then dest = folder & "\" & baseName & "_" & Format(Date, "yyyy-mm-dd") & "_" & Format(Now, "hhnnss") & ext
    Dim k As Integer, stem As String
    stem = Left(dest, Len(dest) - Len(ext))
    k = 1
    Do While fso.FileExists(dest)
        k = k + 1
        dest = stem & "-" & k & ext
    Loop

    fso.CopyFile src, dest, False
    If Not fso.FileExists(dest) Then Err.Raise vbObjectError + 1, , "Copy did not create the file."
    If fso.GetFile(dest).Size < fso.GetFile(src).Size * 0.9 Then Err.Raise vbObjectError + 2, , "Backup file looks incomplete."

    SetCfg "LastSharePointBackup", Format(Now, "yyyy-mm-dd hh:nn") & " -> " & dest
    msg = "Backup saved:" & vbCrLf & dest & vbCrLf & vbCrLf & _
          "OneDrive will upload it to SharePoint (watch for the green tick)."
    GoTo done

eh:
    msg = "Backup FAILED: " & Err.Description
done:
    BackupToSharePoint = msg
    If Not quiet Then MsgBox msg, IIf(Left(msg, 6) = "Backup" And InStr(msg, "FAILED") = 0, vbInformation, vbExclamation), "Save to SharePoint"
End Function

Private Sub SetCfg(ByVal k As String, ByVal v As String)
    On Error Resume Next
    If DCount("*", "tblConfig", "ConfigKey='" & k & "'") = 0 Then
        CurrentDb.Execute "INSERT INTO tblConfig (ConfigKey, ConfigValue, Description) VALUES ('" & k & "', '" & Replace(v, "'", "''") & "', 'Set automatically by Save to SharePoint')", 128
    Else
        CurrentDb.Execute "UPDATE tblConfig SET ConfigValue='" & Replace(v, "'", "''") & "' WHERE ConfigKey='" & k & "'", 128
    End If
End Sub

