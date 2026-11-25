Option Compare Database
Option Explicit

' Shared company/workgroup picker helpers (frmCheckIn / frmEditEntry /
' frmEditPerson). The company set is OPEN: pickers autocomplete against
' tblCompany and a NotInList confirm makes a genuinely new company a
' deliberate act instead of a typo. Workgroups belong to a company, so
' the workgroup combo filters by the selected company.

Public Function AddCompanyByName(ByVal nm As String) As Long
    Dim rs As DAO.Recordset
    nm = Trim$(nm)
    If Len(nm) = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("tblCompany", dbOpenDynaset)
    rs.AddNew
    rs!CompanyName = nm
    rs!Active = True
    rs.Update
    rs.Bookmark = rs.LastModified
    AddCompanyByName = rs!CompanyID
    rs.Close
End Function

Public Function AddWorkgroupByName(ByVal coId As Long, ByVal nm As String) As Long
    Dim rs As DAO.Recordset
    nm = Trim$(nm)
    If Len(nm) = 0 Or coId = 0 Then Exit Function
    Set rs = CurrentDb.OpenRecordset("tblWorkgroup", dbOpenDynaset)
    rs.AddNew
    rs!CompanyID = coId
    rs!WorkgroupName = nm
    rs!Active = True
    rs.Update
    rs.Bookmark = rs.LastModified
    AddWorkgroupByName = rs!WorkgroupID
    rs.Close
End Function

Public Function CompanyIdForName(ByVal nm As String) As Variant
    nm = Trim$(nm)
    If Len(nm) = 0 Then
        CompanyIdForName = Null
    Else
        CompanyIdForName = DLookup("CompanyID", "tblCompany", _
            "CompanyName='" & Replace(nm, "'", "''") & "'")
    End If
End Function

Public Function WorkgroupRowSourceFor(ByVal coId As Variant) As String
    WorkgroupRowSourceFor = "SELECT WorkgroupID, WorkgroupName FROM tblWorkgroup " & _
        "WHERE Active=True AND CompanyID=" & Nz(coId, 0) & " ORDER BY WorkgroupName;"
End Function

' Company combo AfterUpdate core: sync CompanyID from the canonical name the
' picker just wrote into the free-text Company field, drop any workgroup that
' belongs to a different company, refilter the workgroup combo.
Public Sub SyncCompanyPick(frm As Form)
    frm!CompanyID = CompanyIdForName(Nz(frm!Company, ""))
    If Not IsNull(frm!WorkgroupID) Then
        If Nz(DLookup("CompanyID", "tblWorkgroup", _
            "WorkgroupID=" & Nz(frm!WorkgroupID, 0)), -1) <> Nz(frm!CompanyID, -2) Then
            frm!WorkgroupID = Null
        End If
    End If
    frm.Controls("cboWorkgroup").RowSource = WorkgroupRowSourceFor(frm!CompanyID)
End Sub

' NotInList cores, separated from the MsgBox so both branches are testable.
Public Function CompanyNotInListCore(ByVal NewData As String, ByVal confirmed As Boolean) As Integer
    If confirmed Then
        AddCompanyByName NewData
        CompanyNotInListCore = acDataErrAdded
    Else
        CompanyNotInListCore = acDataErrContinue
    End If
End Function

Public Function WorkgroupNotInListCore(ByVal coId As Variant, ByVal NewData As String, ByVal confirmed As Boolean) As Integer
    If Nz(coId, 0) = 0 Then
        WorkgroupNotInListCore = acDataErrContinue
        Exit Function
    End If
    If confirmed Then
        AddWorkgroupByName CLng(coId), NewData
        WorkgroupNotInListCore = acDataErrAdded
    Else
        WorkgroupNotInListCore = acDataErrContinue
    End If
End Function

