'==================================================================
' Site Control Database - Provisioning Module (site identity lives in tblConfig)
'------------------------------------------------------------------
' HOW TO RUN (new post, EMPTY database only):
'   Open the drop-in master, press Alt+F11, then Ctrl+G, type
'   SetupNewSite and press Enter.
'
' WHAT IT BUILDS vs WHAT SHIPS PREBUILT:
'   Builds: tblDailyLog + tblAgreementLog (drop & recreate - the ONLY
'   destructive step, guarded below), relations, qryOnSite /
'   qryCheckOut / qryLogView, frmActivity / frmSearch / frmMain and
'   the mcr* menu macros - each ONLY IF MISSING.
'   Ships PREBUILT, never rebuilt here (no builder by design):
'   rptMuster, rptMusterSummary, the qryMusterBase/Crew/CrewCounts/
'   CrewSized/qryMuster chain + qryMusterSummary, tblConfig,
'   tblCompany, tblWorkgroup, and the PICKER-WIRED frmCheckIn.
'   (BuildCheckInForm fires only on a bare file and produces the old
'   pickerless layout - the drop-in's frmCheckIn must not be deleted.)
'
' EVERY builder is SKIP-IF-EXISTS: a provisioning run never overwrites
' an existing object. LastBuildLog() reports created vs skipped. To
' force a rebuild of one object, delete that object first, deliberately.
'
' SetupNewSite deletes and rebuilds the two log tables, so it REFUSES
' to run if either table contains ANY rows - new-site provisioning is
' for an EMPTY database only. The refusal is a hard stop, not a prompt.
'==================================================================

Option Compare Database
Option Explicit
Private mRebuildOK As Boolean   ' SC_Build rebuild guard (see GuardRebuild)

' ----- FALLBACKS ONLY: live values come from tblConfig (ExportFolder /
' TemplatePath / ExportFilePrefix) via Cfg(); these consts apply when config is absent -----
Public Const EXPORT_FOLDER As String = "C:\SiteControl\Exports\"
' The blank master workbook (all formulas + Data + Muster tabs). The daily
' export COPIES this, clears B7 down, and fills in the previous day's rows.
Public Const TEMPLATE_PATH As String = "C:\SiteControl\Exports\Template.xlsx"
' --------------------------------------------------------

' ----- provisioning log: what the last run created vs skipped -----
' File-based on purpose: builders that write form code (AddFromString)
' reset ALL module-level variables, so an in-memory log does not survive
' a provisioning run. The file does.
Private Function BuildLogPath() As String
    BuildLogPath = Environ$("TEMP") & "\SiteControl_provision.log"
End Function

Private Sub ResetBuildLog()
    On Error Resume Next
    Kill BuildLogPath()
    On Error GoTo 0
End Sub

Private Sub BLog(ByVal s As String)
    Dim f As Integer
    f = FreeFile
    Open BuildLogPath() For Append As #f
    Print #f, s
    Close #f
    Debug.Print "[provision] " & s
End Sub

Public Function LastBuildLog() As String
    Dim f As Integer, s As String, ln As String
    If Len(dir$(BuildLogPath())) = 0 Then Exit Function
    f = FreeFile
    Open BuildLogPath() For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        s = s & ln & vbCrLf
    Loop
    Close #f
    LastBuildLog = s
End Function

Private Function FormExists(ByVal fName As String) As Boolean
    Dim o As AccessObject
    For Each o In CurrentProject.AllForms
        If StrComp(o.Name, fName, vbTextCompare) = 0 Then FormExists = True: Exit Function
    Next o
End Function

'==================================================================
' NEW-SITE PROVISIONING. Refuses to run unless BOTH log tables are
' empty. Every builder below is SKIP-IF-EXISTS, so on the shipped
' drop-in master (empty tables, everything else prebuilt) this run
' rebuilds the log tables and touches nothing else - in particular it
' must NEVER replace the picker-wired frmCheckIn, rptMuster/
' rptMusterSummary, the muster query chain, tblConfig, tblCompany or
' tblWorkgroup. LastBuildLog() shows what was created vs skipped.
'==================================================================
Public Sub SetupNewSite(Optional ByVal Silent As Boolean = False)
    If Not GuardRebuild("SetupNewSite") Then Exit Sub
    On Error GoTo fail
    If Not EnsureEmptyForSetup("SetupNewSite", Silent) Then Exit Sub
    ResetBuildLog
    BuildTables
    BuildRelationship
    BuildQueries
    BuildCheckInForm
    BuildCheckOutForm
    BuildActivityForm
    BuildSearchForm
    BuildMainMenu
    SetStartupForm "frmMain"
    If Not Silent Then
        MsgBox "New-site setup complete." & vbCrLf & vbCrLf & _
               "Created vs skipped:" & vbCrLf & LastBuildLog() & vbCrLf & _
               "Next: seed tblConfig (SiteName etc.) and load the roster " & _
               "per the Setup Doc.", _
               vbInformation, Cfg("AppTitle", "Site Control DEMO")
    End If
    Exit Sub
fail:
    If Silent Then
        Err.Raise Err.Number, "SetupNewSite", Err.Description
    Else
        MsgBox "Setup error " & Err.Number & ": " & Err.Description, vbCritical
    End If
End Sub

' Hard stop: both log tables must be empty (or absent) before any
' table-dropping build runs. Called by SetupNewSite AND by BuildTables
' itself, so the destructive path is guarded even when a routine is
' invoked directly from the Immediate window. Silent=True raises
' (automation-friendly); Silent=False shows the refusal and returns.
Private Function EnsureEmptyForSetup(caller As String, Silent As Boolean) As Boolean
    Dim db As DAO.Database, nDaily As Long, nAgree As Long
    Set db = CurrentDb
    If TableExists(db, "tblDailyLog") Then nDaily = DCount("*", "tblDailyLog")
    If TableExists(db, "tblAgreementLog") Then nAgree = DCount("*", "tblAgreementLog")
    If nDaily = 0 And nAgree = 0 Then
        EnsureEmptyForSetup = True
        Exit Function
    End If
    Dim msg As String
    msg = caller & " REFUSED: this database contains live data (" & _
          nDaily & " visit rows in tblDailyLog, " & nAgree & _
          " roster rows in tblAgreementLog). New-site setup runs against " & _
          "an EMPTY database only. Nothing was changed. If you are " & _
          "provisioning a new post, start from the empty master copy."
    If Silent Then
        Err.Raise vbObjectError + 507, caller, msg
    Else
        MsgBox msg, vbCritical, "New-site setup refused"
    End If
End Function

'==================================================================
' TABLES
'==================================================================
Private Sub BuildTables()
    Dim db As DAO.Database
    Set db = CurrentDb

    ' hard stop against live data even if called directly (raises)
    If Not EnsureEmptyForSetup("BuildTables", True) Then Exit Sub
    BLog "rebuilt tblDailyLog + tblAgreementLog (empty; the one destructive step)"

    ' TableDefs.Delete refuses to drop a table that participates in a
    ' relationship (and DropTable's On Error Resume Next would hide that,
    ' making the CREATE fail with 'already exists'). Drop them first;
    ' BuildRelationship re-creates every one it needs afterwards.
    DropRelationsFor db, "tblDailyLog"
    DropRelationsFor db, "tblAgreementLog"

    DropTable db, "tblDailyLog"      ' drop child first (FK)
    DropTable db, "tblAgreementLog"

    ' fail LOUDLY if a drop silently failed (an open recordset/datasheet can
    ' hold a table; the old code then died with a cryptic 3010 at CREATE)
    If TableExists(db, "tblDailyLog") Or TableExists(db, "tblAgreementLog") Then
        Err.Raise vbObjectError + 508, "BuildTables", _
            "Could not drop the old log tables - something still has them open. " & _
            "Close every form and datasheet, then run SetupNewSite again."
    End If

    ' ---- tblAgreementLog : the ~900-person roster ----
    db.Execute "CREATE TABLE tblAgreementLog (" & _
        "AgreementID AUTOINCREMENT PRIMARY KEY, " & _
        "LastName TEXT(60), " & _
        "FirstName TEXT(60), " & _
        "Company TEXT(60), " & _
        "Position TEXT(60), " & _
        "PhoneNumber TEXT(30), " & _
        "DateSigned DATETIME, " & _
        "SiteSupervisor TEXT(60), " & _
        "CompanyID LONG, " & _
        "WorkgroupID LONG, " & _
        "Notes TEXT(255) )", dbFailOnError

    ' ---- tblDailyLog : the live on-site sheet ----
    db.Execute "CREATE TABLE tblDailyLog (" & _
        "LogID AUTOINCREMENT PRIMARY KEY, " & _
        "AgreementID LONG, " & _
        "LastName TEXT(60), " & _
        "FirstName TEXT(60), " & _
        "Company TEXT(60), " & _
        "Position TEXT(60), " & _
        "PhoneNumber TEXT(30), " & _
        "TimeIn DATETIME, " & _
        "TimeOut DATETIME, " & _
        "SignOutDate DATETIME, " & _
        "TimeOutUnknown YESNO, " & _
        "VisitDate DATETIME, " & _
        "Purpose TEXT(120), " & _
        "TruckNumber TEXT(30), " & _
        "GroupID LONG, " & _
        "MissingOrientation YESNO, " & _
        "CompanyID LONG, " & _
        "WorkgroupID LONG, " & _
        "Notes TEXT(255) )", dbFailOnError

    ' index on AgreementID for fast lookup
    db.Execute "CREATE INDEX idxAgID ON tblDailyLog (AgreementID)", dbFailOnError
    ' company/workgroup lookups (the muster chain joins on these)
    db.Execute "CREATE INDEX idxDailyCompanyID ON tblDailyLog (CompanyID)", dbFailOnError
    db.Execute "CREATE INDEX idxDailyWorkgroupID ON tblDailyLog (WorkgroupID)", dbFailOnError
    db.Execute "CREATE INDEX idxAgreeCompanyID ON tblAgreementLog (CompanyID)", dbFailOnError
    db.Execute "CREATE INDEX idxAgreeWorkgroupID ON tblAgreementLog (WorkgroupID)", dbFailOnError

    AddMilitaryFields
    SetDisplayFormats
End Sub

'==================================================================
' Calculated display columns: 4-digit military time (0500, 1730) with
' a guaranteed leading zero. The field Format property "hhnn" drops the
' leading zero in the datasheet, and Format() isn't allowed in a
' calculated column - so we pad with string functions instead. The raw
' TimeIn/TimeOut datetime fields stay (hidden) for all the date logic.
' Safe to re-run on a populated DB.
'==================================================================
Public Sub AddMilitaryFields()
    If Not GuardRebuild("AddMilitaryFields") Then Exit Sub
    Dim db As DAO.Database, td As DAO.TableDef, f As DAO.Field2
    Set db = CurrentDb
    Set td = db.TableDefs("tblDailyLog")
    DropField td, "TimeInMil"
    DropField td, "TimeOutMil"
    Set f = td.CreateField("TimeInMil")
    f.Expression = "IIf(IsNull([TimeIn]),Null,Right(""0"" & Hour([TimeIn]),2) & Right(""0"" & Minute([TimeIn]),2))"
    td.Fields.Append f
    Set f = td.CreateField("TimeOutMil")
    f.Expression = "IIf(IsNull([TimeOut]),Null,IIf([TimeOutUnknown]=True,""?"",Right(""0"" & Hour([TimeOut]),2) & Right(""0"" & Minute([TimeOut]),2)))"
    td.Fields.Append f
End Sub

Private Sub DropField(td As DAO.TableDef, fName As String)
    On Error Resume Next
    td.Fields.Delete fName
    On Error GoTo 0
End Sub

'==================================================================
' Display formats + column widths for the date/time fields, so the
' datasheet shows them instead of "#######" (too-narrow columns).
' Safe to re-run on a populated DB - only changes display properties.
'==================================================================
Public Sub SetDisplayFormats()
    If Not GuardRebuild("SetDisplayFormats") Then Exit Sub
    Dim db As DAO.Database
    Set db = CurrentDb
    ' Military 4-digit time is shown via the calculated TimeInMil/TimeOutMil
    ' columns (guaranteed leading zero). The raw datetime fields are hidden.
    ' EDITABLE times: show the real TimeIn/TimeOut (hh:nn, 24-hour) so they can
    ' be corrected. Calculated Mil columns are read-only, so they're hidden in
    ' the table (still used for the no-colon display in Search results).
    ' Datasheets show the full DATE deliberately: a 1899-12-30 coercion from a
    ' bare typed time is invisible as "10:21" but obvious as "12/30/1899 10:21".
    SetFldProp db, "tblDailyLog", "TimeIn", "Format", dbText, "mm/dd/yyyy hh:nn"
    SetFldProp db, "tblDailyLog", "TimeIn", "Caption", dbText, "Time In"
    SetFldProp db, "tblDailyLog", "TimeIn", "ColumnHidden", dbBoolean, False
    SetFldProp db, "tblDailyLog", "TimeIn", "ColumnWidth", dbInteger, 2100
    SetFldProp db, "tblDailyLog", "TimeOut", "Format", dbText, "mm/dd/yyyy hh:nn"
    SetFldProp db, "tblDailyLog", "TimeOut", "Caption", dbText, "Time Out"
    SetFldProp db, "tblDailyLog", "TimeOut", "ColumnHidden", dbBoolean, False
    SetFldProp db, "tblDailyLog", "TimeOut", "ColumnWidth", dbInteger, 2100
    SetFldProp db, "tblDailyLog", "TimeOutUnknown", "Caption", dbText, "Time Unknown?"
    SetFldProp db, "tblDailyLog", "TimeOutUnknown", "ColumnHidden", dbBoolean, False
    SetFldProp db, "tblDailyLog", "TimeOutUnknown", "ColumnWidth", dbInteger, 1300
    SetFldProp db, "tblDailyLog", "TimeInMil", "ColumnHidden", dbBoolean, True
    SetFldProp db, "tblDailyLog", "TimeOutMil", "ColumnHidden", dbBoolean, True
    SetFldProp db, "tblDailyLog", "VisitDate", "Format", dbText, "mm/dd/yyyy"
    SetFldProp db, "tblDailyLog", "VisitDate", "Caption", dbText, "Date In"
    SetFldProp db, "tblDailyLog", "VisitDate", "ColumnWidth", dbInteger, 1500
    SetFldProp db, "tblDailyLog", "SignOutDate", "Format", dbText, "mm/dd/yyyy"
    SetFldProp db, "tblDailyLog", "SignOutDate", "Caption", dbText, "Sign-Out Date"
    SetFldProp db, "tblDailyLog", "SignOutDate", "ColumnWidth", dbInteger, 1600
    SetFldProp db, "tblAgreementLog", "DateSigned", "Format", dbText, "mm/dd/yyyy"
    SetFldProp db, "tblAgreementLog", "DateSigned", "ColumnWidth", dbInteger, 1500

    ' Reorder tblDailyLog datasheet: Name, Company, Date In, Time In, Time Out,
    ' Sign-Out Date, Purpose, Truck, Notes... (each date/time its own column)
    ReorderDailyLog db
End Sub

Private Sub ReorderDailyLog(db As DAO.Database)
    On Error Resume Next
    Dim td As DAO.TableDef
    Set td = db.TableDefs("tblDailyLog")
    SetOrd td, "LogID", 0
    SetOrd td, "LastName", 1
    SetOrd td, "FirstName", 2
    SetOrd td, "Company", 3
    SetOrd td, "VisitDate", 4
    SetOrd td, "TimeIn", 5
    SetOrd td, "TimeOut", 6
    SetOrd td, "TimeOutUnknown", 7
    SetOrd td, "SignOutDate", 8
    SetOrd td, "Purpose", 9
    SetOrd td, "TruckNumber", 10
    SetOrd td, "Notes", 11
    SetOrd td, "MissingOrientation", 12
    SetOrd td, "TimeInMil", 13
    SetOrd td, "TimeOutMil", 14
    SetOrd td, "AgreementID", 15
    SetOrd td, "Position", 16
    SetOrd td, "PhoneNumber", 17
    SetOrd td, "GroupID", 18
    On Error GoTo 0
End Sub

Private Sub SetOrd(td As DAO.TableDef, fld As String, pos As Integer)
    On Error Resume Next
    td.Fields(fld).OrdinalPosition = pos
    On Error GoTo 0
End Sub

Private Sub SetFldProp(db As DAO.Database, tbl As String, fld As String, _
                       propName As String, propType As Integer, val As Variant)
    Dim f As DAO.Field
    Set f = db.TableDefs(tbl).Fields(fld)
    On Error Resume Next
    f.Properties(propName).Value = val
    If Err.Number <> 0 Then
        Err.Clear
        f.Properties.Append f.CreateProperty(propName, propType, val)
    End If
    On Error GoTo 0
End Sub

Private Sub DropTable(db As DAO.Database, tName As String)
    On Error Resume Next
    db.TableDefs.Delete tName
    On Error GoTo 0
End Sub

'==================================================================
' RELATIONSHIP  (tblAgreementLog 1--* tblDailyLog)
'==================================================================
Private Sub BuildRelationship()
    Dim db As DAO.Database, rel As DAO.Relation
    Set db = CurrentDb
    If RelExists(db, "relAgreementDaily") Then
        BLog "skipped relAgreementDaily (already exists)"
    Else
        Set rel = db.CreateRelation("relAgreementDaily", "tblAgreementLog", "tblDailyLog")
        rel.Attributes = dbRelationDontEnforce  ' don't enforce: gate must allow manual/flagged check-ins
        rel.Fields.Append rel.CreateField("AgreementID")
        rel.Fields("AgreementID").ForeignName = "AgreementID"
        db.Relations.Append rel
        BLog "created relAgreementDaily"
    End If

    ' company/workgroup relations (dbRelationDontEnforce, like the rest).
    ' Guarded: on a bare file without the prebuilt company tables, skip.
    If TableExists(db, "tblCompany") Then
        EnsureRel db, "relCompanyDaily", "tblCompany", "tblDailyLog", "CompanyID"
        EnsureRel db, "relCompanyAgreement", "tblCompany", "tblAgreementLog", "CompanyID"
    End If
    If TableExists(db, "tblWorkgroup") Then
        EnsureRel db, "relWorkgroupDaily", "tblWorkgroup", "tblDailyLog", "WorkgroupID"
        EnsureRel db, "relWorkgroupAgreement", "tblWorkgroup", "tblAgreementLog", "WorkgroupID"
    End If
End Sub

Private Sub EnsureRel(db As DAO.Database, relName As String, parentTbl As String, childTbl As String, fld As String)
    If RelExists(db, relName) Then
        BLog "skipped " & relName & " (already exists)"
        Exit Sub
    End If
    Dim rel As DAO.Relation
    Set rel = db.CreateRelation(relName, parentTbl, childTbl)
    rel.Attributes = dbRelationDontEnforce
    rel.Fields.Append rel.CreateField(fld)
    rel.Fields(fld).ForeignName = fld
    db.Relations.Append rel
    BLog "created " & relName
End Sub

Private Sub DropRelationsFor(db As DAO.Database, ByVal tName As String)
    Dim i As Long
    For i = db.Relations.Count - 1 To 0 Step -1
        If StrComp(db.Relations(i).Table, tName, vbTextCompare) = 0 Or _
           StrComp(db.Relations(i).ForeignTable, tName, vbTextCompare) = 0 Then
            BLog "dropped relation " & db.Relations(i).Name & " (references " & tName & ")"
            db.Relations.Delete db.Relations(i).Name
        End If
    Next i
End Sub

Private Function RelExists(db As DAO.Database, ByVal relName As String) As Boolean
    Dim r As DAO.Relation
    On Error Resume Next
    Set r = db.Relations(relName)
    RelExists = (Err.Number = 0) And (Not r Is Nothing)
    On Error GoTo 0
End Function

'==================================================================
' QUERIES -- on-site / check-out / log-view (muster chain ships prebuilt)
'==================================================================
Public Sub BuildQueries()
    If Not GuardRebuild("BuildQueries") Then Exit Sub
    Dim db As DAO.Database
    Set db = CurrentDb

    ' Coalescing LEFT JOIN to the roster: a row entered code-free (combo stores
    ' AgreementID only, no denormalized name) shows the roster's name/company;
    ' a denormalized row (typed/imported) uses its own. Output column names are
' unchanged so downstream consumers keep binding.  NM = no-macro friendly.
' (The unified muster has its own prebuilt query chain: qryMusterBase ->
'  qryMusterCrew -> qryMusterCrewCounts -> qryMuster; not rebuilt here.)
    Dim src As String
    src = " FROM tblDailyLog AS d LEFT JOIN tblAgreementLog AS a ON d.AgreementID = a.AgreementID "
    Dim col As String
    col = "Nz(d.LastName,a.LastName) AS LastName, Nz(d.FirstName,a.FirstName) AS FirstName, Nz(d.Company,a.Company) AS Company"

    ' Currently-on-site list
    MakeQuery db, "qryOnSite", _
        "SELECT d.LogID, " & col & ", d.TimeIn" & src & _
        "WHERE d.TimeOut IS NULL " & _
        "ORDER BY Nz(d.LastName,a.LastName), Nz(d.FirstName,a.FirstName);"

    ' On-site people with an EDITABLE Time Out (code-free check-out): the name
    ' columns are read-only (Nz/join) but d.TimeOut / d.TimeOutUnknown are base
    ' fields the operator can type into on a datasheet. Type a time to sign out.
    MakeQuery db, "qryCheckOut", _
        "SELECT d.LogID, Nz(d.LastName,a.LastName) AS [Last Name], Nz(d.FirstName,a.FirstName) AS [First Name], " & _
        "Nz(d.Company,a.Company) AS Company, d.VisitDate AS [Date In], d.TimeIn AS [Time In], " & _
        "d.TimeOut AS [Time Out], d.TimeOutUnknown AS [Unknown]" & src & _
        "WHERE d.TimeOut IS NULL ORDER BY Nz(d.LastName,a.LastName), Nz(d.FirstName,a.FirstName);"

    ' Full browsable/searchable log view (datasheet form binds to this; the
    ' operator uses Access's built-in column filters - no macros needed).
    MakeQuery db, "qryLogView", _
        "SELECT d.VisitDate AS [Date In], Nz(d.LastName,a.LastName) AS [Last Name], " & _
        "Nz(d.FirstName,a.FirstName) AS [First Name], Nz(d.Company,a.Company) AS Company, " & _
        "d.TimeInMil AS [Time In], d.TimeOutMil AS [Time Out], d.TruckNumber AS [Truck], " & _
        "d.Purpose, d.Notes, d.LogID" & src & _
        "ORDER BY d.VisitDate DESC, d.TimeIn DESC;"

    ' Detector for the 1899 date-less-time coercion: any date part before
    ' 2000 is corrupt (zero legitimate pre-2000 values exist in this log).
    MakeQuery db, "qryBadDates", _
        "SELECT LogID, VisitDate, TimeIn, TimeOut, SignOutDate FROM tblDailyLog " & _
        "WHERE (TimeIn Is Not Null AND TimeIn<#1/1/2000#) " & _
        "OR (TimeOut Is Not Null AND TimeOut<#1/1/2000#) " & _
        "OR (VisitDate Is Not Null AND VisitDate<#1/1/2000#) " & _
        "OR (SignOutDate Is Not Null AND SignOutDate<#1/1/2000#);"
End Sub


Private Sub MakeQuery(db As DAO.Database, qName As String, sql As String)
    If QueryExists(db, qName) Then
        BLog "skipped " & qName & " (already exists)"
        Exit Sub
    End If
    db.CreateQueryDef qName, sql
    BLog "created " & qName
End Sub

Private Function QueryExists(db As DAO.Database, ByVal qName As String) As Boolean
    Dim q As DAO.QueryDef
    On Error Resume Next
    Set q = db.QueryDefs(qName)
    QueryExists = (Err.Number = 0) And (Not q Is Nothing)
    On Error GoTo 0
End Function


'==================================================================
' DAILY EXCEL EXPORT ("midnight button")
'------------------------------------------------------------------
' Copies the MASTER template (all formulas + Data + Muster tabs),
' clears the Daily Log data region (B7 down - keeps the # column A
' and the OnsiteRank formula in K), and writes the PREVIOUS DAY's
' activity into it: every visit that touched that day - prior-day
' holdovers still on site, plus all check-ins and check-outs during
' the day. Saves as <ExportFilePrefix>M-D-YYYY.xlsx for that day.
' The Data/Muster tab TODAY() formulas are pinned to the archived
' date so the saved file's counts stay correct when reopened later.
'------------------------------------------------------------------
' Optional forDay lets you re-export a specific date (testing/redo);
' omitted = the day that just ended (Date - 1).
'==================================================================
Public Sub ExportDailyLog(Optional ByVal Silent As Boolean = False, _
                          Optional ByVal forDay As Variant)
    On Error GoTo fail
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim xl As Object, wb As Object, ws As Object
    Dim sql As String, theDay As Date, dEnd As Date, r As Long, n As Long
    Dim nOnsite As Long, fName As String, dLit As String, eLit As String
    Dim sh As Object, hh As Integer, mm As Integer
    Dim calcOld As Variant   ' Excel calculation mode to restore (see fail:)

    If IsMissing(forDay) Then theDay = Date - 1 Else theDay = CDate(forDay)
    dEnd = theDay + 1

    ' Template comes from INSIDE the database (self-contained); falls back to disk.
    Dim tmplPath As String
    tmplPath = GetWorkingTemplate()
    If Len(tmplPath) = 0 Or dir(tmplPath) = "" Then
        If Not Silent Then MsgBox "No template available." & vbCrLf & vbCrLf & _
            "Embed one with:  LoadTemplateIntoDB" & vbCrLf & _
            "(or place the template workbook at " & Cfg("TemplatePath", TEMPLATE_PATH) & ")", vbCritical, "Daily Export"
        Exit Sub
    End If

    ' Visit OVERLAPS the day = on site at any point during it:
    '   checked in before end of day  AND  (still on site OR left on/after day start)
    dLit = "#" & Format(theDay, "mm\/dd\/yyyy") & "#"
    eLit = "#" & Format(dEnd, "mm\/dd\/yyyy") & "#"
    sql = "SELECT LastName, FirstName, Company, TimeIn, Purpose, VisitDate, " & _
          "TimeOut, TimeOutUnknown, TruckNumber, Notes " & _
          "FROM tblDailyLog " & _
          "WHERE TimeIn < " & eLit & " AND (TimeOut Is Null OR TimeOut >= " & dLit & ") " & _
          "ORDER BY TimeIn;"

    Set db = CurrentDb
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(tmplPath)   ' open template copy; SaveAs leaves source untouched
    Set ws = wb.Sheets("Daily Log")

    ' De-brand: operator + site header cells come from config. A1 falls back
    ' to whatever the embedded template already holds; A2 is only rewritten
    ' when a SiteName is configured.
    Dim siteNm As String
    ws.Range("A1").Value = Cfg("OperatorName", ws.Range("A1").Value)
    siteNm = Cfg("SiteName", "")
    If Len(siteNm) > 0 Then ws.Range("A2").Value = siteNm & " Site Control Daily Log"

    ' clear the data region only (keep col A '#' and col K OnsiteRank formula)
    ws.Range("B7:J2006").ClearContents

    ' ONE array assignment instead of ~9 writes x N rows: each per-cell write
    ' made Excel recalculate the template's formula tabs (~75 ms/row, 95% of
    ' an 18-24s export - measured 2026-08-17). Same expressions, same columns
    ' B..J; Nulls stay empty cells in both shapes.
    Dim arr() As Variant, i As Long
    n = 0: nOnsite = 0
    If Not rs.EOF Then
        rs.MoveLast: rs.MoveFirst              ' snapshot: RecordCount valid after MoveLast
        n = rs.RecordCount
        ReDim arr(1 To n, 1 To 9)
        i = 0
        Do While Not rs.EOF
            i = i + 1
            arr(i, 1) = rs!LastName & ""
            arr(i, 2) = rs!FirstName & ""
            arr(i, 3) = rs!Company & ""
            If Not IsNull(rs!TimeIn) Then arr(i, 4) = Hour(rs!TimeIn) * 100 + Minute(rs!TimeIn)   ' military HHMM number
            arr(i, 5) = rs!Purpose & ""
            If Not IsNull(rs!VisitDate) Then arr(i, 6) = CDate(rs!VisitDate)
            If IsNull(rs!TimeOut) Then
                nOnsite = nOnsite + 1                               ' still on site -> Time Out blank
            ElseIf rs!TimeOutUnknown = True Then
                arr(i, 7) = "?"                                    ' off site, time unknown
            Else
                arr(i, 7) = Hour(rs!TimeOut) * 100 + Minute(rs!TimeOut)
            End If
            arr(i, 8) = rs!TruckNumber & ""
            arr(i, 9) = rs!Notes & ""
            rs.MoveNext
        Loop
        xl.ScreenUpdating = False
        calcOld = xl.Calculation
        xl.Calculation = -4135                                     ' xlCalculationManual
        ws.Range("B7").Resize(n, 9).Value = arr
        xl.Calculation = calcOld                                   ' recalc ONCE, before the pin/save
        xl.ScreenUpdating = True
        calcOld = Empty                                            ' restored - fail: needn't redo it
    End If
    rs.Close
    Set rs = Nothing   ' so the fail: cleanup never re-closes a closed recordset (secondary 3420)

    ' Pin TODAY() -> the archived date on every sheet so the saved file's
    ' Data-tab hourly counts and any date-driven cells stay correct forever.
    Dim datePin As String
    datePin = "DATE(" & Year(theDay) & "," & Month(theDay) & "," & Day(theDay) & ")"
    On Error Resume Next   ' array-formula sheets may reject a partial replace - harmless
    For Each sh In wb.Sheets
        sh.Cells.Replace what:="TODAY()", Replacement:=datePin, LookAt:=2, _
                         SearchOrder:=1, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False
    Next sh
    On Error GoTo fail

    Dim expFolder As String
    expFolder = Cfg("ExportFolder", EXPORT_FOLDER)
    If Right$(expFolder, 1) <> "\" Then expFolder = expFolder & "\"
    EnsureFolder expFolder
    fName = expFolder & Cfg("ExportFilePrefix", "Site-Control-") & Format(theDay, "m-d-yyyy") & ".xlsx"
    wb.SaveAs fName, 51
    wb.Close False
    xl.Quit
    Set xl = Nothing
    ' clean up the extracted temp template (never touches the disk master)
    On Error Resume Next
    If InStr(1, tmplPath, Environ$("TEMP") & "\SC_master_template", vbTextCompare) = 1 Then Kill tmplPath
    On Error GoTo fail

    If Not Silent Then
        MsgBox "Saved:" & vbCrLf & fName & vbCrLf & vbCrLf & _
               "Day archived: " & Format(theDay, "mm/dd/yyyy") & vbCrLf & _
               n & " rows (" & nOnsite & " still on site at end of day).", _
               vbInformation, "Daily Export"
    End If
    Exit Sub
fail:
    Dim eN As Long, eD As String
    eN = Err.Number: eD = Err.Description
    On Error Resume Next
    ' restore Excel state even on failure - never leave an instance (or a
    ' future reuse of it) stuck in manual calculation with a hidden screen
    If Not xl Is Nothing Then
        If Not IsEmpty(calcOld) Then xl.Calculation = calcOld Else xl.Calculation = -4105  ' xlCalculationAutomatic
        xl.ScreenUpdating = True
    End If
    If Not rs Is Nothing Then rs.Close
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    ' failed runs must not litter unique temp templates
    If InStr(1, tmplPath, Environ$("TEMP") & "\SC_master_template", vbTextCompare) = 1 Then Kill tmplPath
    If Not Silent Then MsgBox "Export error " & eN & ": " & eD, vbCritical
End Sub

' Creates every missing level of a folder path (MkDir alone only does one).
Private Sub EnsureFolder(ByVal p As String)
    Dim parts() As String, build As String, i As Long
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    parts = Split(p, "\")
    build = parts(0)                       ' drive, e.g. C:
    For i = 1 To UBound(parts)
        build = build & "\" & parts(i)
        ' vbHidden+vbSystem: Dir() with vbDirectory alone misses HIDDEN
        ' ancestors (e.g. AppData) and the MkDir then dies with error 75 -
        ' measured 2026-08-17; this killed every export under such a path.
        If dir(build, vbDirectory + vbHidden + vbSystem) = "" Then
            On Error Resume Next
            MkDir build       ' tolerate attribute/race edges; a genuinely
            On Error GoTo 0   ' missing folder still surfaces at SaveAs
        End If
    Next i
End Sub

'==================================================================
' EMBEDDED TEMPLATE - makes the .accdb self-contained & portable.
' The master workbook is stored INSIDE the database (attachment),
' so the file works anywhere with no external template needed.
'------------------------------------------------------------------
' LoadTemplateIntoDB  - embed/refresh the master (run once on laptop;
'                       pass a path, or it uses TEMPLATE_PATH).
' GetWorkingTemplate  - used by the export: extracts the embedded
'                       copy to TEMP and returns it; else disk path.
'==================================================================
Public Sub LoadTemplateIntoDB(Optional ByVal srcPath As String = "", _
                              Optional ByVal Silent As Boolean = False)
    On Error GoTo fail
    Dim src As String
    src = srcPath
    If Len(src) = 0 Then src = Cfg("TemplatePath", TEMPLATE_PATH)
    If dir(src) = "" Then
        If Not Silent Then MsgBox "Template file not found:" & vbCrLf & src, vbCritical, "Embed template"
        Exit Sub
    End If
    EnsureTemplateTable
    Dim db As DAO.Database, rs As DAO.Recordset, rsAtt As DAO.Recordset2
    Set db = CurrentDb
    db.Execute "DELETE FROM tblTemplate", dbFailOnError
    Set rs = db.OpenRecordset("tblTemplate", dbOpenDynaset)
    rs.AddNew
    rs!id = 1
    Set rsAtt = rs.Fields("TemplateFile").Value
    rsAtt.AddNew
    rsAtt.Fields("FileData").LoadFromFile src
    rsAtt.Update
    rs.Update
    rs.Close
    If Not Silent Then MsgBox "Master template embedded in the database (" & FileLen(src) & " bytes)." & vbCrLf & vbCrLf & _
        "The .accdb is now self-contained - copy it anywhere and the Midnight Export works with no external file.", _
        vbInformation, "Embed template"
    Exit Sub
fail:
    If Not Silent Then MsgBox "Embed-template error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

Private Sub EnsureTemplateTable()
    Dim db As DAO.Database, td As DAO.TableDef
    Set db = CurrentDb
    If TableExists(db, "tblTemplate") Then Exit Sub
    Set td = db.CreateTableDef("tblTemplate")
    td.Fields.Append td.CreateField("ID", dbLong)
    td.Fields.Append td.CreateField("TemplateFile", dbAttachment)
    db.TableDefs.Append td
End Sub

Private Function GetWorkingTemplate() As String
    On Error GoTo useDisk
    Dim db As DAO.Database, rs As DAO.Recordset, rsAtt As DAO.Recordset2, tmp As String
    Set db = CurrentDb
    If Not TableExists(db, "tblTemplate") Then GoTo useDisk
    Set rs = db.OpenRecordset("SELECT * FROM tblTemplate", dbOpenSnapshot)
    If rs.EOF Then rs.Close: GoTo useDisk
    Set rsAtt = rs.Fields("TemplateFile").Value
    If rsAtt.EOF Then rs.Close: GoTo useDisk
    ' Unique name per run: the old fixed name died with error 70 (permission
    ' denied) if a crashed Excel still held the previous run's file.
    tmp = Environ$("TEMP") & "\SC_master_template_" & Format(Now, "yyyymmddhhnnss") & "_" & (CLng(Timer * 100) Mod 10000) & ".xlsx"
    On Error Resume Next
    If dir(tmp) <> "" Then Kill tmp
    On Error GoTo useDisk
    rsAtt.Fields("FileData").SaveToFile tmp
    rs.Close
    GetWorkingTemplate = tmp
    Exit Function
useDisk:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    GetWorkingTemplate = Cfg("TemplatePath", TEMPLATE_PATH)
End Function

Private Function TableExists(db As DAO.Database, tName As String) As Boolean
    Dim t As DAO.TableDef
    On Error Resume Next
    Set t = db.TableDefs(tName)
    TableExists = (Err.Number = 0) And (Not t Is Nothing)
    On Error GoTo 0
End Function



'==================================================================
' PHASE 3: FULL CHECK-IN / CHECK-OUT FORMS (combo + code-behind)
' Called by SetupNewSite, and safe to re-run standalone any time:
'   BuildPhase3
' Builds frmCheckIn ONLY IF MISSING (the drop-in ships it prebuilt,
' picker-wired) and removes the legacy frmCheckOut. Never touches data.
'==================================================================
Public Sub BuildPhase3(Optional ByVal Silent As Boolean = False)
    If Not GuardRebuild("BuildPhase3") Then Exit Sub
    On Error GoTo fail
    BuildCheckInForm
    BuildCheckOutForm
    If Not Silent Then
        MsgBox "Check-in and check-out forms rebuilt (auto-fill combo, " & _
               "orientation flag, stamp-out list).", _
               vbInformation, Cfg("AppTitle", "Site Control DEMO")
    End If
    Exit Sub
fail:
    If Silent Then
        Err.Raise Err.Number, "BuildPhase3", Err.Description
    Else
        MsgBox "Phase 3 build error " & Err.Number & ": " & Err.Description, vbCritical
    End If
End Sub

'------------------------------------------------------------------
' CHECK-IN: auto-fill combo keyed on AgreementID, bound fields,
' duplicate-open-row
' warning. Opens on a fresh record (DataEntry).
'------------------------------------------------------------------
Private Sub BuildCheckInForm()
    ' SKIP-IF-EXISTS: the drop-in ships frmCheckIn PREBUILT with the company/
    ' workgroup pickers. Rebuilding here would replace it with this OLD
    ' pickerless layout. This builder fires only on a bare file.
    If FormExists("frmCheckIn") Then BLog "skipped frmCheckIn (already exists - prebuilt picker-wired version kept)": Exit Sub
    BLog "created frmCheckIn (bare-file layout, no pickers)"

    Dim frm As Form, ctl As Control, tmpName As String, Y As Long
    Set frm = CreateForm
    tmpName = frm.Name          ' capture BEFORE closing - object dies on close
    frm.RecordSource = "tblDailyLog"
    frm.Caption = "Gate Log - Sign In / Out"
    frm.DataEntry = True        ' open on a fresh record
    frm.RecordSelectors = False
    frm.ScrollBars = 0
    frm.AutoCenter = True
    frm.Width = 8520

    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, 120, 6600, 420)
    ctl.Caption = "GATE LOG - SIGN IN / OUT"
    ctl.FontSize = 14: ctl.FontBold = True

    ' ---- the auto-fill combo (type-to-complete + dropdown) ----
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, 690, 1320, 300)
    ctl.Caption = "Type last name:"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acComboBox, acDetail, , , 1560, 660, 4080, 330)
    ctl.Name = "cboFind"
    ctl.RowSource = "SELECT AgreementID, LastName, FirstName, Company " & _
                    "FROM tblAgreementLog ORDER BY LastName, FirstName;"
    ctl.ColumnCount = 4
    ctl.ColumnWidths = "0;1700;1440;1440"   ' hidden ID + Last + First + Company
    ctl.BoundColumn = 1
    ctl.LimitToList = True
    ctl.AfterUpdate = "[Event Procedure]"
    ctl.FontSize = 11
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 5760, 690, 2640, 300)
    ctl.Caption = "(not in list? type fields by hand + tick red flag)"
    ctl.FontSize = 8

    ' ---- bound fields ----
    Y = 1200
    AddBoundText tmpName, "LastName", "Last name:", 120, Y, 2520
    AddBoundText tmpName, "FirstName", "First name:", 4320, Y, 2400
    Y = Y + 450
    AddBoundText tmpName, "Company", "Company:", 120, Y, 2520
    AddBoundText tmpName, "Position", "Position:", 4320, Y, 2400
    Y = Y + 450
    AddBoundText tmpName, "PhoneNumber", "Phone:", 120, Y, 2520
    AddBoundText tmpName, "TruckNumber", "Truck #:", 4320, Y, 2400
    Y = Y + 450
    ' THE TWO TIME SLOTS: fill IN to sign in, fill OUT to sign out their
    ' open visit, fill BOTH to record a complete came-and-went visit.
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 1440, 300)
    ctl.Caption = "Sign IN (HHMM):"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1620, Y, 900, 330)
    ctl.Name = "txtInMil"
    ctl.AfterUpdate = "[Event Procedure]"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 2820, Y + 30, 1560, 300)
    ctl.Caption = "Sign OUT (HHMM or ?):"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 4440, Y, 900, 330)
    ctl.Name = "txtOutMil"
    ctl.AfterUpdate = "[Event Procedure]"
    ctl.FontBold = True
    Set ctl = AddBoundText(tmpName, "VisitDate", "Date:", 5520, Y, 1800)
    ctl.Format = "mm/dd/yyyy"
    ctl.DefaultValue = "=Date()"
    ctl.AfterUpdate = "[Event Procedure]"
    Y = Y + 380
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y, 8300, 280)
    ctl.Caption = "Fill IN = sign in.  Fill OUT = sign out their open visit.  Fill BOTH = complete visit in one entry."
    ctl.FontSize = 8
    Y = Y + 330
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 1440, 300)
    ctl.Caption = "(or full date/time):"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , "TimeIn", 1620, Y, 2520, 330)
    ctl.Name = "TimeIn"
    ctl.Format = "mm/dd/yyyy hh:nn"
    Y = Y + 450
    AddBoundText tmpName, "Purpose", "Purpose:", 120, Y, 6720
    Y = Y + 450
    AddBoundText tmpName, "Notes", "Notes:", 120, Y, 6720
    Y = Y + 480

    ' (MissingOrientation checkbox removed 2026-08-17 at the owner's request; the
    ' tblDailyLog column and rptMuster's NO ORIENTATION flag remain - inert.)

    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 120, Y, 3360, 480)
    ctl.Name = "btnSaveNew"
    ctl.Caption = "SAVE + NEXT PERSON"
    ctl.OnClick = "[Event Procedure]"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 3660, Y, 1800, 480)
    ctl.Name = "btnCloseMe"
    ctl.Caption = "CLOSE"
    ctl.OnClick = "[Event Procedure]"
    Y = Y + 660

    ' ---- ON SITE NOW: multi-select bulk sign-out (one screen for everything) ----
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 1800, 330)
    ctl.Caption = "ON SITE NOW:"
    ctl.FontBold = True: ctl.FontSize = 12
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1980, Y, 900, 360)
    ctl.Name = "txtOnsiteCount"
    ctl.ControlSource = "=DCount(""*"",""qryOnSite"")"
    ctl.FontBold = True: ctl.FontSize = 12
    ctl.Locked = True: ctl.TabStop = False
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 3060, Y + 60, 5400, 280)
    ctl.Caption = "click rows to select / deselect - sign out ONE or MANY at once"
    ctl.FontSize = 8
    Y = Y + 420
    Set ctl = CreateControl(tmpName, acListBox, acDetail, , , 120, Y, 8280, 3180)
    ctl.Name = "lstOnSite"
    ' Format() expressions pin the display (the raw field now carries a full
    ' date format for datasheet visibility); LogID stays column 0 - the
    ' sign-out/edit buttons index Column(0).
    ctl.RowSource = "SELECT LogID, LastName, FirstName, Company, " & _
                    "Format(TimeIn,'hh:nn') AS [Time In], Format(TimeIn,'mm/dd/yyyy') AS [Date In] " & _
                    "FROM tblDailyLog WHERE TimeOut Is Null ORDER BY LastName, FirstName;"
    ctl.ColumnCount = 6
    ctl.ColumnHeads = True
    ctl.ColumnWidths = "0;1900;1650;1900;1200;1500"
    ctl.BoundColumn = 1
    ctl.MultiSelect = 1   ' Simple: every click toggles a row
    Y = Y + 3240
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 120, Y, 3600, 480)
    ctl.Name = "btnOutSel"
    ctl.Caption = "SIGN OUT SELECTED (at now)"
    ctl.OnClick = "[Event Procedure]"
    ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 3900, Y, 2000, 480)
    ctl.Name = "btnRefresh"
    ctl.Caption = "REFRESH LIST"
    ctl.OnClick = "[Event Procedure]"
    frm.Section(acDetail).Height = Y + 660
    frm.ScrollBars = 2   ' vertical, in case of small screens

    WriteCheckInCode frm
    DoCmd.Save acForm, tmpName
    DoCmd.Close acForm, tmpName
    DoCmd.Rename "frmCheckIn", acForm, tmpName
End Sub

Private Function AddBoundText(frmName As String, fld As String, lblCap As String, _
                              X As Long, Y As Long, w As Long) As Control
    Dim lbl As Control, ctl As Control
    Set lbl = CreateControl(frmName, acLabel, acDetail, , , X, Y + 30, 1320, 300)
    lbl.Caption = lblCap
    Set ctl = CreateControl(frmName, acTextBox, acDetail, , fld, X + 1440, Y, w, 330)
    ctl.Name = fld
    Set AddBoundText = ctl
End Function

Private Sub WriteCheckInCode(frm As Form)
    Dim s As String
    s = "Private Sub cboFind_AfterUpdate()" & vbCrLf
    s = s & "    Dim id As Long" & vbCrLf
    s = s & "    If IsNull(Me.cboFind) Then Exit Sub" & vbCrLf
    s = s & "    id = Me.cboFind" & vbCrLf
    s = s & "    Me!AgreementID = id" & vbCrLf
    s = s & "    Me!LastName = DLookup(""LastName"", ""tblAgreementLog"", ""AgreementID="" & id)" & vbCrLf
    s = s & "    Me!FirstName = DLookup(""FirstName"", ""tblAgreementLog"", ""AgreementID="" & id)" & vbCrLf
    s = s & "    Me!Company = DLookup(""Company"", ""tblAgreementLog"", ""AgreementID="" & id)" & vbCrLf
    s = s & "    Me!Position = DLookup(""Position"", ""tblAgreementLog"", ""AgreementID="" & id)" & vbCrLf
    s = s & "    Me!PhoneNumber = DLookup(""PhoneNumber"", ""tblAgreementLog"", ""AgreementID="" & id)" & vbCrLf
    s = s & "    Me!VisitDate = Date" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtInMil_AfterUpdate()" & vbCrLf
    s = s & "    If Trim(Nz(Me.txtInMil, """")) = """" Then Exit Sub" & vbCrLf
    s = s & "    If Not MilOK(Me.txtInMil) Then" & vbCrLf
    s = s & "        MsgBox ""Enter the time as military HHMM (e.g. 0630, 1745)."", vbExclamation" & vbCrLf
    s = s & "        Me.txtInMil.SetFocus: Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    SetInFromMil" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtOutMil_AfterUpdate()" & vbCrLf
    s = s & "    Dim t As String" & vbCrLf
    s = s & "    t = Trim(Nz(Me.txtOutMil, """"))" & vbCrLf
    s = s & "    If t = """" Or t = ""?"" Then Exit Sub" & vbCrLf
    s = s & "    If Not MilOK(Me.txtOutMil) Then" & vbCrLf
    s = s & "        MsgBox ""Enter the sign-out time as military HHMM (e.g. 0630, 1745), or ? if unknown."", vbExclamation" & vbCrLf
    s = s & "        Me.txtOutMil.SetFocus" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub VisitDate_AfterUpdate()" & vbCrLf
    s = s & "    SetInFromMil" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub Form_Current()" & vbCrLf
    s = s & "    If Me.NewRecord Then" & vbCrLf
    s = s & "        Me.txtInMil = Null" & vbCrLf
    s = s & "        Me.txtOutMil = Null" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub SetInFromMil()" & vbCrLf
    s = s & "    Dim iv As Long" & vbCrLf
    s = s & "    If Not MilOK(Me.txtInMil) Then Exit Sub" & vbCrLf
    s = s & "    iv = CLng(Val(Me.txtInMil))" & vbCrLf
    s = s & "    Me!TimeIn = CDate(Nz(Me!VisitDate, Date)) + TimeSerial(iv \ 100, iv Mod 100, 0)" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Function MilOK(ByVal v As Variant) As Boolean" & vbCrLf
    s = s & "    Dim iv As Long" & vbCrLf
    s = s & "    If IsNull(v) Then Exit Function" & vbCrLf
    s = s & "    If Not IsNumeric(v) Then Exit Function" & vbCrLf
    s = s & "    iv = CLng(Val(v))" & vbCrLf
    s = s & "    If iv < 0 Or iv > 2359 Then Exit Function" & vbCrLf
    s = s & "    If (iv Mod 100) > 59 Then Exit Function" & vbCrLf
    s = s & "    MilOK = True" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    ' THE DISPATCHER: which slot is filled decides sign-in vs sign-out.
    s = s & "Private Sub btnSaveNew_Click()" & vbCrLf
    s = s & "    Dim hasIn As Boolean, hasOut As Boolean, wasId As Long, outTxt As String" & vbCrLf
    s = s & "    outTxt = Trim(Nz(Me.txtOutMil, """"))" & vbCrLf
    s = s & "    hasOut = (outTxt = ""?"") Or MilOK(Me.txtOutMil)" & vbCrLf
    s = s & "    hasIn = MilOK(Me.txtInMil) Or (Not IsNull(Me!TimeIn))" & vbCrLf
    s = s & "    If hasOut And Not hasIn Then" & vbCrLf
    s = s & "        DoSlotSignOut" & vbCrLf
    s = s & "        Housekeep" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If Me.Dirty Then" & vbCrLf
    s = s & "        If Not hasIn Then" & vbCrLf
    s = s & "            If MsgBox(""No time entered. Sign IN at "" & Format(Now(), ""hhnn"") & "" (now)?"", vbYesNo + vbQuestion, ""Sign in"") = vbNo Then Exit Sub" & vbCrLf
    s = s & "            Me.txtInMil = Format(Now(), ""hhnn"")" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        If MilOK(Me.txtInMil) Then SetInFromMil" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    s = s & "        If Err.Number <> 0 Then Err.Clear: Exit Sub" & vbCrLf
    s = s & "        On Error GoTo 0" & vbCrLf
    s = s & "        wasId = Nz(Me!LogID, 0)" & vbCrLf
    s = s & "        If hasOut And wasId > 0 Then StampOutOnRow wasId" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Housekeep" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub Housekeep()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    s = s & "    Me.txtInMil = Null" & vbCrLf
    s = s & "    Me.txtOutMil = Null" & vbCrLf
    s = s & "    Me.cboFind = Null" & vbCrLf
    s = s & "    RefreshOnSite" & vbCrLf
    s = s & "    Me.cboFind.SetFocus" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnCloseMe_Click()" & vbCrLf
    s = s & "    Dim hasIn As Boolean, hasOut As Boolean, outTxt As String" & vbCrLf
    s = s & "    outTxt = Trim(Nz(Me.txtOutMil, """"))" & vbCrLf
    s = s & "    hasOut = (outTxt = ""?"") Or MilOK(Me.txtOutMil)" & vbCrLf
    s = s & "    hasIn = MilOK(Me.txtInMil) Or (Not IsNull(Me!TimeIn))" & vbCrLf
    s = s & "    If hasOut And Not hasIn Then" & vbCrLf
    s = s & "        DoSlotSignOut" & vbCrLf
    s = s & "    ElseIf Me.Dirty Then" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    ' Save-time safety net: catches HAND-TYPED walk-ups already on site
    ' (roster picks are warned at selection in cboFind_AfterUpdate).
    s = s & "Private Sub Form_BeforeUpdate(Cancel As Integer)" & vbCrLf
    s = s & "    Dim crit As String, openId As Long" & vbCrLf
    s = s & "    SetInFromMil" & vbCrLf
    s = s & "    NormalizeDatelessTimes Me" & vbCrLf
    s = s & "    If Not IsNull(Me!AgreementID) Then" & vbCrLf
    s = s & "        crit = ""AgreementID="" & Me!AgreementID & "" AND TimeOut Is Null""" & vbCrLf
    s = s & "    ElseIf Len(Nz(Me!LastName, """")) > 0 Then" & vbCrLf
    s = s & "        crit = ""Nz(LastName,'')='"" & Replace(Nz(Me!LastName,""""),""'"",""''"") & ""' AND Nz(FirstName,'')='"" & Replace(Nz(Me!FirstName,""""),""'"",""''"") & ""' AND Nz(Company,'')='"" & Replace(Nz(Me!Company,""""),""'"",""''"") & ""' AND TimeOut Is Null""" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If Not IsNull(Me!LogID) Then crit = crit & "" AND LogID<>"" & Me!LogID" & vbCrLf
    s = s & "    openId = Nz(DLookup(""LogID"", ""tblDailyLog"", crit), 0)" & vbCrLf
    s = s & "    If openId > 0 Then" & vbCrLf
    s = s & "        If ResolveDuplicate(openId) = 1 Then Cancel = True" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    ' Shared resolver: shows the ORIGINAL check-in time, and if they forgot to
    ' check out, lets the operator close that previous visit with a time (or ""?""
    ' for an unknown time). Returns 1 to CANCEL the new check-in, 0 to proceed.
    s = s & "Private Function ResolveDuplicate(ByVal openId As Long) As Integer" & vbCrLf
    s = s & "    Dim who As String, origIn As Variant, ans As Integer, t As String" & vbCrLf
    s = s & "    Dim hh As Integer, mm As Integer, baseDt As Date, outDt As Date" & vbCrLf
    s = s & "    who = Nz(DLookup(""FirstName & ' ' & LastName"", ""tblDailyLog"", ""LogID="" & openId), ""This person"")" & vbCrLf
    s = s & "    origIn = DLookup(""TimeIn"", ""tblDailyLog"", ""LogID="" & openId)" & vbCrLf
    s = s & "    ans = MsgBox(who & "" is already ON SITE from a previous check-in at "" & Format(origIn, ""hhnn"") & "" on "" & Format(origIn, ""mm/dd/yyyy"") & ""."" & vbCrLf & vbCrLf & ""Did they forget to check out?"" & vbCrLf & ""  YES = enter a check-out time for that previous visit, then check in fresh"" & vbCrLf & ""  NO = check in again anyway (leave previous visit open)"" & vbCrLf & ""  CANCEL = stop"", vbYesNoCancel + vbExclamation, ""Already on site"")" & vbCrLf
    s = s & "    If ans = vbCancel Then ResolveDuplicate = 1: Exit Function" & vbCrLf
    s = s & "    If ans = vbNo Then ResolveDuplicate = 0: Exit Function" & vbCrLf
    s = s & "    Do" & vbCrLf
    s = s & "        t = Trim(InputBox(""CHECK-OUT time for the previous visit (military HHMM, e.g. 1730)."" & vbCrLf & ""Enter ? if the time is unknown."" & vbCrLf & ""Previous check-in: "" & Format(origIn, ""hhnn"") & "" on "" & Format(origIn, ""mm/dd/yyyy"") & ""."", ""Close previous visit""))" & vbCrLf
    s = s & "        If t = ""?"" Then" & vbCrLf
    s = s & "            baseDt = DateValue(origIn)" & vbCrLf
    s = s & "            CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(baseDt, ""mm\/dd\/yyyy"") & ""#, SignOutDate=#"" & Format(baseDt, ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=True WHERE LogID="" & openId, dbFailOnError" & vbCrLf
    s = s & "            MsgBox ""Previous visit closed with an UNKNOWN check-out time (shown as ?)."", vbInformation" & vbCrLf
    s = s & "            ResolveDuplicate = 0: Exit Function" & vbCrLf
    s = s & "        ElseIf Len(t) = 0 Then" & vbCrLf
    s = s & "            If MsgBox(""No time entered. Check in again WITHOUT closing the previous visit?"", vbYesNo + vbQuestion, ""Close previous visit"") = vbYes Then ResolveDuplicate = 0: Exit Function" & vbCrLf
    s = s & "        ElseIf Not IsNumeric(t) Or CLng(Val(t)) > 2359 Or (CLng(Val(t)) Mod 100) > 59 Then" & vbCrLf
    s = s & "            MsgBox ""Enter a valid military time 0000-2359 (e.g. 0930, 1730), or ? if unknown."", vbExclamation" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            hh = CLng(Val(t)) \ 100: mm = CLng(Val(t)) Mod 100" & vbCrLf
    s = s & "            baseDt = DateValue(origIn)" & vbCrLf
    s = s & "            outDt = baseDt + TimeSerial(hh, mm, 0)" & vbCrLf
    s = s & "            If outDt < origIn Then outDt = outDt + 1" & vbCrLf
    s = s & "            CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(outDt, ""mm\/dd\/yyyy hh:nn:ss"") & ""#, SignOutDate=#"" & Format(DateValue(outDt), ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=False WHERE LogID="" & openId, dbFailOnError" & vbCrLf
    s = s & "            MsgBox ""Previous visit closed: out "" & Format(outDt, ""hhnn"") & "" on "" & Format(outDt, ""mm/dd/yyyy"") & ""."", vbInformation" & vbCrLf
    s = s & "            ResolveDuplicate = 0: Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    ' OUT-slot flow: discard the typed entry, find the person's OPEN visit,
    ' stamp the entered time (or ? = unknown) on it.
    s = s & "Private Sub DoSlotSignOut()" & vbCrLf
    s = s & "    Dim aId As Long, ln As String, fn As String, co As String" & vbCrLf
    s = s & "    Dim crit As String, openId As Long, tinV As Variant, outDt As Date" & vbCrLf
    s = s & "    Dim t As String, iv As Long, who As String" & vbCrLf
    s = s & "    aId = Nz(Me!AgreementID, 0)" & vbCrLf
    s = s & "    ln = Trim(Nz(Me!LastName, """")): fn = Trim(Nz(Me!FirstName, """")): co = Trim(Nz(Me!Company, """"))" & vbCrLf
    s = s & "    t = Trim(Nz(Me.txtOutMil, """"))" & vbCrLf
    s = s & "    Me.Undo" & vbCrLf
    s = s & "    If aId = 0 And Len(ln) = 0 Then" & vbCrLf
    s = s & "        MsgBox ""Pick or type WHO you are signing out first."", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If aId > 0 Then" & vbCrLf
    s = s & "        crit = ""AgreementID="" & aId & "" AND TimeOut Is Null""" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        crit = ""Nz(LastName,'')='"" & Replace(ln, ""'"", ""''"") & ""' AND TimeOut Is Null""" & vbCrLf
    s = s & "        If Len(fn) > 0 Then crit = crit & "" AND Nz(FirstName,'')='"" & Replace(fn, ""'"", ""''"") & ""'""" & vbCrLf
    s = s & "        If Len(co) > 0 Then crit = crit & "" AND Nz(Company,'')='"" & Replace(co, ""'"", ""''"") & ""'""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    tinV = DMax(""TimeIn"", ""tblDailyLog"", crit)   ' latest open visit" & vbCrLf
    s = s & "    If IsNull(tinV) Then" & vbCrLf
    s = s & "        who = Trim(fn & "" "" & ln)" & vbCrLf
    s = s & "        If Len(who) = 0 Then who = ""This person""" & vbCrLf
    s = s & "        MsgBox who & "" is NOT on site (no open sign-in found). Nothing was signed out."", vbExclamation, ""Not on site""" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    openId = Nz(DLookup(""LogID"", ""tblDailyLog"", crit & "" AND TimeIn=#"" & Format(tinV, ""mm\/dd\/yyyy hh:nn:ss"") & ""#""), 0)" & vbCrLf
    s = s & "    If openId = 0 Then" & vbCrLf
    s = s & "        MsgBox ""Could not locate the open visit."", vbCritical" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    who = Nz(DLookup(""FirstName & ' ' & LastName"", ""tblDailyLog"", ""LogID="" & openId), ""this person"")" & vbCrLf
    s = s & "    If t = ""?"" Then" & vbCrLf
    s = s & "        If MsgBox(""Sign OUT "" & who & "" with an UNKNOWN time (in since "" & Format(tinV, ""hhnn"") & "" on "" & Format(tinV, ""mm/dd"") & "")?"", vbYesNo + vbQuestion, ""Confirm sign-out"") = vbNo Then Exit Sub" & vbCrLf
    s = s & "        CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(DateValue(tinV), ""mm\/dd\/yyyy"") & ""#, SignOutDate=#"" & Format(DateValue(tinV), ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=True WHERE LogID="" & openId, dbFailOnError" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        iv = CLng(Val(t))" & vbCrLf
    s = s & "        outDt = DateValue(tinV) + TimeSerial(iv \ 100, iv Mod 100, 0)" & vbCrLf
    s = s & "        If outDt < tinV Then outDt = outDt + 1   ' crossed midnight" & vbCrLf
    s = s & "        If MsgBox(""Sign OUT "" & who & "" at "" & Format(outDt, ""hhnn"") & "" on "" & Format(outDt, ""mm/dd"") & "" (in "" & Format(tinV, ""hhnn"") & "")?"", vbYesNo + vbQuestion, ""Confirm sign-out"") = vbNo Then Exit Sub" & vbCrLf
    s = s & "        CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(outDt, ""mm\/dd\/yyyy hh:nn:ss"") & ""#, SignOutDate=#"" & Format(DateValue(outDt), ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=False WHERE LogID="" & openId, dbFailOnError" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    ' BOTH-slots flow: the row was just saved as a sign-in; stamp its out time.
    s = s & "Private Sub StampOutOnRow(ByVal id As Long)" & vbCrLf
    s = s & "    Dim t As String, iv As Long, tinV As Variant, outDt As Date, baseD As Date" & vbCrLf
    s = s & "    t = Trim(Nz(Me.txtOutMil, """"))" & vbCrLf
    s = s & "    tinV = DLookup(""TimeIn"", ""tblDailyLog"", ""LogID="" & id)" & vbCrLf
    s = s & "    If IsNull(tinV) Then baseD = Date Else baseD = DateValue(tinV)" & vbCrLf
    s = s & "    If t = ""?"" Then" & vbCrLf
    s = s & "        CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(baseD, ""mm\/dd\/yyyy"") & ""#, SignOutDate=#"" & Format(baseD, ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=True WHERE LogID="" & id, dbFailOnError" & vbCrLf
    s = s & "    ElseIf MilOK(t) Then" & vbCrLf
    s = s & "        iv = CLng(Val(t))" & vbCrLf
    s = s & "        outDt = baseD + TimeSerial(iv \ 100, iv Mod 100, 0)" & vbCrLf
    s = s & "        If Not IsNull(tinV) Then" & vbCrLf
    s = s & "            If outDt < tinV Then outDt = outDt + 1   ' crossed midnight" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut=#"" & Format(outDt, ""mm\/dd\/yyyy hh:nn:ss"") & ""#, SignOutDate=#"" & Format(DateValue(outDt), ""mm\/dd\/yyyy"") & ""#, TimeOutUnknown=False WHERE LogID="" & id, dbFailOnError" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    ' Bulk sign-out from the ON SITE list (multi-select).
    s = s & "Private Sub btnOutSel_Click()" & vbCrLf
    s = s & "    Dim v As Variant, id As Long, ids As String, n As Long" & vbCrLf
    s = s & "    Dim already As String, nm As String, existOut As Variant" & vbCrLf
    s = s & "    For Each v In Me.lstOnSite.ItemsSelected" & vbCrLf
    s = s & "        id = CLng(Me.lstOnSite.Column(0, v))" & vbCrLf
    s = s & "        existOut = DLookup(""TimeOut"", ""tblDailyLog"", ""LogID="" & id)" & vbCrLf
    s = s & "        If IsNull(existOut) Then" & vbCrLf
    s = s & "            If Len(ids) > 0 Then ids = ids & "",""" & vbCrLf
    s = s & "            ids = ids & id: n = n + 1" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            nm = Nz(DLookup(""FirstName & ' ' & LastName"", ""tblDailyLog"", ""LogID="" & id), ""?"")" & vbCrLf
    s = s & "            already = already & vbCrLf & ""  - "" & nm & "" (already out "" & Format(existOut, ""hhnn"") & "")""" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next v" & vbCrLf
    s = s & "    If n = 0 And Len(already) = 0 Then" & vbCrLf
    s = s & "        MsgBox ""Click one or more people in the ON SITE list first."", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If Len(already) > 0 Then MsgBox ""Skipping - already signed out:"" & already, vbExclamation, ""Already off site""" & vbCrLf
    s = s & "    If n = 0 Then RefreshOnSite: Exit Sub" & vbCrLf
    s = s & "    If MsgBox(""Sign OUT "" & n & "" person(s) at "" & Format(Now(), ""hhnn"") & ""?"", vbYesNo + vbQuestion, ""Confirm sign-out"") = vbYes Then" & vbCrLf
    s = s & "        CurrentDb.Execute ""UPDATE tblDailyLog SET TimeOut = Now(), SignOutDate = Date() WHERE LogID IN ("" & ids & "")"", dbFailOnError" & vbCrLf
    s = s & "        RefreshOnSite" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnRefresh_Click()" & vbCrLf
    s = s & "    RefreshOnSite" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub RefreshOnSite()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Me.lstOnSite.Requery" & vbCrLf
    s = s & "    Me.txtOnsiteCount.Requery" & vbCrLf
    s = s & "End Sub"
    frm.Module.AddFromString s
End Sub

'------------------------------------------------------------------
' CHECK-OUT: retired - sign-out lives on the unified Gate Log
' (frmCheckIn). This sub only removes the old frmCheckOut if present.
'------------------------------------------------------------------
Private Sub BuildCheckOutForm()
    ' DEPRECATED: sign-out now lives on the unified Gate Log (frmCheckIn).
    ' This sub just removes the old separate frmCheckOut if present.
    On Error Resume Next
    DoCmd.Close acForm, "frmCheckOut"
    DoCmd.DeleteObject acForm, "frmCheckOut"
    On Error GoTo 0
    BLog "ensured legacy frmCheckOut absent"
End Sub


'------------------------------------------------------------------
' ACTIVITY COUNTS: counts check-ins (TimeIn) and check-outs (TimeOut)
' inside a selected window (From date/time -> To date/time), plus an
' hour-by-hour breakdown for the From date. Times entered as military
' HHMM (e.g. 0500, 1730) to match the operator's logbook. Read-only:
' never writes to tblDailyLog.
'------------------------------------------------------------------
Public Sub BuildActivityForm()
    If Not GuardRebuild("BuildActivityForm") Then Exit Sub
    If FormExists("frmActivity") Then BLog "skipped frmActivity (already exists)": Exit Sub
    BLog "created frmActivity"

    Dim frm As Form, ctl As Control, tmpName As String, Y As Long
    Set frm = CreateForm
    tmpName = frm.Name          ' capture BEFORE closing - object dies on close
    frm.Caption = "Activity Counts"
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.ScrollBars = 0
    frm.AutoCenter = True
    frm.Width = 6840

    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, 120, 6500, 420)
    ctl.Caption = "ACTIVITY COUNTS - CHECK-INS / CHECK-OUTS"
    ctl.FontSize = 14: ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, 540, 6500, 300)
    ctl.Name = "lblShiftHelp"
    ctl.Caption = "Military HHMM. DAY = " & Cfg("ShiftDayStart", "0500") & "-" & Cfg("ShiftDayEnd", "1700") & ".  NIGHT = " & Cfg("ShiftNightStart", "1700") & "-" & Cfg("ShiftNightEnd", "0500") & " next morning (crosses midnight)."
    ctl.FontSize = 8

    ' ---- From row ----
    Y = 960
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 720, 300): ctl.Caption = "FROM": ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 840, Y + 30, 540, 300): ctl.Caption = "Date:"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1380, Y, 1500, 330): ctl.Name = "txtFromDate": ctl.DefaultValue = "=Date()": ctl.Format = "mm/dd/yyyy"
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 3000, Y + 30, 720, 300): ctl.Caption = "Time:"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 3720, Y, 900, 330): ctl.Name = "txtFromTime": ctl.DefaultValue = """0000"""
    ' ---- To row ----
    Y = Y + 450
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 720, 300): ctl.Caption = "TO": ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 840, Y + 30, 540, 300): ctl.Caption = "Date:"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1380, Y, 1500, 330): ctl.Name = "txtToDate": ctl.DefaultValue = "=Date()": ctl.Format = "mm/dd/yyyy"
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 3000, Y + 30, 720, 300): ctl.Caption = "Time:"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 3720, Y, 900, 330): ctl.Name = "txtToTime": ctl.DefaultValue = """2359"""

    Y = Y + 480
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 120, Y, 1320, 420): ctl.Name = "btnCount": ctl.Caption = "COUNT": ctl.OnClick = "[Event Procedure]": ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 1500, Y, 1560, 420): ctl.Name = "btnDay": ctl.Caption = "DAY " & Cfg("ShiftDayStart", "0500") & "-" & Cfg("ShiftDayEnd", "1700"): ctl.OnClick = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 3180, Y, 1620, 420): ctl.Name = "btnNight": ctl.Caption = "NIGHT " & Cfg("ShiftNightStart", "1700") & "-" & Cfg("ShiftNightEnd", "0500"): ctl.OnClick = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 4920, Y, 1560, 420): ctl.Name = "btnToday": ctl.Caption = "TODAY 00-now": ctl.OnClick = "[Event Procedure]"

    ' ---- result boxes ----
    Y = Y + 540
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 1800, 360): ctl.Caption = "CHECK-INS:": ctl.FontBold = True: ctl.FontSize = 13
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1920, Y, 900, 420): ctl.Name = "txtCheckIns": ctl.FontBold = True: ctl.FontSize = 16: ctl.Locked = True: ctl.TabStop = False
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 3000, Y + 30, 1800, 360): ctl.Caption = "CHECK-OUTS:": ctl.FontBold = True: ctl.FontSize = 13
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 4800, Y, 900, 420): ctl.Name = "txtCheckOuts": ctl.FontBold = True: ctl.FontSize = 16: ctl.Locked = True: ctl.TabStop = False

    ' ---- hourly breakdown ----
    Y = Y + 540
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y, 6500, 300): ctl.Caption = "Hour-by-hour (starts at your FROM hour, runs forward through TO - crosses midnight):": ctl.FontBold = True
    Y = Y + 330
    Set ctl = CreateControl(tmpName, acListBox, acDetail, , , 120, Y, 5400, 3300)
    ctl.Name = "lstHourly"
    ctl.RowSourceType = "Value List"
    ctl.ColumnCount = 3
    ctl.ColumnHeads = False
    ctl.ColumnWidths = "2500;1300;1300"
    Y = Y + 3360
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 120, Y, 1500, 420): ctl.Name = "btnCloseMe": ctl.Caption = "CLOSE": ctl.OnClick = "[Event Procedure]"
    frm.Section(acDetail).Height = Y + 600

    WriteActivityCode frm
    DoCmd.Save acForm, tmpName
    DoCmd.Close acForm, tmpName
    DoCmd.Rename "frmActivity", acForm, tmpName
End Sub

Private Sub WriteActivityCode(frm As Form)
    Dim s As String
    ' HHMM -> time fraction
    s = "Private Function HHMMToTime(ByVal v As Variant) As Date" & vbCrLf
    s = s & "    Dim iv As Long" & vbCrLf
    s = s & "    If IsNull(v) Or Trim(v & """") = """" Then HHMMToTime = 0: Exit Function" & vbCrLf
    s = s & "    If Not IsNumeric(v) Then HHMMToTime = 0: Exit Function" & vbCrLf
    s = s & "    iv = CLng(Val(v))" & vbCrLf
    s = s & "    If iv > 2359 Then iv = 2359" & vbCrLf
    s = s & "    HHMMToTime = TimeSerial(iv \ 100, iv Mod 100, 0)" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    ' Access #..# literal in US format
    s = s & "Private Function Lit(ByVal d As Date) As String" & vbCrLf
    s = s & "    Lit = ""#"" & Format(d, ""mm\/dd\/yyyy hh:nn:ss"") & ""#""" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function CountBetween(ByVal fld As String, ByVal d1 As Date, ByVal d2 As Date) As Long" & vbCrLf
    s = s & "    CountBetween = DCount(""*"", ""tblDailyLog"", fld & "" >= "" & Lit(d1) & "" AND "" & fld & "" <= "" & Lit(d2))" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Sub DoCount()" & vbCrLf
    s = s & "    Dim d1 As Date, d2 As Date, bStart As Date, bEnd As Date, cEnd As Date" & vbCrLf
    s = s & "    Dim ci As Long, co As Long, rs As String, guard As Integer" & vbCrLf
    s = s & "    If Not IsDate(Me.txtFromDate) Or Not IsDate(Me.txtToDate) Then" & vbCrLf
    s = s & "        MsgBox ""Enter valid From/To dates."", vbExclamation: Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    d1 = CDate(Me.txtFromDate) + HHMMToTime(Me.txtFromTime)" & vbCrLf
    s = s & "    d2 = CDate(Me.txtToDate) + HHMMToTime(Me.txtToTime)" & vbCrLf
    s = s & "    If d2 <= d1 Then MsgBox ""'To' must be after 'From' (for nights, set the To date to the next morning)."", vbExclamation: Exit Sub" & vbCrLf
    s = s & "    Me.txtCheckIns = CountBetween(""TimeIn"", d1, d2)" & vbCrLf
    s = s & "    Me.txtCheckOuts = CountBetween(""TimeOut"", d1, d2)" & vbCrLf
    s = s & "    ' hourly breakdown - starts at the FROM hour, rolls forward across midnight to TO" & vbCrLf
    s = s & "    rs = ""HOUR;IN;OUT""" & vbCrLf
    s = s & "    bStart = Int(d1) + TimeSerial(Hour(d1), 0, 0)" & vbCrLf
    s = s & "    guard = 0" & vbCrLf
    s = s & "    Do While bStart < d2 And guard < 240" & vbCrLf
    s = s & "        bEnd = DateAdd(""h"", 1, bStart)" & vbCrLf
    s = s & "        cEnd = bStart + TimeSerial(0, 59, 59)" & vbCrLf
    s = s & "        If cEnd > d2 Then cEnd = d2" & vbCrLf
    s = s & "        ci = CountBetween(""TimeIn"", bStart, cEnd)" & vbCrLf
    s = s & "        co = CountBetween(""TimeOut"", bStart, cEnd)" & vbCrLf
    s = s & "        rs = rs & "";"" & Format(bStart, ""mm\/dd "") & Format(bStart, ""hhnn"") & ""-"" & Format(bStart + TimeSerial(0, 59, 0), ""hhnn"") & "";"" & ci & "";"" & co" & vbCrLf
    s = s & "        bStart = bEnd" & vbCrLf
    s = s & "        guard = guard + 1" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    Me.lstHourly.RowSource = rs" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnCount_Click()" & vbCrLf
    s = s & "    DoCount" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnDay_Click()" & vbCrLf
    s = s & "    If Not IsDate(Me.txtFromDate) Then Me.txtFromDate = Date" & vbCrLf
    s = s & "    Me.txtFromTime = Cfg(""ShiftDayStart"", ""0500"")" & vbCrLf
    s = s & "    Me.txtToDate = CDate(Me.txtFromDate)" & vbCrLf
    s = s & "    Me.txtToTime = Cfg(""ShiftDayEnd"", ""1700"")" & vbCrLf
    s = s & "    DoCount" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnNight_Click()" & vbCrLf
    s = s & "    If Not IsDate(Me.txtFromDate) Then Me.txtFromDate = Date" & vbCrLf
    s = s & "    Me.txtFromTime = Cfg(""ShiftNightStart"", ""1700"")" & vbCrLf
    s = s & "    Me.txtToDate = CDate(Me.txtFromDate) + 1" & vbCrLf
    s = s & "    Me.txtToTime = Cfg(""ShiftNightEnd"", ""0500"")" & vbCrLf
    s = s & "    DoCount" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnToday_Click()" & vbCrLf
    s = s & "    Me.txtFromDate = Date: Me.txtFromTime = ""0000""" & vbCrLf
    s = s & "    Me.txtToDate = Date:   Me.txtToTime = Format(Now(), ""hhnn"")" & vbCrLf
    s = s & "    DoCount" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    Me.lstHourly.ColumnHeads = False" & vbCrLf
    s = s & "    If Not IsDate(Me.txtFromDate) Then Me.txtFromDate = Date" & vbCrLf
    s = s & "    If Trim(Nz(Me.txtFromTime, """")) = """" Then Me.txtFromTime = ""0000""" & vbCrLf
    s = s & "    If Not IsDate(Me.txtToDate) Then Me.txtToDate = Date" & vbCrLf
    s = s & "    If Trim(Nz(Me.txtToTime, """")) = """" Then Me.txtToTime = ""2359""" & vbCrLf
    s = s & "    Me.btnDay.Caption = ""DAY "" & Cfg(""ShiftDayStart"", ""0500"") & ""-"" & Cfg(""ShiftDayEnd"", ""1700"")" & vbCrLf
    s = s & "    Me.btnNight.Caption = ""NIGHT "" & Cfg(""ShiftNightStart"", ""1700"") & ""-"" & Cfg(""ShiftNightEnd"", ""0500"")" & vbCrLf
    s = s & "    Me.lblShiftHelp.Caption = ""Military HHMM. DAY = "" & Cfg(""ShiftDayStart"", ""0500"") & ""-"" & Cfg(""ShiftDayEnd"", ""1700"") & "".  NIGHT = "" & Cfg(""ShiftNightStart"", ""1700"") & ""-"" & Cfg(""ShiftNightEnd"", ""0500"") & "" next morning (crosses midnight).""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnCloseMe_Click()" & vbCrLf
    s = s & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    s = s & "End Sub"
    frm.Module.AddFromString s
End Sub

'------------------------------------------------------------------
' SEARCH form: one field per searchable thing (Last, First, Company,
' Truck #), plus a Date and an In/Out/Both selector (does the Date
' match check-in, sign-out, or either). Results sort by Date In,
' Time In, or Time Out. Read-only - never writes to the log.
'------------------------------------------------------------------
Private Sub BuildSearchForm()
    If FormExists("frmSearch") Then BLog "skipped frmSearch (already exists)": Exit Sub
    BLog "created frmSearch"

    Dim frm As Form, ctl As Control, tmpName As String, Y As Long
    Set frm = CreateForm
    tmpName = frm.Name
    frm.Caption = "Search Daily Log"
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.ScrollBars = 0
    frm.AutoCenter = True
    frm.Width = 10100

    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, 100, 6000, 380)
    ctl.Caption = "SEARCH DAILY LOG"
    ctl.FontSize = 14: ctl.FontBold = True

    ' row 1: Last / First
    Y = 560
    SrchField tmpName, "Last Name:", "txtLast", 120, Y
    SrchField tmpName, "First Name:", "txtFirst", 5100, Y
    ' row 2: Company / Truck
    Y = Y + 430
    SrchField tmpName, "Company:", "txtCompany", 120, Y
    SrchField tmpName, "Truck #:", "txtTruck", 5100, Y
    ' row 3: Date + In/Out/Both
    Y = Y + 430
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 120, Y + 30, 1320, 300): ctl.Caption = "Date:"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 1500, Y, 1500, 330): ctl.Name = "txtDate": ctl.Format = "mm/dd/yyyy"
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 3150, Y + 30, 1000, 300): ctl.Caption = "Match date on:"
    Set ctl = CreateControl(tmpName, acComboBox, acDetail, , , 4200, Y, 1300, 330)
    ctl.Name = "cboInOut": ctl.RowSourceType = "Value List": ctl.RowSource = "Both;In;Out"
    ctl.LimitToList = True: ctl.AfterUpdate = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 5700, Y + 30, 720, 300): ctl.Caption = "Sort by:"
    Set ctl = CreateControl(tmpName, acComboBox, acDetail, , , 6420, Y, 1500, 330)
    ctl.Name = "cboSort": ctl.RowSourceType = "Value List": ctl.RowSource = "Date In;Time In;Time Out;Last Name"
    ctl.LimitToList = True: ctl.AfterUpdate = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acCheckBox, acDetail, , , 8100, Y, 260, 280): ctl.Name = "chkDesc": ctl.AfterUpdate = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 8400, Y + 30, 1200, 300): ctl.Caption = "Newest first"

    ' buttons row
    Y = Y + 470
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 120, Y, 1500, 420): ctl.Name = "btnSearch": ctl.Caption = "SEARCH": ctl.OnClick = "[Event Procedure]": ctl.FontBold = True
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 1700, Y, 1400, 420): ctl.Name = "btnClear": ctl.Caption = "CLEAR": ctl.OnClick = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acCommandButton, acDetail, , , 3200, Y, 1300, 420): ctl.Name = "btnClose": ctl.Caption = "CLOSE": ctl.OnClick = "[Event Procedure]"
    Set ctl = CreateControl(tmpName, acTextBox, acDetail, , , 4700, Y + 30, 2000, 330): ctl.Name = "lblCount": ctl.Locked = True: ctl.TabStop = False: ctl.FontBold = True: ctl.BorderStyle = 0

    ' results list
    Y = Y + 520
    Set ctl = CreateControl(tmpName, acListBox, acDetail, , , 120, Y, 9800, 4200)
    ctl.Name = "lstResults"
    ctl.ColumnCount = 9
    ctl.ColumnHeads = True
    ctl.ColumnWidths = "0;1450;1300;1300;1100;900;900;1150;1300"
    frm.Section(acDetail).Height = Y + 4400

    WriteSearchCode frm
    DoCmd.Save acForm, tmpName
    DoCmd.Close acForm, tmpName
    DoCmd.Rename "frmSearch", acForm, tmpName
End Sub

Private Sub SrchField(frmName As String, lblCap As String, ctlName As String, X As Long, Y As Long)
    Dim lbl As Control, tb As Control
    Set lbl = CreateControl(frmName, acLabel, acDetail, , , X, Y + 30, 1320, 300)
    lbl.Caption = lblCap
    Set tb = CreateControl(frmName, acTextBox, acDetail, , , X + 1380, Y, 2100, 330)
    tb.Name = ctlName
    tb.AfterUpdate = "[Event Procedure]"
End Sub

Private Sub WriteSearchCode(frm As Form)
    Dim s As String
    s = "Private Function Crit(ByVal fld As String, ByVal ctl As Variant) As String" & vbCrLf
    s = s & "    Dim v As String" & vbCrLf
    s = s & "    v = Trim(Nz(ctl, """"))" & vbCrLf
    s = s & "    If Len(v) = 0 Then Crit = """": Exit Function" & vbCrLf
    s = s & "    v = Replace(v, ""'"", ""''"")" & vbCrLf
    s = s & "    Crit = "" AND "" & fld & "" LIKE '*"" & v & ""*'""" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Sub DoSearch()" & vbCrLf
    s = s & "    Dim w As String, o As String, dir As String, sql As String, d1 As String, d2 As String" & vbCrLf
    s = s & "    w = ""WHERE 1=1""" & vbCrLf
    s = s & "    w = w & Crit(""LastName"", Me.txtLast)" & vbCrLf
    s = s & "    w = w & Crit(""FirstName"", Me.txtFirst)" & vbCrLf
    s = s & "    w = w & Crit(""Company"", Me.txtCompany)" & vbCrLf
    s = s & "    w = w & Crit(""TruckNumber"", Me.txtTruck)" & vbCrLf
    s = s & "    If IsDate(Me.txtDate) Then" & vbCrLf
    s = s & "        d1 = ""#"" & Format(CDate(Me.txtDate), ""mm\/dd\/yyyy"") & ""#""" & vbCrLf
    s = s & "        d2 = ""#"" & Format(CDate(Me.txtDate) + 1, ""mm\/dd\/yyyy"") & ""#""" & vbCrLf
    s = s & "        Select Case Nz(Me.cboInOut, ""Both"")" & vbCrLf
    s = s & "            Case ""In"":  w = w & "" AND [VisitDate]>="" & d1 & "" AND [VisitDate]<"" & d2" & vbCrLf
    s = s & "            Case ""Out"": w = w & "" AND [SignOutDate]>="" & d1 & "" AND [SignOutDate]<"" & d2" & vbCrLf
    s = s & "            Case Else:   w = w & "" AND (([VisitDate]>="" & d1 & "" AND [VisitDate]<"" & d2 & "") OR ([SignOutDate]>="" & d1 & "" AND [SignOutDate]<"" & d2 & ""))""" & vbCrLf
    s = s & "        End Select" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    dir = IIf(Nz(Me.chkDesc, False), "" DESC"", """")" & vbCrLf
    s = s & "    Select Case Nz(Me.cboSort, ""Date In"")" & vbCrLf
    s = s & "        Case ""Time In"":   o = ""TimeIn"" & dir" & vbCrLf
    s = s & "        Case ""Time Out"":  o = ""TimeOut"" & dir" & vbCrLf
    s = s & "        Case ""Last Name"": o = ""LastName"" & dir & "", FirstName"" & dir" & vbCrLf
    s = s & "        Case Else:         o = ""VisitDate"" & dir & "", TimeIn"" & dir" & vbCrLf
    s = s & "    End Select" & vbCrLf
    s = s & "    sql = ""SELECT LogID, LastName AS [Last Name], FirstName AS [First Name], Company, "" & _" & vbCrLf
    s = s & "          ""Format([VisitDate],'mm/dd/yyyy') AS [Date In], TimeInMil AS [Time In], "" & _" & vbCrLf
    s = s & "          ""TimeOutMil AS [Time Out], Format([SignOutDate],'mm/dd/yyyy') AS [Sign-Out], "" & _" & vbCrLf
    s = s & "          ""TruckNumber AS [Truck] FROM tblDailyLog "" & w & "" ORDER BY "" & o & "";""" & vbCrLf
    s = s & "    Me.lstResults.RowSource = sql" & vbCrLf
    s = s & "    Me.lstResults.Requery" & vbCrLf
    s = s & "    Me.lblCount = (Me.lstResults.ListCount - 1) & "" record(s)""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub Form_Load()" & vbCrLf
    s = s & "    Me.chkDesc = False: Me.cboInOut = ""Both"": Me.cboSort = ""Date In""" & vbCrLf
    s = s & "    DoSearch" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnSearch_Click()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnClear_Click()" & vbCrLf
    s = s & "    Me.txtLast = Null: Me.txtFirst = Null: Me.txtCompany = Null: Me.txtTruck = Null: Me.txtDate = Null" & vbCrLf
    s = s & "    Me.cboInOut = ""Both"": Me.chkDesc = False" & vbCrLf
    s = s & "    DoSearch" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtLast_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtFirst_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtCompany_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtTruck_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub txtDate_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub cboInOut_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub cboSort_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub chkDesc_AfterUpdate()" & vbCrLf & "    DoSearch" & vbCrLf & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnClose_Click()" & vbCrLf & "    DoCmd.Close acForm, Me.Name" & vbCrLf & "End Sub"
    frm.Module.AddFromString s
End Sub

'==================================================================
' Re-runnable: ensure the SEARCH form + main menu exist (skip-if-exists).
'==================================================================
Public Sub BuildPhase5(Optional ByVal Silent As Boolean = False)
    If Not GuardRebuild("BuildPhase5") Then Exit Sub
    On Error GoTo fail
    BuildSearchForm
    BuildMainMenu
    SetStartupForm "frmMain"
    If Not Silent Then MsgBox "Search form + menu rebuilt.", vbInformation, Cfg("AppTitle", "Site Control DEMO")
    Exit Sub
fail:
    If Silent Then Err.Raise Err.Number, "BuildPhase5", Err.Description Else MsgBox "Phase 5 error " & Err.Number & ": " & Err.Description, vbCritical
End Sub


'==================================================================
' MAIN MENU (frmMain) - buttons wired to standalone mcr* macros (macro-
' safe); the Menu* functions below remain as RunCode targets and for
' compatibility. Form_Load only re-applies config branding.
'==================================================================
Private Sub BuildMainMenu()
    BuildMenuMacros   ' macros are ensured even when frmMain itself is kept
    If FormExists("frmMain") Then BLog "skipped frmMain (already exists)": Exit Sub
    BLog "created frmMain"

    Dim frm As Form, ctl As Control, tmpName As String, Y As Long
    Set frm = CreateForm
    tmpName = frm.Name          ' capture BEFORE closing - object dies on close
    frm.Caption = Cfg("AppTitle", "Site Control DEMO")
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.ScrollBars = 0
    frm.AutoCenter = True
    frm.Width = 4800

    Set ctl = CreateControl(tmpName, acLabel, acDetail, , , 240, 180, 4320, 480)
    ctl.Name = "Label0"
    ctl.Caption = UCase$(Cfg("AppTitle", "Site Control DEMO"))
    ctl.FontSize = 16: ctl.FontBold = True

    ' Buttons run STANDALONE MACROS: OpenForm/OpenReport/OpenQuery are
    ' sandbox-safe actions, so sign-in, search, the muster and the
    ' sign-out datasheet keep working when VBA is blocked (untrusted
    ' folder / Mark-of-the-Web). The Export button is RunCode - the one
    ' remaining VBA-dependent menu item: Access blocks it with its
    ' Disabled Mode message when untrusted, runs it normally when trusted.
    Y = 840
    AddMenuButton tmpName, "SIGN IN / OUT (GATE LOG)", "mcrSignIn", Y
    Y = Y + 180   ' gap before the muster block
    AddMenuButton tmpName, "SEARCH LOG", "mcrSearch", Y
    AddMenuButton tmpName, "PRINT MUSTER", "mcrPrintMuster", Y
    AddMenuButton tmpName, "ACTIVITY COUNTS (IN / OUT)", "mcrActivity", Y
    AddMenuButton tmpName, "SIGN OUT (DATASHEET BACKUP)", "mcrSignOutSheet", Y
    Y = Y + 180   ' gap before admin block
    AddMenuButton tmpName, "MIDNIGHT EXPORT (NEEDS MACROS)", "mcrExport", Y
    frm.Section(acDetail).Height = Y + 240
    frm.OnLoad = "[Event Procedure]"
    WriteMainMenuCode frm

    DoCmd.Save acForm, tmpName
    DoCmd.Close acForm, tmpName
    DoCmd.Rename "frmMain", acForm, tmpName
End Sub

' Title + banner come from tblConfig at open, so a new post re-brands
' by editing config rows, never the form. Also refreshes the AppTitle
' database property so the window chrome follows config.
Private Sub WriteMainMenuCode(frm As Form)
    Dim s As String
    s = "Private Sub Form_Load()" & vbCrLf
    s = s & "    Dim t As String" & vbCrLf
    s = s & "    t = Cfg(""AppTitle"", ""Site Control DEMO"")" & vbCrLf
    s = s & "    Me.Caption = t" & vbCrLf
    s = s & "    Me.Label0.Caption = UCase$(t)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    CurrentDb.Properties(""AppTitle"") = t" & vbCrLf
    s = s & "    Application.RefreshTitleBar" & vbCrLf
    s = s & "End Sub"
    frm.Module.AddFromString s
End Sub

Private Sub AddMenuButton(frmName As String, cap As String, clickExpr As String, ByRef Y As Long)
    Dim btn As Control
    Set btn = CreateControl(frmName, acCommandButton, acDetail, , , 240, Y, 4320, 450)
    btn.Caption = cap
    btn.OnClick = clickExpr
    btn.FontSize = 11
    Y = Y + 540
End Sub

'------------------------------------------------------------------
' Menu macros. Created ONLY IF MISSING - they ship prebuilt in the
' drop-in; this exists so a bare-file SetupNewSite still yields a
' working menu. Legacy macro text via LoadFromText (measured: the
' modern _AXL comment form imports as an inert comment; legacy
' Action/Argument lines import AND execute).
'------------------------------------------------------------------
Private Sub BuildMenuMacros()
    MakeMacroIfMissing "mcrSignIn", MacroOpenForm("frmCheckIn")
    MakeMacroIfMissing "mcrSearch", MacroOpenForm("frmSearch")
    MakeMacroIfMissing "mcrActivity", MacroOpenForm("frmActivity")
    MakeMacroIfMissing "mcrPrintMuster", _
        "Begin" & vbCrLf & _
        "    Action =""OpenReport""" & vbCrLf & _
        "    Argument =""rptMuster""" & vbCrLf & _
        "    Argument =""2""" & vbCrLf & _
        "    Argument =""""" & vbCrLf & _
        "    Argument =""""" & vbCrLf & _
        "    Argument =""0""" & vbCrLf & _
        "End"
    MakeMacroIfMissing "mcrSignOutSheet", _
        "Begin" & vbCrLf & _
        "    Action =""OpenQuery""" & vbCrLf & _
        "    Argument =""qryCheckOut""" & vbCrLf & _
        "    Argument =""0""" & vbCrLf & _
        "    Argument =""1""" & vbCrLf & _
        "End"
    MakeMacroIfMissing "mcrExport", MacroRunCode("MenuExport()")
End Sub

Private Function MacroOpenForm(frmName As String) As String
    MacroOpenForm = "Begin" & vbCrLf & _
        "    Action =""OpenForm""" & vbCrLf & _
        "    Argument =""" & frmName & """" & vbCrLf & _
        "    Argument =""0""" & vbCrLf & _
        "    Argument =""""" & vbCrLf & _
        "    Argument =""""" & vbCrLf & _
        "    Argument =""""" & vbCrLf & _
        "    Argument =""0""" & vbCrLf & _
        "End"
End Function

Private Function MacroRunCode(fn As String) As String
    MacroRunCode = "Begin" & vbCrLf & _
        "    Action =""RunCode""" & vbCrLf & _
        "    Argument =""" & fn & """" & vbCrLf & _
        "End"
End Function

Private Sub MakeMacroIfMissing(mName As String, body As String)
    Dim o As AccessObject
    For Each o In CurrentProject.AllMacros
        If StrComp(o.Name, mName, vbTextCompare) = 0 Then BLog "skipped " & mName & " (already exists)": Exit Sub
    Next o
    BLog "created " & mName
    Dim p As String, f As Integer
    p = Environ$("TEMP") & "\" & mName & "_build.txt"
    f = FreeFile
    Open p For Output As #f
    Print #f, "Version =196611"
    Print #f, "ColumnsShown =8"
    Print #f, body
    Close #f
    Application.LoadFromText acMacro, mName, p
    Kill p
End Sub

' Make frmMain open automatically when the .accdb opens (work PC friendly).
' Hold Shift while opening the database to bypass.
Private Sub SetStartupForm(formName As String)
    Dim db As DAO.Database, prp As DAO.Property
    Set db = CurrentDb
    On Error Resume Next
    db.Properties("StartupForm") = formName
    If Err.Number <> 0 Then
        Err.Clear
        Set prp = db.CreateProperty("StartupForm", dbText, formName)
        db.Properties.Append prp
    End If
    On Error GoTo 0
End Sub

'==================================================================
' MENU BUTTON TARGETS (public functions so "=Fn()" expressions work)
'==================================================================
Public Function MenuOpenCheckIn()
    DoCmd.OpenForm "frmCheckIn"
End Function

' Sign-out lives on the unified Gate Log now; kept as an alias.
Public Function MenuOpenCheckOut()
    DoCmd.OpenForm "frmCheckIn"
End Function

' Opens the unified muster (one sheet per crew, ALL OTHER PERSONNEL last)
' in print preview; one Ctrl+P prints the whole set.
Public Function MenuMusterAll()
    DoCmd.OpenReport "rptMuster", acViewPreview
End Function

Public Function MenuActivity()
    DoCmd.OpenForm "frmActivity"
End Function

Public Function MenuSearch()
    DoCmd.OpenForm "frmSearch"
End Function

Public Function MenuExport()
    ExportDailyLog
End Function

' ---------------------------------------------------------------------------
' SAFETY GUARD (added 11/25/2026): the Build routines recreate forms/queries
' from scratch and would wipe the customised layouts, Orientation Roster,
' Sign-Out screen, SharePoint backup button and bug fixes. Require the
' operator to type REBUILD before any of them run.
' ---------------------------------------------------------------------------
Private Function GuardRebuild(ByVal what As String) As Boolean
    If mRebuildOK Then GuardRebuild = True: Exit Function
    If InputBox("WARNING: " & what & " rebuilds forms/queries from scratch and will UNDO the " & _
        "customisations made on 11/25/2026 (screen layouts, Orientation Roster, Sign-Out screen, " & _
        "SharePoint backup, bug fixes)." & vbCrLf & vbCrLf & "Type REBUILD to continue:", "SC_Build - are you sure?") = "REBUILD" Then
        mRebuildOK = True
        GuardRebuild = True
    End If
End Function

