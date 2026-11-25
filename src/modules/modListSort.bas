Option Compare Database
Option Explicit

' ---------------------------------------------------------------------------
' Click-a-column-heading sorting for list boxes (ColumnHeads = Yes).
'   In a form:  Private Sub lstX_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'                   ListHeaderMouseDown Me.lstX, X, Y
'               End Sub
'   After code sets lstX.RowSource to fresh SQL, call ListSortReapply Me.lstX
'   To drop the heading sort (e.g. Sort-by combo changed), call ListSortClear Me.lstX
' First click on a heading = A-Z / oldest first; click again = reverse.
' Sorted heading gets an up/down arrow. State lives in lst.Tag (runtime only).
' ---------------------------------------------------------------------------

Private Const SEP As String = "~|~"

Public Sub ListHeaderMouseDown(lst As Object, ByVal X As Single, ByVal Y As Single)
    On Error GoTo eh
    Dim col As Integer, base As String, curCol As Integer, curDir As String
    If Not lst.ColumnHeads Then Exit Sub
    If Y > lst.FontSize * 25.5 Then Exit Sub          ' not on the heading row
    col = ColumnAtX(lst, X)
    If col < 0 Then Exit Sub
    ReadState lst, base, curCol, curDir
    If curCol = col Then
        curDir = IIf(curDir = "ASC", "DESC", "ASC")
    Else
        curCol = col: curDir = "ASC"
    End If
    ApplyListSort lst, base, curCol, curDir
    Exit Sub
eh:
    ' never break the form over a sort click
End Sub

Public Sub ListSortReapply(lst As Object)
    On Error Resume Next
    Dim base As String, curCol As Integer, curDir As String
    If Len(lst.Tag) = 0 Then Exit Sub
    ReadState lst, base, curCol, curDir
    If curCol >= 0 Then ApplyListSort lst, base, curCol, curDir
End Sub

Public Sub ListSortClear(lst As Object)
    Dim base As String, curCol As Integer, curDir As String
    If Len(lst.Tag) > 0 Then
        ReadState lst, base, curCol, curDir
        lst.Tag = ""
        If lst.RowSource <> base Then lst.RowSource = base
    End If
End Sub

' --- internals --------------------------------------------------------------

Private Function SortExpr(ByVal nm As String) As String
    ' mm/dd/yyyy text sorts as yyyymmdd so dates order correctly across months/years
    Dim f As String
    f = "q.[" & nm & "]"
    SortExpr = "IIf(" & f & " Like '##/##/####*', Mid(" & f & ",7,4) & Left(" & f & ",2) & Mid(" & f & ",4,2) & Mid(" & f & ",11), " & f & ")"
End Function

Private Sub ReadState(lst As Object, ByRef base As String, ByRef col As Integer, ByRef dir As String)
    Dim p() As String
    col = -1: dir = "ASC": base = lst.RowSource
    If Len(lst.Tag) = 0 Then Exit Sub
    p = Split(lst.Tag, SEP)
    If UBound(p) < 3 Then Exit Sub
    col = CInt(p(1)): dir = p(2)
    ' if form code replaced the RowSource since we sorted, that is the new base
    If lst.RowSource = p(3) Then base = p(0) Else base = lst.RowSource
End Sub

Private Function ColumnAtX(lst As Object, ByVal X As Single) As Integer
    Dim w() As String, i As Integer, cum As Single
    ColumnAtX = -1
    w = Split(lst.ColumnWidths, ";")
    cum = 30                                  ' list border
    For i = 0 To lst.ColumnCount - 1
        If i <= UBound(w) Then
            If Len(Trim(w(i))) > 0 Then cum = cum + CSng(w(i)) Else cum = cum + 1440
        Else
            cum = cum + 1440
        End If
        If X < cum Then ColumnAtX = i: Exit Function
    Next
End Function

Private Sub ApplyListSort(lst As Object, ByVal base As String, ByVal col As Integer, ByVal dir As String)
    Dim src As String, qd As Object, i As Integer, nm As String, hdr As String
    Dim sel As String, ord As String, sorted As String
    src = Trim(base)
    Do While Right(src, 1) = ";" Or Right(src, 1) = " " Or Right(src, 1) = vbCr Or Right(src, 1) = vbLf
        src = Left(src, Len(src) - 1)
    Loop
    If InStr(src, " ") = 0 Then src = "[" & src & "]" Else src = "(" & src & ")"
    Set qd = CurrentDb.CreateQueryDef("", "SELECT * FROM " & src & " AS q")
    If col > qd.Fields.Count - 1 Then Exit Sub
    For i = 0 To qd.Fields.Count - 1
        nm = qd.Fields(i).Name
        hdr = nm
        If i = col Then hdr = nm & " " & IIf(dir = "ASC", ChrW(9650), ChrW(9660))
        sel = sel & ", q.[" & nm & "] AS [" & hdr & "]"
    Next
    ord = SortExpr(qd.Fields(col).Name) & " " & dir
    ' tie-breakers: the next visible columns (normally Last Name, First Name), A-Z
    For i = 1 To qd.Fields.Count - 1
        If i <> col And lst.ColumnCount > i Then
            ord = ord & ", " & SortExpr(qd.Fields(i).Name)
            If i >= 2 Then Exit For
        End If
    Next
    sorted = "SELECT " & Mid(sel, 3) & " FROM " & src & " AS q ORDER BY " & ord & ";"
    lst.RowSource = sorted
    lst.Tag = base & SEP & col & SEP & dir & SEP & sorted
End Sub
