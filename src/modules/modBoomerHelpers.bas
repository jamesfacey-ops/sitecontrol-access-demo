Option Compare Database
Option Explicit

' A bare coloned time ("10:21") typed into a Date/Time field coerces to
' 1899-12-30 (colonless "0600" is rejected outright). Rebuild the date part
' from the visit, keep the typed time. SILENT by design: never block a save
' at the gate - an officer with trucks queuing must always be able to save.
' Safe because zero legitimate pre-2000 values exist (measured, 14,396 rows).
Public Sub NormalizeDatelessTimes(frm As Form)
    On Error Resume Next
    If Not IsNull(frm!TimeIn) Then
        If frm!TimeIn < #1/1/2000# Then
            frm!TimeIn = DateValue(Nz(frm!VisitDate, Date)) + TimeValue(frm!TimeIn)
        End If
    End If
    If Not IsNull(frm!TimeOut) Then
        If frm!TimeOut < #1/1/2000# Then
            frm!TimeOut = DateValue(Nz(frm!SignOutDate, Nz(frm!VisitDate, Date))) + TimeValue(frm!TimeOut)
            If Not IsNull(frm!TimeIn) Then
                If frm!TimeOut < frm!TimeIn Then frm!TimeOut = frm!TimeOut + 1   ' crossed midnight
            End If
        End If
    End If
End Sub

' Friendly time parser for low computer-skill users.
' Accepts: 0600, 600, 6, 06, 6am, 6 pm, 06:00, 6:30pm, noon, midnight, 2400(->0000), 06.30
' Sets outMil to HHMM (0..2359) and returns True when valid; False for blank or garbage.
Public Function ParseTime(ByVal raw As Variant, ByRef outMil As Long) As Boolean
    Dim s As String, ap As String, h As Long, m As Long, parts() As String
    ParseTime = False
    outMil = -1
    s = LCase(Trim(Nz(raw, "")))
    If Len(s) = 0 Then Exit Function
    s = Replace(s, ".", ":")
    If s = "noon" Then outMil = 1200: ParseTime = True: Exit Function
    If s = "midnight" Then outMil = 0: ParseTime = True: Exit Function
    ap = ""
    If Len(s) >= 2 Then
        If Right(s, 2) = "am" Then ap = "am": s = Trim(Left(s, Len(s) - 2))
        If Right(s, 2) = "pm" Then ap = "pm": s = Trim(Left(s, Len(s) - 2))
    End If
    s = Replace(s, " ", "")
    If Len(s) = 0 Then Exit Function
    h = -1: m = 0
    If InStr(s, ":") > 0 Then
        parts = Split(s, ":")
        If UBound(parts) <> 1 Then Exit Function
        If Not IsAllDigits(parts(0)) Or Not IsAllDigits(parts(1)) Then Exit Function
        h = CLng(parts(0)): m = CLng(parts(1))
    Else
        If Not IsAllDigits(s) Then Exit Function
        Select Case Len(s)
            Case 1, 2: h = CLng(s): m = 0
            Case 3:    h = CLng(Left(s, 1)): m = CLng(Mid(s, 2, 2))
            Case 4:    h = CLng(Left(s, 2)): m = CLng(Mid(s, 3, 2))
            Case Else: Exit Function
        End Select
    End If
    If ap = "am" Then
        If h = 12 Then h = 0
    ElseIf ap = "pm" Then
        If h < 12 Then h = h + 12
    End If
    If h = 24 And m = 0 Then h = 0
    If h < 0 Or h > 23 Then Exit Function
    If m < 0 Or m > 59 Then Exit Function
    outMil = h * 100 + m
    ParseTime = True
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    IsAllDigits = False
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789", Mid(s, i, 1)) = 0 Then Exit Function
    Next i
    IsAllDigits = True
End Function

' HHMM (0..2359) or -1 if blank/invalid. For form code.
Public Function MilOf(ByVal raw As Variant) As Long
    Dim v As Long
    If ParseTime(raw, v) Then MilOf = v Else MilOf = -1
End Function

' Access time literal #hh:nn:00# from an HHMM value. For dynamic SQL.
Public Function MilToLit(ByVal mil As Long) As String
    MilToLit = "#" & Format(mil \ 100, "00") & ":" & Format(mil Mod 100, "00") & ":00#"
End Function

' Canonical 4-digit display string from HHMM (e.g. 0600).
Public Function MilToStr(ByVal mil As Long) As String
    MilToStr = Format(mil, "0000")
End Function

' Convert an HHMM value to a real datetime on the given date.
Public Function MilToDateTime(ByVal baseDate As Variant, ByVal mil As Long) As Date
    MilToDateTime = CDate(Nz(baseDate, Date)) + TimeSerial(mil \ 100, mil Mod 100, 0)
End Function
