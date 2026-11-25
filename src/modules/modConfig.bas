'==================================================================
' modConfig - site configuration access (tblConfig key/value store)
' A new post configures itself by editing tblConfig rows; code and
' design read site facts through Cfg() and never hardcode them.
'==================================================================
Option Compare Database
Option Explicit

' Read a config value. NEVER raises and never returns an error value:
' if tblConfig is missing, the key is absent, or the stored value is
' blank, the supplied fallback comes back instead. Safe to call from
' report headers and control sources - a config lookup must never be
' the reason a muster fails to print.
Public Function Cfg(ByVal key As String, Optional ByVal fallback As Variant = "") As Variant
    On Error GoTo bail
    Dim v As Variant
    v = DLookup("ConfigValue", "tblConfig", "ConfigKey='" & Replace(key, "'", "''") & "'")
    If IsNull(v) Then GoTo bail
    If Len(Trim$(v & "")) = 0 Then GoTo bail
    Cfg = v
    Exit Function
bail:
    Cfg = fallback
End Function
