Attribute VB_Name = "modMain"
Option Explicit

' ============================================================
'  File Properties editor - entry point and helpers
'  Run: modMain.main
' ============================================================

Public Type PropDef
    PName As String      ' property name
    PKind As Long        ' 0 = text field, 1 = dropdown list
    DefVal As String     ' default value / text expression (used if property does not exist)
    ItemList As String   ' dropdown items separated by vbLf
End Type

Public swApp As SldWorks.SldWorks
Public swModel As SldWorks.ModelDoc2
Public Defs() As PropDef
Public DefCount As Long

Public Const KIND_TEXT As Long = 0
Public Const KIND_LIST As Long = 1

Private Const CUST_TEXT As Long = 30     ' swCustomInfoText
Private Const ADD_REPLACE As Long = 1    ' swCustomPropertyReplaceValue

Sub main()
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Open a part or an assembly first.", vbExclamation, "File Properties"
        Exit Sub
    End If
    LoadSettings
    frmProps.Show vbModal
End Sub

' ---------------- SolidWorks helpers ----------------

Public Function ActiveConfigName() As String
    On Error Resume Next
    ActiveConfigName = swModel.ConfigurationManager.ActiveConfiguration.Name
End Function

Public Function FileNameOnly() As String
    Dim p As String
    p = swModel.GetPathName
    If Len(p) = 0 Then p = swModel.GetTitle
    FileNameOnly = Mid$(p, InStrRev(p, "\") + 1)
End Function

' cfg = "" -> file-level ("Custom" tab); otherwise configuration specific
Public Function GetProp(ByVal cfg As String, ByVal nm As String, ByRef found As Boolean, Optional ByRef evaluated As String) As String
    Dim mgr As SldWorks.CustomPropertyManager
    Dim names As Variant
    Dim i As Long
    Dim v As String, r As String, w As Boolean
    Dim realName As String

    found = False
    evaluated = ""
    Set mgr = swModel.Extension.CustomPropertyManager(cfg)
    If mgr Is Nothing Then Exit Function
    names = mgr.GetNames
    If IsArray(names) Then
        For i = LBound(names) To UBound(names)
            If StrComp(CStr(names(i)), nm, vbTextCompare) = 0 Then
                found = True
                realName = CStr(names(i))
                Exit For
            End If
        Next i
    End If
    If found Then
        mgr.Get5 realName, False, v, r, w
        GetProp = v          ' text expression
        evaluated = r        ' evaluated (resolved) value
    End If
End Function

Public Sub SetProp(ByVal cfg As String, ByVal nm As String, ByVal val As String)
    Dim mgr As SldWorks.CustomPropertyManager
    Set mgr = swModel.Extension.CustomPropertyManager(cfg)
    If mgr Is Nothing Then Exit Sub
    mgr.Add3 nm, CUST_TEXT, val, ADD_REPLACE
End Sub

' Tokens usable in default values: {FILE} {CONFIG} {DATE} {USER}
Public Function ExpandTokens(ByVal s As String, ByVal cfg As String) As String
    Dim c As String
    c = cfg
    If Len(c) = 0 Then c = ActiveConfigName()
    s = Replace(s, "{FILE}", FileNameOnly())
    s = Replace(s, "{CONFIG}", c)
    s = Replace(s, "{DATE}", Format$(Date, "dd.mm.yy"))
    s = Replace(s, "{USER}", Environ$("USERNAME"))
    ExpandTokens = s
End Function

' ---------------- list helpers ----------------

Public Function CleanItems(ByVal s As String) As String
    Dim parts() As String, i As Long, t As String, res As String
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    parts = Split(s, vbLf)
    For i = LBound(parts) To UBound(parts)
        t = Trim$(Replace(parts(i), "|", "/"))
        If Len(t) > 0 Then
            If Len(res) > 0 Then res = res & vbLf
            res = res & t
        End If
    Next i
    CleanItems = res
End Function

Public Sub FillCombo(cb As Object, ByVal items As String)
    Dim parts() As String, i As Long
    cb.Clear
    If Len(items) = 0 Then Exit Sub
    parts = Split(items, vbLf)
    For i = LBound(parts) To UBound(parts)
        cb.AddItem parts(i)
    Next i
End Sub

' ---------------- settings storage ----------------
' File: %APPDATA%\SWPropEditor\settings.txt  (UTF-8)
' One property per line:  Name <TAB> Kind(0/1) <TAB> Default <TAB> item1|item2|item3

Public Function SettingsPath() As String
    Dim p As String
    p = Environ$("APPDATA") & "\SWPropEditor"
    If Len(Dir$(p, vbDirectory)) = 0 Then MkDir p
    SettingsPath = p & "\settings.txt"
End Function

Private Sub AddDef(ByVal nm As String, ByVal kind As Long, ByVal defVal As String, ByVal items As String)
    DefCount = DefCount + 1
    ReDim Preserve Defs(1 To DefCount)
    Defs(DefCount).PName = nm
    Defs(DefCount).PKind = kind
    Defs(DefCount).DefVal = defVal
    Defs(DefCount).ItemList = Replace(items, "|", vbLf)
End Sub

Public Sub LoadSettings()
    Dim p As String, txt As String, lines() As String, parts() As String
    Dim i As Long

    DefCount = 0
    ReDim Defs(1 To 1)
    p = SettingsPath()
    If Len(Dir$(p)) = 0 Then
        LoadDefaults
        SaveSettings
        Exit Sub
    End If

    txt = ReadUtf8(p)
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lines = Split(txt, vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            parts = Split(lines(i), vbTab)
            If UBound(parts) >= 1 Then
                AddDef parts(0), CLng(Val(parts(1))), _
                       IIf(UBound(parts) >= 2, parts(2), ""), _
                       IIf(UBound(parts) >= 3, parts(3), "")
            End If
        End If
    Next i
End Sub

Public Sub SaveSettings()
    Dim s As String, i As Long
    For i = 1 To DefCount
        s = s & Replace(Defs(i).PName, vbTab, " ") & vbTab & _
            CStr(Defs(i).PKind) & vbTab & _
            Replace(Replace(Defs(i).DefVal, vbTab, " "), vbLf, " ") & vbTab & _
            Replace(Defs(i).ItemList, vbLf, "|") & vbLf
    Next i
    WriteUtf8 SettingsPath(), s
End Sub

Private Sub LoadDefaults()
    DefCount = 0
    ReDim Defs(1 To 1)
    AddDef "Weight", KIND_TEXT, """SW-Mass@@{CONFIG}@{FILE}""", ""
    AddDef "Volume", KIND_TEXT, """SW-Volume@@{CONFIG}@{FILE}""", ""
    AddDef "DEV_Surface_Area", KIND_TEXT, """SW-SurfaceArea@@{CONFIG}@{FILE}""", ""
    AddDef "Material", KIND_TEXT, """SW-Material@@{CONFIG}@{FILE}""", ""
    AddDef "Revision", KIND_LIST, "P", "P|A|B|C|D"
    AddDef "Author", KIND_TEXT, "{USER}", ""
    AddDef "Date_create", KIND_TEXT, "{DATE}", ""
    AddDef "DEV_Surface_Area_Coat", KIND_TEXT, "None", ""
    AddDef "Version", KIND_TEXT, "V1", ""
    AddDef "FileName", KIND_TEXT, "$PRP:""SW-File Name""", ""
    AddDef "ConfigurationsName", KIND_TEXT, "$PRP:""SW-Configuration Name""", ""
    AddDef "Units", KIND_LIST, "pieces", "pieces|kg|m|set"
    AddDef "Description", KIND_TEXT, "", ""
    AddDef "DEV_FileNameUI", KIND_TEXT, "$PRP:""SW-File Name""-$PRP:""SW-Configuration Name""", ""
    AddDef "DEV_DOCUM_NUMB", KIND_TEXT, "", ""
    AddDef "DEV_Stream_task", KIND_TEXT, "", ""
    AddDef "DEV_Name_Project", KIND_TEXT, "", ""
    AddDef "DEV_Classification", KIND_TEXT, "", ""
    AddDef "DEV_Stream", KIND_TEXT, "", ""
    AddDef "DEV_PROJ_NUMB", KIND_TEXT, "", ""
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadUtf8 = st.ReadText
    st.Close
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal s As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    st.SaveToFile path, 2
    st.Close
End Sub
