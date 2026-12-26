VERSION 1.0 CLASS
BEGIN
    MultiUse = -1  'True
    Persistable = 0  'NotPersistable
    DataBindingBehavior = 0  'vbNone
    DataSourceBehavior  = 0  'vbNone
    MTSTransactionMode  = 0	'NotAnMTSObject
END
Attribute VB_Name = "clsSettingsFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' add your member fields and procedures here
' clsSettingsFolder.cls
Option Explicit

Private _path As String
Private _isValid As Boolean
Private _invalidReason As String
Private _istwinBASIC As Boolean
Private _tBVersion As Integer

Public Property Let IstwinBASIC(ByVal value As Boolean)
    _istwinBASIC = value
End Property

Public Property Get IstwinBASIC() As Boolean
    IstwinBASIC = _istwinBASIC
End Property

Public Property Get tBVersion() As Integer
    tBVersion = _tBVersion
End Property

Public Property Get Path() As String
    Path = _path
End Property

Public Property Let Path(ByVal value As String)
    _path = value
    ValidatePath
End Property

Public Property Get IsValid() As Boolean
    IsValid = _isValid
End Property

Public Property Get InvalidReason() As String
    InvalidReason = _invalidReason
End Property

Public Sub ForceValid()
    ' used when a new folder is created and hasn't been extracted to yet
    _isValid = True
End Sub

Private Sub ValidatePath()

    If _path = "" Then
        _isValid = False
        _invalidReason = "Path is empty."
        
    ElseIf Not fso.FolderExists(_path) Then
        _isValid = False
        _invalidReason = "Folder does not exist."
        
    ElseIf _istwinBASIC And (Not fso.FileExists(_path & "\twinBASIC.exe")) Then
        _isValid = False
        _invalidReason = "Folder does not contain twinBASIC."
        
    ElseIf _istwinBASIC And GettwinBASICVersion() = 0 Then
        _isValid = False
        _invalidReason = "twinBASIC folder contains unkown version."
    
    Else
        _isValid = True
        _invalidReason = ""
        
    End If
End Sub

Private Function GettwinBASICVersion() As Integer

    ' reads the version with the shared helper in modtBHelper and caches it for the tBVersion property
    _tBVersion = GetTBVersionInFolder(_path)
    GettwinBASICVersion = _tBVersion
    
End Function

Public Sub Refresh()

    ' re-reads the folder, e.g. after a newer twinBASIC version has been unzipped into it,
    ' so IsValid, InvalidReason and tBVersion reflect what is on disk now
    ValidatePath
    
End Sub