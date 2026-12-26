Attribute VB_Name = "modtBHelper"
Type SHFILEOPSTRUCT
    hWnd As Long
    wFunc As Long
    pFrom As String
    pTo As String
    fFlags As Integer
    fAnyOperationsAborted As Boolean
    hNameMappings As Long
    lpszProgressTitle As String
End Type

Declare Function SHFileOperation Lib "shell32.dll" Alias "SHFileOperationA" (lpFileOp As SHFILEOPSTRUCT) As Long
    
Public FO_DELETE As Long = &H3
Public FOF_ALLOWUNDO As Long = &H40

Public Const FO_COPY = &H2
Public Const FOF_SILENT = &H4
Public Const FOF_NOCONFIRMATION = &H10

Public Declare Function SHFO_UnZip Lib "shell32" Alias "SHFileOperationW" (ByVal lpFileOp As Long) As Long

Declare Function URLDownloadToFile Lib "urlmon" Alias "URLDownloadToFileA" (ByVal pCaller As Long, ByVal szURL As String, _
ByVal szFileName As String, ByVal dwReserved As Long, ByVal lpfnCB As Long) As Long

Public BINDF_GETNEWESTVERSION As Long = &H10
    
Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, _
ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
    
Public SW_HIDE As Integer = 0

Public Sub ConfigureCustomButton(theButton As ucCustomButton, buttonCaption As String, bkColor As OLE_COLOR, frColor As OLE_COLOR, _
    resID As ResourceID, iconSize As Integer, startEnabled As Boolean, boldFont As Boolean, _
    Optional borderColor As OLE_COLOR = 0, Optional borderWidth As Integer = 0)
    
    'WriteToDebugLogFile "       ConfigureCustomButton identifier " & IIf(buttonCaption = "", pngImagePath, buttonCaption)
    
    Dim dpiScale As Double = GetDPIScale()
    
    ' new button configuration code from AARays on VBForums
    With theButton
        .Caption = buttonCaption
        .BackColor = bkColor
        .ForeColor = frColor
        If borderWidth > 0 Then
            .BorderColor = borderColor
            .BorderWidth = borderWidth
        End If
        .FontSize = 11
        .BorderRadius = 3 * dpiScale
        .FontBold = boldFont
        '.PngIconPath = pngImagePath
        .ButtonImagePtr = GetImagePtr(resID)
        .IconSize = iconSize * dpiScale
        .IconSpacing = 8 * dpiScale
        .Enabled = startEnabled
    End With
    
End Sub

Public Sub WriteToDebugLogFile(logFileLine As String)
    'Dim debugLogFile As TextStream
    
    ' its possible that a user control can call this before the form load event triggers
    If fso Is Nothing Then
        'Set fso = New FileSystemObject
        Debug.Print "fso is nothing: message is " & logFileLine
        Exit Sub
    End If

    Dim logFileName As String = App.Path & "\debug_log.txt"
    Static debugLogFile As TextStream
    
    ' if this was not used then no reason to close it
    If logFileLine = "CLOSE" And debugLogFile Is Nothing Then Exit Sub

    ' open this once during app run
    On Error GoTo errorHandler
    If debugLogFile Is Nothing Then
        
        Set debugLogFile = fso.OpenTextFile(logFileName, ForAppending, True)
    End If
    
    'Set debugLogFile = fso.OpenTextFile(logFileName, ForAppending, True)
    
    debugLogFile.WriteLine(Format(Now, "mm/dd/yy hh:MM:ss") & ": " & logFileLine)
    
    ' only close it if this is received - which should only be during form1 unload
    If logFileLine = "CLOSE" Then debugLogFile.Close()
    'debugLogFile.Close()
    
errorHandler:
    ' just skip if there is an error 
    If Err.Number <> 0 Then
        Debug.Print "WriteToDebugLogFile error " & Err.Description
    End If
End Sub

Public Function PixelsToTwips(pixels As Long) As Long
    PixelsToTwips = pixels * Screen.TwipsPerPixelY
End Function

' add your procedures here
Public tbHelperSettings As clsSettings
Public fso As FileSystemObject
Public chgLogs As New colChangeLogItems
Public githubReleasesURL As String = "https://github.com/twinbasic/twinbasic/releases"
Public activityLog As ucActivityLog

Public Function GetTBVersionInFolder(ByVal tBFolder As String) As Integer

    ' the single place that reads the twinBASIC version from <tBFolder>\ide\build.js
    ' used directly by Form1 and by clsSettingsFolder (GettwinBASICVersion)
    ' returns 0 when the folder/file is missing or no version marker is found
    Dim fileWithVersionInfo As String
    Dim versionIndicator As String = "BETA"
    Dim fileContents As String
    Dim markerPos As Long
    
    If Len(tBFolder) = 0 Then Exit Function
    
    ' accept the folder with or without a trailing backslash
    If Right$(tBFolder, 1) <> "\" Then tBFolder = tBFolder & "\"
    fileWithVersionInfo = tBFolder & "ide\build.js"
    
    If Not fso.FileExists(fileWithVersionInfo) Then Exit Function
        
    ' open the file designated as the one with the version number
    fileContents = fsoFileRead(fileWithVersionInfo)
    
    ' parse the text for the version number (the 4 characters following the indicator)
    markerPos = InStr(fileContents, versionIndicator)
    If markerPos = 0 Then Exit Function
    
    GetTBVersionInFolder = CInt(Val(Mid$(fileContents, markerPos + Len(versionIndicator) + 1, 4)))
    
End Function

Public Function fsoFileRead(filePath As String) As String
    
    If Not fso.FileExists(filePath) Then Return "Failed fsoFileRead"
    
    On Error GoTo readError
    
    Dim fso As New Scripting.FileSystemObject
        Dim fileToRead As TextStream
        
        Set fileToRead = fso.OpenTextFile(filePath, ForReading)
            fsoFileRead = fileToRead.ReadAll()
readError:
        If fsoFileRead = vbNullString Then
            MsgBox("Unable to read " & filePath, "error", "FileRead")
        End If
        fileToRead.Close()
    Set fso = Nothing
    
End Function

Public Function GettBParentFolder() As String
        
    Dim idx As Integer
    Dim slashCount As Integer
        
    ' loop backwards until the second \ is found - which will indicate where
    ' the parent folder for twinBASIC is
    For idx = Len(tbHelperSettings.twinBASICFolder.Path) To 1 Step -1
        If Mid(tbHelperSettings.twinBASICFolder.Path, idx, 1) = "\" Then slashCount += 1
        If slashCount = 2 Then Exit For
    Next
        
    ' truncate the value in the textbox holding the install folder, to get the parent folder
    GettBParentFolder = Left(tbHelperSettings.twinBASICFolder.Path, idx)
        
End Function

Public Function IsCodeRunningInTheIDE() As Boolean
    
    Dim strFileName As String
    Dim lngCount As Long

    strFileName = String(255, 0)
    lngCount = GetModuleFileName(App.hInstance, strFileName, 255)
    strFileName = Left(strFileName, lngCount)
    
    IsCodeRunningInTheIDE = Not InStr(UCase(strFileName), "TWINBASIC_WIN32") = 0
     
End Function

Public Function IsProcessRunning(ByVal ProcessName As String) As Boolean
    
    ' is twinBASIC running? 
    Dim objWMI As Object, colProcesses As Variant, objProcess As Variant

    ' Get the WMI service object
    Set objWMI = GetObject("winmgmts:\\")

    ' Query for processes
    Set colProcesses = objWMI.ExecQuery("Select * From Win32_Process Where Name='" & ProcessName & "'")

    ' Check if any processes matching the name were found
    If colProcesses.Count > 0 Then
        IsProcessRunning = True
    Else
        IsProcessRunning = False
    End If

    ' Clean up objects
    Set objProcess = Nothing
    Set colProcesses = Nothing
    Set objWMI = Nothing
    
End Function

Public Sub UpdateActivityLog(statMessage As String, Optional updatePreviousStatus As Boolean = False)
    
    'WriteToDebugLogFile("In ShowStatusMessage " & statMessage)
    ' write the message to the activity log
    If updatePreviousStatus Then
        activityLog.AddEntry "", statMessage, True
    Else
        activityLog.AddEntry Format(Now, "MM/dd/yy hh:mm:ss AM/PM: "), statMessage
    End If

   ' WriteToDebugLogFile("Out ShowStatusMessage ")
End Sub

Private Sub CenterPanel(pnlToCenter As Frame, Optional inObject As Object)
    
    ' default the object to center the panel in to Form1 if
    ' none is supplied
    If inObject Is Nothing Then
        Set inObject = Form1
    End If
        
    Dim x As Long, y As Long
    x = (inObject.Width - pnlToCenter.Width) \ 2
    y = (inObject.Height - pnlToCenter.Height) \ 2
    pnlToCenter.Left = x
    pnlToCenter.Top = y
        
End Sub

Public currentPanelTop As Long
Public currentPanelLeft As Long
Private picIcon As PictureBox

Public Sub ShowPanelView(innerPanel As Frame, Optional radius As Long = 10)
    
    ' this will be called to display a hidden panel / frames 
    ' use the parent "frame panel" as the drop shadow for the "frame form"
    Dim parentPanel As Frame
    If TypeOf innerPanel Is Frame Then
        Set parentPanel = innerPanel.Container
    End If
    
    currentPanelTop = parentPanel.Top
    currentPanelLeft = parentPanel.Left
    
    ApplyRoundedRegion parentPanel, radius
    parentPanel.BackColor = RGB(180, 180, 180)  ' light gray shadow
    
    innerPanel.BackColor = RGB(240, 240, 240)   ' lighter background
    
    ' ensure the size creates a border around the inner panel
    innerPanel.Left = 100
    innerPanel.Top = 120
        
    parentPanel.Width = innerPanel.Width + 90
    parentPanel.Height = innerPanel.Height + 100
    
    Debug.Print "Current height/width values: " & parentPanel.Height & " / " & parentPanel.Width
    
    ' make sure the outside panel has enough room for the inner panel DPI
    'parentPanel.Width = (innerPanel.Width * Screen.TwipsPerPixelX) + (90 * Screen.TwipsPerPixelX)
    'parentPanel.Height = (innerPanel.Height * Screen.TwipsPerPixelY) + (100 * Screen.TwipsPerPixelY)
    
    Debug.Print "width calc: " & (innerPanel.Width * Screen.TwipsPerPixelX) + (90 * Screen.TwipsPerPixelX)
    Debug.Print "height calc: " & (innerPanel.Height * Screen.TwipsPerPixelY) + (100 * Screen.TwipsPerPixelY)
        
    ApplyRoundedRegion innerPanel, 12
    
    CenterPanel parentPanel                ' center the parent of the inner panel in the mail form
    CenterPanel innerPanel, parentPanel    ' center the inner panel in the parent
    
    ' add icon to the panel
    Set picIcon = Form1.picPanelIcon
    ' If InStr(innerPanel.Name, "Revert") > 0 Then
    '     DisplayPanelIcon "revert panel icon.png", innerPanel
    
    ' ElseIf InStr(innerPanel.Name, "ViewLog") > 0 Then
    '     DisplayPanelIcon "logHistorypanel icon.png", innerPanel
        
    ' ElseIf InStr(innerPanel.Name, "Folder") > 0 Then
    '     DisplayPanelIcon "black_folder_open.ico", innerPanel

    ' Else
    '     DisplayPanelIcon "messagebox.png", innerPanel
            
    ' End If
    
    If InStr(innerPanel.Name, "Revert") > 0 Then
        DisplayPanelIcon resRevertPanelIcon, innerPanel
    
    ElseIf InStr(innerPanel.Name, "ViewLog") > 0 Then
        DisplayPanelIcon resLogHistoryPanelIcon, innerPanel
        
    ElseIf InStr(innerPanel.Name, "Folder") > 0 Then
        DisplayPanelIcon resBlackFolder, innerPanel

    Else
        DisplayPanelIcon resMessageBox, innerPanel
            
    End If
        
    parentPanel.Visible = True
    parentPanel.ZOrder 0

    Form1.isAPanelDisplayed = True
End Sub

Private Sub DisplayPanelIcon(iconResourceID As ResourceID, parentContainer As Frame)
    
    ' stickly for aesthetics - add an icon to the panel
   'WriteToDebugLogFile "icon requested: " & iconFileName
    
    'picIcon.Picture = LoadPicture(App.Path & "\" & iconFileName)
    picIcon.Picture = GetImageStd(iconResourceID)
    picIcon.AutoSize = True
    'picIcon.Width = picIcon.Picture.Width * Screen.TwipsPerPixelX  ' use DPI to set the icon size
    picIcon.Top = parentContainer.Top + 35
    picIcon.Left = parentContainer.Left + 60
    picIcon.PictureDpiScaling = True
    picIcon.Visible = True
    
    SetParent picIcon.hWnd, parentContainer.hWnd
    
End Sub


Public Sub HidePanelView(parentPanel As Frame)
    
    ' hide the panel and put it back where it was
    Form1.isAPanelDisplayed = False
    parentPanel.Visible = False
        
    ' put the frame back off the screen
    parentPanel.Top = currentPanelTop
    parentPanel.Left = currentPanelLeft
    
    FlushRedraws()
    
End Sub

Private Declare PtrSafe Function SHGetKnownFolderPath Lib "shell32" ( _
    ByRef rfid As GUID, _
    ByVal dwFlags As Long, _
    ByVal hToken As LongPtr, _
    ByRef pszPath As LongPtr _
) As Long

Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

' needed to declare this here, even though it is in WinDevLib because the call to it
' was failing to get the folder I was asking for
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" ( _
    ByVal lpsz As LongPtr, _
    ByRef pclsid As GUID _
) As Long

Sub GetLocalFolders()
    
    ' this retrieves the default download folder for the user
    Dim FOLDERID_Downloads As String = "{374DE290-123F-4565-9164-39C4925E467B}"
    
    Dim folderGUID As GUID
    CLSIDFromString StrPtr(FOLDERID_Downloads), folderGUID

    Dim pszPath As LongPtr
    If SHGetKnownFolderPath(folderGUID, 0, 0, pszPath) = 0 Then
        Dim newFolder As clsSettingsFolder
        newFolder.Path = SysAllocString(pszPath) & "\"
        tbHelperSettings.DownloadFolder = newFolder
        CoTaskMemFree pszPath
    End If
    
    tbHelperSettings.twinBASICFolder.Path = GettwinBASICInstallPath()
    
End Sub

Function GettwinBASICInstallPath() As String

    Dim hKey As LongPtr
    Dim result As Long
    Dim dataSize As Long
    Dim dataBuffer() As Byte
    Dim lpType As Long
    Dim regValue As String = ""

    ' Open the registry key
    result = RegOpenKeyEx(HKEY_CLASSES_ROOT, "Applications\twinBASIC.exe\shell\open\command", 0, KEY_READ, hKey)
    
    If result = 0 Then
        ' returned no error, get the value
        dataSize = 1024
        ReDim dataBuffer(dataSize - 1)
        
        result = RegQueryValueEx(hKey, "", 0, lpType, dataBuffer(0), dataSize)
        If result = 0 Then
            
            regValue = BytesToUnicodeString(dataBuffer) ' get the complete registry value
            regValue = Left(regValue, InStr(UCase(regValue), "TWINBASIC.EXE") - 1) ' to get the path, read up to the exe name
            regValue = Replace(regValue, Chr(34), "") ' remove any extra double quotes in the string
            
        End If
                       
        RegCloseKey hKey
    End If
        
    GettwinBASICInstallPath = regValue
    
End Function

Function BytesToUnicodeString(dataBuffer() As Byte) As String
    
    ' loop the databuffer to rebuild the string
    Dim i As Long
    Dim result As String

    ' every even byte is a 0, skip them to build the string, 
    ' when a 0 is encountered where a valid character should be, exit the for
    ' as everything required has been added to the string
    For i = 0 To UBound(dataBuffer) Step 2
        If dataBuffer(i) = 0 Then Exit For
        result = result & ChrW(dataBuffer(i))
    Next i

    BytesToUnicodeString = result
End Function

Private Const BASE_DPI As Long = 96

Public Function GetDPIScale() As Double
    ' code given by AARays on VBForums 
    ' I'm using the declarations in WinDevLib for the API calls referenced here (at first)
    ' Returns the system DPI scaling factor (e.g., 1.5 for 150% scaling)
    
    #If VBA7 Then
        Dim hDC As LongPtr
    #Else
        Dim hDC As Long
    #End If
    Dim CurrentDPI As Long
    Dim ScaleFactor As Double

    ' 1. Get the Device Context (DC) for the desktop window (hWnd=0)
    hDC = GetDC(0)

    If hDC <> 0 Then
        ' 2. Retrieve the current DPI value (e.g., 144 DPI for 150% scaling)
        CurrentDPI = GetDeviceCaps(hDC, LOGPIXELSX)

        ' 3. Release the Device Context (essential cleanup)
        Call ReleaseDC(0, hDC)

        ' 4. Calculate the fractional scale factor using floating-point division
        If CurrentDPI > 0 Then
            ScaleFactor = CDbl(CurrentDPI) / BASE_DPI
            GetDPIScale = ScaleFactor
        Else
            GetDPIScale = 1.0 ' Default to 1.0 (100%) if DPI failed to retrieve
        End If
    Else
        ' Failed to get DC
        GetDPIScale = 1.0
    End If
    
End Function