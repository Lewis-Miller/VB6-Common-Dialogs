Option Explicit

Public Const MAX_PATH As Long = 260


' the following api calls and structures are used within this module
Private Declare Function GetOpenFileName Lib "COMDLG32.DLL" Alias "GetOpenFileNameA" (opfn As OPENFILENAME) As Long
Private Declare Function GetSaveFileName Lib "COMDLG32.DLL" Alias "GetSaveFileNameA" (opfn As OPENFILENAME) As Long
Private Declare Function ChooseColor Lib "COMDLG32.DLL" Alias "ChooseColorA" (ptcc As TCHOOSECOLOR) As Long
Private Declare Function ChooseFont Lib "COMDLG32.DLL" Alias "ChooseFontA" (ptcf As TCHOOSEFONT) As Long
Private Declare Function SHBrowseForFolder Lib "SHELL32" (lpbi As BrowseInfo) As Long
Private Declare Function SHGetPathFromIDList Lib "SHELL32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Private Declare Function SendMessageBrowse Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Declare Function GetSysColor Lib "user32.dll" (ByVal nIndex As Long) As Long
Private Declare Function GetActiveWindow Lib "user32.dll" () As Long
Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As Any)
Private Declare Sub ILFree Lib "shell32.dll" (ByVal pidl As Long)

Private Type BrowseInfo
    hwndOwner As Long
    pIDLRoot As Long
    pszDisplayName As String
    lpszTitle As String
    ulFlags As BROWSE_OPTIONS
    lpfnCallback As Long
    lParam As Long
    iImage As Long
End Type

' Dim BIF_NONE, BIF_RETURNONLYFSDIRS, BIF_DONTGOBELOWDOMAIN, BIF_STATUSTEXT, BIF_RETURNFSANCESTORS, BIF_EDITBOX, BIF_VALIDATE, BIF_NEWDIALOGSTYLE, BIF_BROWSEINCLUDEURLS, BIF_BROWSEFORCOMPUTER, BIF_BROWSEFORPRINTER, BIF_BROWSEINCLUDEFILES, BIF_SHAREABLE
Public Enum BROWSE_OPTIONS
    BIF_NONE = &H0   ' flag added to test for empty
    BIF_RETURNONLYFSDIRS = &H1
    BIF_DONTGOBELOWDOMAIN = &H2
    BIF_STATUSTEXT = &H4&
    BIF_RETURNFSANCESTORS = &H8
    BIF_EDITBOX = &H10
    BIF_VALIDATE = &H20
    BIF_NEWDIALOGSTYLE = &H40
    BIF_BROWSEINCLUDEURLS = &H80
    BIF_BROWSEFORCOMPUTER = &H1000
    BIF_BROWSEFORPRINTER = &H2000
    BIF_BROWSEINCLUDEFILES = &H4000
    BIF_SHAREABLE = &H8000
End Enum

Private Type LOGFONT
    lfHeight As Long
    lfWidth As Long
    lfEscapement As Long
    lfOrientation As Long
    lfWeight As Long
    lfItalic As Byte
    lfUnderline As Byte
    lfStrikeOut As Byte
    lfCharSet As Byte
    lfOutPrecision As Byte
    lfClipPrecision As Byte
    lfQuality As Byte
    lfPitchAndFamily As Byte
    lfFaceName(32) As Byte
End Type

Private Type TCHOOSEFONT
    lStructSize As Long
    hwndOwner As Long
    hDC As Long  '  printer DC/IC or NULL
    lpLogFont As Long        '  ptr. to a LOGFONT struct
    iPointSize As Long         '  10 * size in points of selected font
    flags As FontFlags    '  enum. type flags
    rgbColors As Long        '  returned text color
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
    hInstance As Long
    lpszStyle As String        '  return the style field here, must be LF_FACESIZE or bigger
    nFontType As Integer        '  same value reported to the EnumFonts call back with the extra FONTTYPE bits added
    MISSING_ALIGNMENT As Integer
    nSizeMin As Long       '  minimum pt size allowed &
    nSizeMax As Long       '  max pt size allowed if CF_LIMITSIZE is used
End Type

Public Enum FontFlags
    FontScreenFonts = &H1
    FontPrinterFonts = &H2
    FontBoth = (FontScreenFonts Or FontPrinterFonts)
    FontShowHelp = &H4
    FontEnableHook = &H8
    FontEnableTemplate = &H10
    FontEnableTemplateHandle = &H20
    FontInitToLogFont = &H40
    FontUseStyle = &H80
    FontEffects = &H100
    FontApply = &H200
    FontAnsiOnly = &H400
    FontNoVectorFonts = &H800
    FontNoOEMFonst = FontNoVectorFonts
    FontNoSimulations = &H1000
    FontLimitSize = &H2000
    FontFixedPitchOnly = &H4000
    FontWYSIWYG = &H8000
    FontForceFontExist = &H10000
    FontScalableOnly = &H20000
    FontTTOnly = &H40000
    FontNoFaceSel = &H80000
    FontNoStyleSel = &H100000
    FontNoSizeSel = &H200000
End Enum

Public Enum FontType
    FontSimulated = &H8000
    FontPrinter = &H4000
    FontScreen = &H2000
    FontBold = &H100
    FontItalic = &H200
    FontRegular = &H400
End Enum

Private Type TCHOOSECOLOR
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As Long
    flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
End Type

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCusFilt(7) As Byte
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    lpFlags As Long
    nFiller(3) As Byte
    lpstrDefExt As String
    lCustData(11) As Byte
    lpReserved As Long
    dwReserved As Long
    FlagsEx As Long
End Type

Private strCurrentDirectory As String


' the next 3 Show#### functions negate the need in most cases
' to include the bastard child "comdlg32.ocx" with your application.
' function Arguments are all optional and should be self explanatory...

' ShowOpen() 'shows the open file dialog window
' ShowSave() 'shows the save file dialog window
' ShowColor() 'shows the choose color window
' showfont() and showprint() dialog not yet done...

' function relies on GetOpenFileName() api call and OPENFILENAME structure
Function ShowOpen(Optional ByVal strFilter As String, Optional ByVal strDefaultPath As String, Optional ByVal strTitle As String, Optional ByVal strDefaultExt As String, Optional ByVal strInitDir As String) As String

    ShowOpen = ShowDialogHelper(False, strFilter, strDefaultPath, strTitle, strDefaultExt, strInitDir)

End Function

' function relies on GetSaveFileName() api call and OPENFILENAME structure
Function ShowSave(Optional ByVal strFilter As String, Optional ByVal strDefaultPath As String, Optional ByVal strTitle As String, Optional ByVal strDefaultExt As String, Optional ByVal strInitDir As String) As String

    ShowSave = ShowDialogHelper(True, strFilter, strDefaultPath, strTitle, strDefaultExt, strInitDir)

End Function

' this is a helper function for the ShowOpen and ShowSave functions. You should
' not call this function from code. It initializes the OPENFILENAME structure.
' this function relies on the GetActiveWindow() api call and OPENFILENAME structure
Private Function ShowDialogHelper(ByVal ShowSaveDialog As Boolean, Optional ByVal strFilter As String, Optional ByVal strDefaultPath As String, Optional ByVal strTitle As String, Optional ByVal strDefaultExt As String, Optional ByVal strInitDir As String) As String
    ' coded by Lewis Miller

    Dim udtOpenFile As OPENFILENAME, lngResult As Long

    On Error Resume Next
    If Len(strInitDir) = 0 Then strInitDir = CurDir$
    If Len(strTitle) = 0 Then strTitle = "Select File..."
    If Len(strFilter) = 0 Then strFilter = "All Files (*.*)|*.*"
    With udtOpenFile
        .lStructSize = 88 ' Len(udtOpenFile)
        .hwndOwner = GetActiveWindow
        .lpstrInitialDir = strInitDir
        .lpstrDefExt = strDefaultExt
        .lpstrTitle = strTitle
        .lpstrFilter = Replace$(Replace$(strFilter, "|", vbNullChar), ":", vbNullChar) & vbNullChar & vbNullChar
        .nFilterIndex = 1
        .nMaxFile = 260
        .nMaxFileTitle = 260
        .lpstrFile = String$(260, vbNullChar)
        .lpstrFileTitle = .lpstrFile
        If ShowSaveDialog Then
            lngResult = GetSaveFileName(udtOpenFile)
        Else
            lngResult = GetOpenFileName(udtOpenFile)
        End If
        If lngResult Then
            .nMaxFile = InStr(.lpstrFile, vbNullChar)
            If .nMaxFile > 0 Then
                .lpstrFile = Left$(.lpstrFile, .nMaxFile - 1)
                If Len(.lpstrFile) > 0 Then
                    ShowDialogHelper = .lpstrFile
                    Exit Function
                End If
            End If
        End If
        ShowDialogHelper = strDefaultPath
    End With

    On Error GoTo 0

End Function

' function relies on ChooseColor(), GetActiveWindow() api calls and TCHOOSECOLOR structure
Public Function ShowColor(Optional ByVal DefColor As Long) As Long
    ' coded by Lewis Miller

    Dim UdtChooseCol As TCHOOSECOLOR
    Dim CustomColors(15) As Long
    Dim X As Long

    On Error Resume Next
    With UdtChooseCol
        .lStructSize = Len(UdtChooseCol)
        .hwndOwner = GetActiveWindow
        .rgbResult = DefColor
        .flags = 129    ' (Not (CC_ENABLEHOOK Or CC_ENABLETEMPLATE)) And (CC_RGBINIT Or CC_SOLIDCOLOR)
        For X = 0 To 15
            CustomColors(X) = GetSysColor(X)
        Next X
        .lpCustColors = VarPtr(CustomColors(0))
        If ChooseColor(UdtChooseCol) Then
            ShowColor = .rgbResult
        Else
            ShowColor = -1
        End If
    End With
    On Error GoTo 0

End Function

' function relies on ChooseFont(), GetActiveWindow() api calls and TCHOOSEFONT,LOGFONT structures
' FontColor is byref so it gets set on exit if you want the color chosen, set it to -1 at call to see if user chose a color
Public Function ShowFont(Optional ByVal FontName As String = "Tahoma", Optional FontColor As Long = -1, Optional ByVal FontOptions As FontFlags = 323, Optional ByVal FontSize As Long, Optional ByVal FontBold As Boolean, Optional ByVal FontItalic As Boolean, Optional ByVal FontStrikethru As Boolean, Optional ByVal FontUnderline As Boolean) As StdFont
    ' coded by lewis miller
    Dim cf As TCHOOSEFONT
    Dim lg As LOGFONT
    Dim X As Long

    On Error Resume Next
    With lg
        If FontBold Then .lfWeight = 700 Else .lfWeight = 400
        If Len(FontName) = 0 Then FontName = "Tahoma"
        For X = 1 To Len(FontName)
            .lfFaceName(X - 1) = Asc(Mid$(FontName, X, 1))
        Next X
        .lfItalic = FontItalic
        .lfStrikeOut = FontStrikethru
        .lfUnderline = FontUnderline
        If FontSize = 0 Then FontSize = 8
        .lfHeight = -((FontSize * (1440 / Screen.TwipsPerPixelY)) / 72)
    End With

    With cf
        .lStructSize = 92 ' LenB(cf)
        .lpLogFont = VarPtr(lg)
        .hwndOwner = GetActiveWindow
        .hDC = Printer.hDC
        If FontColor <> -1 Then
            .rgbColors = FontColor
        End If
        If FontOptions = 0 Then FontOptions = 323
        .flags = FontOptions
    End With

    If ChooseFont(cf) Then
        Set ShowFont = New StdFont
        With ShowFont
            .Name = StrConv(lg.lfFaceName, vbUnicode)
            .Bold = (lg.lfWeight = 700)
            .Italic = lg.lfItalic
            .Strikethrough = lg.lfStrikeOut
            .Underline = lg.lfUnderline
            .size = Abs(Int((72 * lg.lfHeight) / (1440 / Screen.TwipsPerPixelY)))
            .Weight = lg.lfWeight
        End With

        FontColor = cf.rgbColors
    End If
    On Error GoTo 0

End Function

Public Function ShowBrowse(Optional ByVal DialogTitle As String, Optional ByVal StartDir As String, Optional ByVal BrowseOptions As BROWSE_OPTIONS) As String

    Dim lpIDList As Long
    Dim tBrowseInfo As BrowseInfo

    If Len(StartDir) = 0 Then
        StartDir = CurDir$
    End If
    strCurrentDirectory = StartDir

    With tBrowseInfo
        .hwndOwner = GetActiveWindow
        .lpszTitle = DialogTitle
        If BrowseOptions = BIF_NONE Then
            ' UNTESTED: BIF_NEWDIALOGSTYLE may not work on win95/98 (works on winME) it adds the "new folder" button
            BrowseOptions = BIF_DONTGOBELOWDOMAIN Or BIF_STATUSTEXT Or BIF_NEWDIALOGSTYLE
        End If
        .ulFlags = BrowseOptions
        If Not InIDE Then
            .lpfnCallback = FunctionAddress(AddressOf BrowseCallbackProc)
        End If
        .pszDisplayName = Space$(MAX_PATH)
    End With

    lpIDList = SHBrowseForFolder(tBrowseInfo)

    If (lpIDList) Then
        ShowBrowse = Space$(260)
        If SHGetPathFromIDList(lpIDList, ShowBrowse) Then
            If InStr(ShowBrowse, vbNullChar) > 0 Then
                ShowBrowse = Left$(ShowBrowse, InStr(ShowBrowse, vbNullChar) - 1)
                GoTo Finished
            End If
        End If
        ShowBrowse = ""
Finished:
        Call ILFree(ByVal lpIDList)
    End If

End Function

Private Function BrowseCallbackProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal lp As Long, ByVal pData As Long) As Long

    Dim strBuffer As String

    Select Case uMsg
        Case 1       ' BFFM_INITIALIZED
            Call SendMessageBrowse(hWnd, 1126, 1, ByVal strCurrentDirectory)

        Case 2       ' BFFM_SELCHANGED
            strBuffer = Space$(260)
            If SHGetPathFromIDList(lp, strBuffer) Then
                strBuffer = Left$(strBuffer, InStr(strBuffer, vbNullChar) - 1)
                If strBuffer <> strCurrentDirectory Then
                    Call SendMessageBrowse(hWnd, 1124, 0, ByVal strBuffer)
                End If
            End If

        Case 3       ' BFFM_VALIDATEFAILEDA
        Case 4       ' BFFM_VALIDATEFAILEDW
    End Select

    BrowseCallbackProc = 0

End Function

' Assign a function pointer to a variable.
Private Function FunctionAddress(Address As Long) As Long

    FunctionAddress = Address

End Function

Function InIDE() As Boolean
    On Error Resume Next
    Debug.Print 1 / 0
    InIDE = (Err > 0)
    On Error GoTo 0
End Function
