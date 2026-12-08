Attribute VB_Name = "CommDlg"
Option Explicit

' All Code Written (Or *Heavily* Modified) by Lewis Miller

Public Const MAX_PATH As Long = 260
Private Const MAX_PATH_BUF As Long = 4096
Private Const LF_FACESIZE As Long = 32

' Open/Save File Dialog flags
Private Const OFN_OVERWRITEPROMPT As Long = &H2&
Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_NOCHANGEDIR As Long = &H8&
Private Const OFN_PATHMUSTEXIST As Long = &H800&
Private Const OFN_FILEMUSTEXIST As Long = &H1000&
Private Const OFN_EXPLORER As Long = &H80000

' ChooseColor flags
Private Const CC_RGBINIT As Long = &H1&
Private Const CC_SOLIDCOLOR As Long = &H80&

' SHBrowseForFolder callback messages (Unicode)
Private Const BFFM_INITIALIZED As Long = 1
Private Const BFFM_SELCHANGED As Long = 2
Private Const BFFM_SETSELECTIONW As Long = &H467&
Private Const BFFM_SETSTATUSTEXTW As Long = &H468&

Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long
Private Declare Function GetSaveFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long
Private Declare Function ChooseColorW Lib "comdlg32.dll" (ByRef ptcc As TCHOOSECOLOR) As Long
Private Declare Function ChooseFontW Lib "comdlg32.dll" (ByRef ptcf As TCHOOSEFONTW) As Long
Private Declare Function SHBrowseForFolderW Lib "shell32.dll" (ByRef lpbi As BROWSEINFOW) As Long
Private Declare Function SHGetPathFromIDListW Lib "shell32.dll" (ByVal pidList As Long, ByVal lpBuffer As Long) As Long
Private Declare Function SHParseDisplayName Lib "shell32.dll" (ByVal pszName As Long, ByVal pbc As Long, ByRef ppidl As Long, ByVal sfgaoIn As Long, ByRef psfgaoOut As Long) As Long
Private Declare Function SendMessageW Lib "user32.dll" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetSysColor Lib "user32.dll" (ByVal nIndex As Long) As Long
Private Declare Function GetActiveWindow Lib "user32.dll" () As Long
Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal pv As Long)

Private Type BROWSEINFOW
    hWndOwner      As Long
    pIDLRoot       As Long
    pszDisplayName As Long
    lpszTitle      As Long
    ulFlags        As BROWSE_OPTIONS
    lpfnCallback   As Long
    lParam         As Long
    iImage         As Long
End Type

Public Enum BROWSE_OPTIONS
    BIF_NONE = &H0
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

Private Type LOGFONTW
    lfHeight         As Long
    lfWidth          As Long
    lfEscapement     As Long
    lfOrientation    As Long
    lfWeight         As Long
    lfItalic         As Byte
    lfUnderline      As Byte
    lfStrikeOut      As Byte
    lfCharSet        As Byte
    lfOutPrecision   As Byte
    lfClipPrecision  As Byte
    lfQuality        As Byte
    lfPitchAndFamily As Byte
    lfFaceName(0 To LF_FACESIZE - 1) As Integer
End Type

Private Type TCHOOSEFONTW
    lStructSize       As Long
    hWndOwner         As Long
    hDC               As Long
    lpLogFont         As Long
    iPointSize        As Long
    Flags             As FontFlags
    rgbColors         As Long
    lCustData         As Long
    lpfnHook          As Long
    lpTemplateName    As Long
    hInstance         As Long
    lpszStyle         As Long
    nFontType         As Integer
    MISSING_ALIGNMENT As Integer
    nSizeMin          As Long
    nSizeMax          As Long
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
    FontNoOEMFonts = FontNoVectorFonts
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
    lStructSize    As Long
    hWndOwner      As Long
    hInstance      As Long
    rgbResult      As Long
    lpCustColors   As Long
    Flags          As Long
    lCustData      As Long
    lpfnHook       As Long
    lpTemplateName As Long
End Type

Private Type OPENFILENAMEW
    lStructSize       As Long
    hWndOwner         As Long
    hInstance         As Long
    lpstrFilter       As Long
    lpstrCustomFilter As Long
    nMaxCustFilter    As Long
    nFilterIndex      As Long
    lpstrFile         As Long
    nMaxFile          As Long
    lpstrFileTitle    As Long
    nMaxFileTitle     As Long
    lpstrInitialDir   As Long
    lpstrTitle        As Long
    Flags             As Long
    nFileOffset       As Integer
    nFileExtension    As Integer
    lpstrDefExt       As Long
    lCustData         As Long
    lpfnHook          As Long
    lpTemplateName    As Long
    pvReserved        As Long
    dwReserved        As Long
    FlagsEx           As Long
End Type

Private strCurrentDirectory As String

' Shows the standard Windows Open File dialog (Unicode-aware).
Public Function ShowOpen( _
    Optional ByVal strFilter As String = "All Files (*.*)|*.*", _
    Optional ByVal strDefaultPath As String = vbNullString, _
    Optional ByVal strTitle As String = "Select File...", _
    Optional ByVal strDefaultExt As String = vbNullString, _
    Optional ByVal strInitDir As String = vbNullString, _
    Optional ByVal strDefFileName As String = vbNullString) As String

    ShowOpen = ShowDialogHelper(False, strFilter, strDefaultPath, strTitle, strDefaultExt, strInitDir, strDefFileName)
End Function

' Shows the standard Windows Save File dialog (Unicode-aware).
Public Function ShowSave( _
    Optional ByVal strFilter As String = "All Files (*.*)|*.*", _
    Optional ByVal strDefaultPath As String = vbNullString, _
    Optional ByVal strTitle As String = "Save File...", _
    Optional ByVal strDefaultExt As String = vbNullString, _
    Optional ByVal strInitDir As String = vbNullString, _
    Optional ByVal strDefFileName As String = vbNullString) As String

    ShowSave = ShowDialogHelper(True, strFilter, strDefaultPath, strTitle, strDefaultExt, strInitDir, strDefFileName)
End Function

Private Function ShowDialogHelper( _
    ByVal ShowSaveDialog As Boolean, _
    Optional ByVal strFilter As String = "All Files (*.*)|*.*", _
    Optional ByVal strDefaultPath As String = vbNullString, _
    Optional ByVal strTitle As String = vbNullString, _
    Optional ByVal strDefaultExt As String = vbNullString, _
    Optional ByVal strInitDir As String = vbNullString, _
    Optional ByVal strDefFileName As String = vbNullString) As String

    Dim udtOpenFile As OPENFILENAMEW
    Dim strFilterBuf As String
    Dim strFile As String
    Dim strFileTitle As String
    Dim lngResult As Long
    Dim nullPos As Long

    If Len(strInitDir) = 0 Then strInitDir = CurDir$
    If Len(strTitle) = 0 Then
        If ShowSaveDialog Then
            strTitle = "Save File..."
        Else
            strTitle = "Select File..."
        End If
    End If
    If Len(strFilter) = 0 Then strFilter = "All Files (*.*)|*.*"

    strFilterBuf = Replace$(strFilter, "|", vbNullChar) & vbNullChar & vbNullChar
    strFile = String$(MAX_PATH_BUF, vbNullChar)
    If Len(strDefFileName) > 0 And Len(strDefFileName) < MAX_PATH_BUF Then
        Mid$(strFile, 1, Len(strDefFileName)) = strDefFileName
    End If
    strFileTitle = String$(512, vbNullChar)

    With udtOpenFile
        .lStructSize = LenB(udtOpenFile)
        .hWndOwner = GetActiveWindow()
        .lpstrFilter = StrPtr(strFilterBuf)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(strFile)
        .nMaxFile = Len(strFile)
        .lpstrFileTitle = StrPtr(strFileTitle)
        .nMaxFileTitle = Len(strFileTitle)
        If Len(strInitDir) > 0 Then .lpstrInitialDir = StrPtr(strInitDir)
        .lpstrTitle = StrPtr(strTitle)
        If Len(strDefaultExt) > 0 Then .lpstrDefExt = StrPtr(strDefaultExt)
        If ShowSaveDialog Then
            .Flags = OFN_EXPLORER Or OFN_OVERWRITEPROMPT Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR
        Else
            .Flags = OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR
        End If
    End With

    If ShowSaveDialog Then
        lngResult = GetSaveFileNameW(udtOpenFile)
    Else
        lngResult = GetOpenFileNameW(udtOpenFile)
    End If

    If lngResult <> 0 Then
        nullPos = InStr(strFile, vbNullChar)
        If nullPos > 1 Then
            ShowDialogHelper = Left$(strFile, nullPos - 1)
            Exit Function
        End If
    End If

    ShowDialogHelper = strDefaultPath
End Function

' Shows the Windows Color Picker dialog. Returns -1 if cancelled.
Public Function ShowColor(Optional ByVal DefColor As Long = 0) As Long
    Dim udtChooseCol As TCHOOSECOLOR
    Dim CustomColors(0 To 15) As Long
    Dim X As Long

    For X = 0 To 15
        CustomColors(X) = GetSysColor(X)
    Next X

    With udtChooseCol
        .lStructSize = LenB(udtChooseCol)
        .hWndOwner = GetActiveWindow()
        .rgbResult = DefColor
        .Flags = CC_RGBINIT Or CC_SOLIDCOLOR
        .lpCustColors = VarPtr(CustomColors(0))
    End With

    If ChooseColorW(udtChooseCol) <> 0 Then
        ShowColor = udtChooseCol.rgbResult
    Else
        ShowColor = -1
    End If
End Function

' Shows the Windows Font Picker dialog (Unicode-aware). Returns Nothing if cancelled.
Public Function ShowFont( _
    Optional ByVal FontName As String = "Segoe UI", _
    Optional ByRef FontColor As Long = 0, _
    Optional ByVal FontOptions As FontFlags = 321, _
    Optional ByVal FontSize As Long = 9, _
    Optional ByVal FontBold As Boolean = False, _
    Optional ByVal FontItalic As Boolean = False, _
    Optional ByVal FontStrikeThru As Boolean = False, _
    Optional ByVal FontUnderline As Boolean = False) As StdFont

    Dim cf As TCHOOSEFONTW
    Dim lg As LOGFONTW
    Dim X As Long
    Dim maxChars As Long
    Dim printerDC As Long
    Dim faceOut As String
    Dim chCode As Integer

    If Len(FontName) = 0 Then FontName = "Segoe UI"
    If FontSize <= 0 Then FontSize = 9
    If FontOptions = 0 Then FontOptions = FontScreenFonts Or FontInitToLogFont Or FontEffects

    With lg
        If FontBold Then .lfWeight = 700 Else .lfWeight = 400
        maxChars = Len(FontName)
        If maxChars > LF_FACESIZE - 1 Then maxChars = LF_FACESIZE - 1
        For X = 1 To maxChars
            .lfFaceName(X - 1) = AscW(Mid$(FontName, X, 1))
        Next X
        .lfFaceName(maxChars) = 0
        If FontItalic Then .lfItalic = 1
        If FontStrikeThru Then .lfStrikeOut = 1
        If FontUnderline Then .lfUnderline = 1
        .lfHeight = -CLng((FontSize * (1440# / Screen.TwipsPerPixelY)) / 72#)
    End With

    If (FontOptions And FontPrinterFonts) <> 0 Then
        printerDC = GetSafePrinterDC()
        If printerDC = 0 Then
            FontOptions = (FontOptions And (Not FontPrinterFonts)) Or FontScreenFonts
        End If
    End If

    With cf
        .lStructSize = LenB(cf)
        .lpLogFont = VarPtr(lg)
        .hWndOwner = GetActiveWindow()
        .hDC = printerDC
        If FontColor <> -1 Then .rgbColors = FontColor
        .Flags = FontOptions
    End With

    If ChooseFontW(cf) <> 0 Then
        Set ShowFont = New StdFont
        For X = 0 To LF_FACESIZE - 1
            chCode = lg.lfFaceName(X)
            If chCode = 0 Then Exit For
            faceOut = faceOut & ChrW$(chCode)
        Next X

        With ShowFont
            .Name = faceOut
            .Bold = (lg.lfWeight >= 700)
            .Italic = (lg.lfItalic <> 0)
            .Strikethrough = (lg.lfStrikeOut <> 0)
            .Underline = (lg.lfUnderline <> 0)
            If cf.iPointSize > 0 Then
                .Size = cf.iPointSize / 10!
            Else
                .Size = Abs(CLng((72# * lg.lfHeight) / (1440# / Screen.TwipsPerPixelY)))
            End If
            .Weight = lg.lfWeight
        End With
        FontColor = cf.rgbColors
    End If
End Function

' Shows the Windows Folder Browser dialog (Unicode-aware).
Public Function ShowBrowse( _
    Optional ByVal DialogTitle As String = vbNullString, _
    Optional ByVal StartDir As String = vbNullString, _
    Optional ByVal BrowseOptions As BROWSE_OPTIONS = BIF_NONE) As String

    Dim lpIDList As Long
    Dim tBrowseInfo As BROWSEINFOW
    Dim strDisplay As String
    Dim strPath As String
    Dim nullPos As Long

    If Len(StartDir) = 0 Then StartDir = CurDir$
    strCurrentDirectory = StartDir
    strDisplay = String$(MAX_PATH_BUF, vbNullChar)

    If BrowseOptions = BIF_NONE Then
        BrowseOptions = BIF_RETURNONLYFSDIRS Or BIF_DONTGOBELOWDOMAIN Or BIF_NEWDIALOGSTYLE
    End If

    With tBrowseInfo
        .hWndOwner = GetActiveWindow()
        If Len(DialogTitle) > 0 Then .lpszTitle = StrPtr(DialogTitle)
        .ulFlags = BrowseOptions
        If Not IsIdeSafeGuard() Then
            .lpfnCallback = FunctionAddress(AddressOf BrowseCallbackProc)
        End If
        .pszDisplayName = StrPtr(strDisplay)
    End With

    lpIDList = SHBrowseForFolderW(tBrowseInfo)
    If lpIDList <> 0 Then
        strPath = String$(MAX_PATH_BUF, vbNullChar)
        If SHGetPathFromIDListW(lpIDList, StrPtr(strPath)) <> 0 Then
            nullPos = InStr(strPath, vbNullChar)
            If nullPos > 1 Then
                ShowBrowse = Left$(strPath, nullPos - 1)
            End If
        End If
        CoTaskMemFree lpIDList
    End If
End Function

Private Function BrowseCallbackProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal lp As Long, ByVal pData As Long) As Long
    Dim strBuffer As String
    Dim nullPos As Long

    Select Case uMsg
        Case BFFM_INITIALIZED
            If Len(strCurrentDirectory) > 0 Then
                SendMessageW hWnd, BFFM_SETSELECTIONW, 1, StrPtr(strCurrentDirectory)
            End If

        Case BFFM_SELCHANGED
            strBuffer = String$(MAX_PATH_BUF, vbNullChar)
            If SHGetPathFromIDListW(lp, StrPtr(strBuffer)) <> 0 Then
                nullPos = InStr(strBuffer, vbNullChar)
                If nullPos > 1 Then
                    strBuffer = Left$(strBuffer, nullPos - 1)
                    If StrComp(strBuffer, strCurrentDirectory, vbTextCompare) <> 0 Then
                        SendMessageW hWnd, BFFM_SETSTATUSTEXTW, 0, StrPtr(strBuffer)
                    End If
                End If
            End If
    End Select

    BrowseCallbackProc = 0
End Function

Private Function FunctionAddress(ByVal Address As Long) As Long
    FunctionAddress = Address
End Function

Private Function GetSafePrinterDC() As Long
    On Error Resume Next
    GetSafePrinterDC = Printer.hDC
    On Error GoTo 0
End Function

Private Function MakeTrue(ByRef bFlag As Boolean) As Boolean
    bFlag = True
    MakeTrue = True
End Function

Private Function IsRunningInIde() As Boolean
    Debug.Assert MakeTrue(IsRunningInIde)
End Function
Private Function IsIdeSafeGuard() As Boolean
    IsIdeSafeGuard = IsRunningInIde()
End Function

' Folder browse dialog (Unicode-aware):
' - sSelectedDir: initial folder selected in the tree (existing 3rd param for compatibility)
' - sStartDir: optional top-level root folder; when omitted, defaults to Desktop/This PC (all drives)
Public Function ShowBrowseFolder( _
    ByVal hWndOwner As Long, _
    ByVal sPrompt As String, _
    Optional ByVal sSelectedDir As String = vbNullString, _
    Optional ByVal BrowseOptions As BROWSE_OPTIONS = BIF_NEWDIALOGSTYLE Or BIF_RETURNONLYFSDIRS, _
    Optional ByVal sStartDir As String = vbNullString) As String

    Dim lpIDList As Long
    Dim pIDLRoot As Long
    Dim tBrowseInfo As BROWSEINFOW
    Dim strDisplay As String
    Dim strPath As String
    Dim nullPos As Long

    sSelectedDir = Trim$(sSelectedDir)
    Do While Len(sSelectedDir) > 3 And Right$(sSelectedDir, 1) = "\"
        sSelectedDir = Left$(sSelectedDir, Len(sSelectedDir) - 1)
    Loop

    sStartDir = Trim$(sStartDir)
    If Len(sStartDir) = 2 And Right$(sStartDir, 1) = ":" Then
        sStartDir = sStartDir & "\"
    End If

    If Len(sStartDir) > 0 Then
        SHParseDisplayName StrPtr(sStartDir), 0&, pIDLRoot, 0&, 0&
    End If

    strCurrentDirectory = sSelectedDir
    strDisplay = String$(MAX_PATH_BUF, vbNullChar)

    If BrowseOptions = BIF_NONE Then
        BrowseOptions = BIF_NEWDIALOGSTYLE Or BIF_RETURNONLYFSDIRS
    End If

    With tBrowseInfo
        If hWndOwner <> 0 Then
            .hWndOwner = hWndOwner
        Else
            .hWndOwner = GetActiveWindow()
        End If
        .pIDLRoot = pIDLRoot
        If Len(sPrompt) > 0 Then .lpszTitle = StrPtr(sPrompt)
        .ulFlags = BrowseOptions
        If Len(sSelectedDir) > 0 Then
            .lpfnCallback = FunctionAddress(AddressOf BrowseCallbackProc)
        End If
        .pszDisplayName = StrPtr(strDisplay)
    End With

    lpIDList = SHBrowseForFolderW(tBrowseInfo)
    If pIDLRoot <> 0 Then
        CoTaskMemFree pIDLRoot
    End If

    If lpIDList <> 0 Then
        strPath = String$(MAX_PATH_BUF, vbNullChar)
        If SHGetPathFromIDListW(lpIDList, StrPtr(strPath)) <> 0 Then
            nullPos = InStr(strPath, vbNullChar)
            If nullPos > 1 Then
                ShowBrowseFolder = Left$(strPath, nullPos - 1)
            End If
        End If
        CoTaskMemFree lpIDList
    End If
End Function
