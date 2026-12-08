# VB6 Common Dialogs

Unicode-aware Win32 API wrappers for the Windows common dialogs in Visual Basic 6, with zero OCX dependencies (`COMDLG32.DLL` and `SHELL32.DLL` only).

## What Is Included

| Function | Dialog | Returns |
| --- | --- | --- |
| `ShowOpen` | Open file (`GetOpenFileNameW`) | Selected path, or `strDefaultPath` on cancel |
| `ShowSave` | Save file (`GetSaveFileNameW`) | Selected path, or `strDefaultPath` on cancel |
| `ShowColor` | Choose color (`ChooseColorW`) | RGB `Long` value, or `-1` on cancel |
| `ShowFont` | Choose font (`ChooseFontW`) | `StdFont` object; optional color via `ByRef` |
| `ShowBrowse` | Browse for folder (`SHBrowseForFolderW`) | Selected folder path, or empty on cancel |
| `ShowBrowseFolder` | Browse for folder (`SHBrowseForFolderW` + `SHParseDisplayName`) | Selected folder path, or empty on cancel |

All optional arguments have sensible defaults.

## Usage

```vb
' Open a text file
Dim sFile As String
sFile = ShowOpen("Text Files (*.txt)|*.txt|All Files (*.*)|*.*", "", "Open a file", "txt")
If Len(sFile) > 0 Then LoadFile sFile

' Save a file with a pre-filled filename
Dim sOut As String
sOut = ShowSave("Markdown (*.md)|*.md", "", "Save File", "md", , "notes.md")

' Pick a color
Dim c As Long
c = ShowColor(vbRed)
If c <> -1 Then Me.BackColor = c

' Pick a font and color
Dim f As StdFont, col As Long
col = -1
Set f = ShowFont("Tahoma", col, FontBoth Or FontEffects)
If Not f Is Nothing Then
    Me.Font = f
    If col <> -1 Then Me.ForeColor = col
End If

' Browse for a folder (defaults to Desktop / all drives, pre-selecting current path)
Dim sDir As String
sDir = ShowBrowseFolder(Me.hWnd, "Select a folder", CurDir$)

' Optionally restrict the browse root to a specific folder
sDir = ShowBrowseFolder(Me.hWnd, "Select subfolder", "C:\Projects\App", , "C:\Projects")
```

## Notes

- **Zero OCX dependency:** Uses `GetOpenFileNameW`, `GetSaveFileNameW`, `ChooseColorW`, `ChooseFontW`, and `SHBrowseForFolderW` directly.
- **Full Unicode path support:** Uses `StrPtr` and wide-character structs (`OPENFILENAMEW`, `TCHOOSEFONTW`, `BROWSEINFOW`) with `MAX_PATH_BUF = 4096` and `CoTaskMemFree`.
- **`ShowBrowseFolder` root vs selection:** `sSelectedDir` (3rd parameter) expands and selects the initial folder via `BFFM_SETSELECTIONW`, while the optional 5th parameter `sStartDir` sets `pIDLRoot` (defaulting to Desktop / all drives when omitted).

## Requirements

- Visual Basic 6.0
- Windows 2000 or later

## License

Licensed under the [MIT License](LICENSE).