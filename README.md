# VB6 Common Dialogs

Win32 API wrappers for the common dialogs, so you can skip the MSComDlg OCX entirely.

## What's included

| Function | Dialog | Returns |
|---|---|---|
| `ShowOpen` | Open file | Selected path, or the default path on cancel |
| `ShowSave` | Save file | Selected path, or the default path on cancel |
| `ShowColor` | Choose color | RGB value, or `-1` on cancel |
| `ShowFont` | Choose font | A `StdFont` object; optional color via ByRef |
| `ShowBrowse` | Browse for folder | Selected folder path, or empty on cancel |

All arguments are optional with sensible defaults.

## Usage

```vb
' Open a text file
Dim sFile As String
sFile = ShowOpen("Text Files (*.txt)|*.txt", "", "Open a file")
If Len(sFile) Then LoadFile sFile

' Pick a color
Dim c As Long
c = ShowColor(vbRed)
If c <> -1 Then Me.BackColor = c

' Pick a font, and grab the color too
Dim f As StdFont, col As Long
col = -1
Set f = ShowFont("Tahoma", col, FontBoth Or FontEffects)
If Not f Is Nothing Then
    Me.Font = f
    If col <> -1 Then Me.ForeColor = col
End If

' Browse for a folder
Dim sDir As String
sDir = ShowBrowse("Select a folder", CurDir$)
```

## Notes

- **No OCX dependency.** Everything goes through `COMDLG32.DLL` and `SHELL32.DLL`.
- **`OPENFILENAME` is the 88-byte layout** (Windows 2000 and later). `lStructSize` is hard-coded to 88 rather than `Len()`, because VB6's `Len` counts characters, not bytes, once a struct contains strings.
- **`ShowFont` returns a `StdFont`**, the native VB6 font object, so you can assign it straight to a control's `Font` property. Pass `FontColor = -1` as the sentinel; on success the ByRef parameter is filled with the chosen RGB.
- **`ShowBrowse` uses `ILFree`** for the pidl. The shell docs say `CoTaskMemFree`, but `ILFree` has been rock-solid here for years — keep an eye on it if you ever see heap trouble.
- **`InIDE()`** detects whether code is running inside the IDE (via a deliberate divide-by-zero). It's included so the module is self-contained; if your project already has one, delete this copy to avoid a duplicate declaration.
- **Print dialog is not included.** It needs a `DEVMODE` struct, printer DC handling, and a properties-sheet callback — a separate module's worth of code. Coming later if there's demand.

## Requirements

- Visual Basic 6.0
- Windows 2000 or later (the 88-byte `OPENFILENAME` layout)

## License

Do whatever you want with it. No warranty, no attribution required.
