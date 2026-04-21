# Excel Custom XML Reader

A .NET 9 WinForms application that lets you inspect the **customXml** parts
embedded inside Excel workbooks (`.xlsx`, `.xlsm`, `.xlsb`, `.xltx`, `.xltm`).

---

## Features

- Browse for any Excel file with the standard Windows file picker
- Pass a filename as a **command-line argument** to open it directly at startup
- Lists all `customXml/` parts found in the workbook's ZIP container
- **Formatted XML** tab — pretty-printed with syntax highlighting (dark theme)
- **Raw / Compact** tab — the original byte-for-byte content
- Copy selected part to clipboard or save it as an `.xml` file
- Keyboard shortcut `Ctrl+O` to open a file

---

## Requirements

| | |
|---|---|
| **OS** | Windows 10 / 11 |
| **.NET** | .NET 9 SDK (`net9.0-windows`) |

---

## Build & Run

```powershell
# Clone / copy the project folder, then:
cd ExcelXmlReader
dotnet build -c Release
dotnet run -- "C:\path\to\workbook.xlsx"   # optional: open file at startup
```

Or publish a self-contained single-file EXE:

```powershell
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o publish\
```

The resulting `ExcelXmlReader.exe` in `publish\` runs on any Windows x64 machine
without needing .NET installed separately.

---

## Command-line Usage

```
ExcelXmlReader.exe [path-to-excel-file]
```

If the path argument is supplied and the file exists, it is loaded immediately
without showing the file-open dialog.

---

## How It Works

Excel's Open XML format is a ZIP archive. Custom XML data is stored under
`customXml/item1.xml`, `customXml/item2.xml`, etc. This app opens the ZIP,
iterates those entries, parses and pretty-prints each one.

No external dependencies beyond the .NET 9 runtime are required — `System.IO.Compression`
(used for ZIP reading) ships in the BCL.
