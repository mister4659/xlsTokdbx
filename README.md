# xlsToKdbx

A minimal KeePass 2.x plugin that imports entries from Excel (`.xlsx` / `.xlsm`) files into the currently open database.

## Features

- Adds **Tools → Import from Excel...** to KeePass.
- Pick any sheet from the workbook.
- Toggle "first row is header".
- Tick which rows to import.
- Map each column to a KeePass field (Title, UserName, Password, URL, Notes) or ignore it. Common header names are auto-mapped.
- Imported rows become new entries in the database root group, respecting the database's memory-protection settings.

No third-party dependencies — `.xlsx` parsing is done with `System.IO.Packaging` + `System.Xml.Linq`, both built into .NET Framework.

## Requirements

- KeePass 2.+ (any 2.x with the `PluginMenuType` API should work)
- .NET Framework 4.8 (matches KeePass 2.x runtime)

## Build

The project references `KeePass.exe` via a relative path (`..\KeePass.exe`). Place a copy of `KeePass.exe` one directory above the project, or edit the `<HintPath>` in [xlsToKdbx.csproj](xlsToKdbx.csproj).

```sh
dotnet build -c Release
```

Output: `bin\Release\net48\xlsToKdbx.dll`

## Install

Copy `xlsToKdbx.dll` into KeePass's `Plugins\` folder, then restart KeePass. Verify it appears in **Tools → Plugins**.

## Usage

1. Open a KeePass database.
2. **Tools → Import from Excel...**
3. Select an `.xlsx` or `.xlsm` file.
4. Pick a sheet, choose whether row 1 is a header, tick the rows to import, and map each column to a KeePass field.
5. Click **Import**.

## Limitations

- Only `.xlsx` / `.xlsm` are supported. `.xls` (BIFF8) and `.xlsb` (BIFF12) are not — they need different parsers.
- Cell values are read as their stored string form. Dates and numbers come through as their raw underlying value (e.g. Excel serial date `45000`), not their formatted display.
- New entries are added to the root group only.

## License

Public domain / do whatever you want.
