# MySheets

[![.NET](https://img.shields.io/badge/.NET-9.0-blue.svg)](https://dotnet.microsoft.com/download)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

MySheets is a cross-platform spreadsheet app built with Avalonia UI and .NET 9. It runs on Windows, macOS, and Linux.

## Features

- Edit cells in the formula bar and select references directly on the sheet.
- Calculate expressions such as `=A1+B2` and `=SUM(A1:H7)` with automatic recalculation when inputs change.
- Use `SUM`, `AVERAGE`, `MIN`, `MAX`, and `MEDIAN` with individual values and ranges.
- Format cells, undo and redo edits, and save or load sheets in JSON or Excel (.xlsx) format.

## Build and test

Install the [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0). From the repository root, run these commands to build the solution and run the xUnit tests.

```bash
dotnet build MySheets.sln
dotnet test
```

Launch the desktop app with `dotnet run --project MySheets.UI`.
