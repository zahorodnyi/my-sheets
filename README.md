# MySheets

A small desktop spreadsheet for Windows, macOS and Linux. It's a pet project I build to learn how spreadsheets work inside: parsing formulas, tracking dependencies between cells, and recalculating only what changed.

![A monthly budget in MySheets](docs/screenshot.png)

## What it can do

- **Formulas** with 18 functions, from `SUM` and `IF` to `COUNTIF` and `ROUND`. Results update as you edit, and circular references are caught instead of hanging the app.
- **Several sheets** in one file, with references between them, like `=Rates!B1 * 2`. Renaming a sheet updates the formulas that use it.
- **Familiar editing**: click cells to insert references, drag the corner handle to fill a series, copy and paste with shifted references, undo and redo.
- **Formatting**: fonts, colors, borders, alignment, and number, currency, percent and date formats.
- **Files**: opens and saves Excel (`.xlsx`) and its own JSON format.

## Run it

You need the [.NET 9 SDK](https://dotnet.microsoft.com/download/dotnet/9.0).

```bash
dotnet run --project MySheets.UI
```

Run the tests with `dotnet test`.

## How it's organized

- `MySheets.Core` holds the formula engine, the workbook model and file handling. It knows nothing about the UI.
- `MySheets.UI` is the desktop app, built with [Avalonia](https://avaloniaui.net).
- `MySheets.Tests` covers both, including UI tests that run without a screen.

## License

[MIT](LICENSE)
