*[Türkçe](TR-SSS)*

# FAQ

**Do I need Excel on the machine?**
No. The library writes the file format itself. It runs on servers, Linux, macOS, Docker and Azure Functions.

**Can it read or edit an existing .xlsx file?**
No. Excel.Labs only creates files. To read files, use DocumentFormat.OpenXml, ClosedXML or ExcelDataReader.

**Can it write .xls or .csv?**
No. It writes `.xlsx`, which every Excel since 2007, LibreOffice, Google Sheets and Numbers open. CSV is plain text and needs no library.

**Charts, images, pivot tables?**
Not supported. Conditional formats (data bars, color scales) often do the job of a small chart.

**Why is my number text?**
A text value is a number only in invariant form: `"1500.75"`. `"1,500"` and `"1.500,75"` stay text. Pass a `decimal` or `double` instead. See [Cells and Values](Cells-and-Values).

**Why does my code lose its leading zeros?**
`new Cellx(row, "007")` detects a number. Use `new Cellx(row, (object)"007")`, a string property with `AddTable`, or `ExcelStreamWriter`: they keep text as text.

**Dates show as `####`.**
The column is too narrow. Set `AutoFitColumns = true` or `SetColumnWidth`.

**A formula shows `#NAME?`.**
Write English function names and commas: `ROUND(A1,2)`, not `YUVARLA(A1;2)`. See [Formulas and Links](Formulas-and-Links).

**Is it thread-safe?**
Build one `ExcelWorkbook`, cell list or `ExcelStreamWriter` per thread. Separate instances can run in parallel. `CellStyle` objects can be shared once you stop changing them.

**How big can a file be?**
1,048,576 rows and 16,384 columns per sheet, as in Excel. Use [`ExcelStreamWriter`](Large-Files) above a few hundred thousand cells.

**Which .NET versions?**
.NET Framework 4.6.2+, .NET Core 2.0+, .NET 5 to .NET 10, Mono, Xamarin and Unity. Excel.Labs keeps supporting versions after Microsoft ends their support. See the [platform chart](https://github.com/doxa-labs/ExcelLabs#platform-support).

**Where do I report a bug or a security problem?**
Bugs: [issues](https://github.com/doxa-labs/ExcelLabs/issues). Security problems: privately, see [SECURITY.md](https://github.com/doxa-labs/ExcelLabs/blob/master/SECURITY.md).
