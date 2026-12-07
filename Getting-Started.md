*[Türkçe](TR-Baslarken)*

# Getting Started

Excel.Labs writes `.xlsx` files from C#. It needs no other package and no Excel installation, so it runs on Windows, Linux, macOS, in Docker and in the cloud.

## 1. Install

```
dotnet add package Excel.Labs
```

The package targets .NET Standard 2.0: it works on .NET Framework 4.6.2+, .NET Core 2.0+ and .NET 5 to .NET 10.

## 2. Write your first file

Every public type lives in one namespace:

```csharp
using Doxa.Labs.Excel.Models;
```

A cell is a `Cellx`: a row number, a value and, if you want, a column letter.

```csharp
string path = AppContext.BaseDirectory;

var cells = new List<Cellx>
{
    new Cellx(1, "Product"),  new Cellx(1, "Price"),
    new Cellx(2, "Keyboard"), new Cellx(2, 1499.90m),
    new Cellx(3, "Mouse"),    new Cellx(3, 349m),
};

ExcelLabs.SaveFile("first", path, "Products", cells);   // writes path/first.xlsx
```

- Rows start at **1**.
- A cell without a column name goes to the next free column of its row: `A`, then `B`, and so on.
- `1499.90m` is a `decimal`, so Excel gets a real number.

## 3. Save somewhere else

| You need | Call |
| :-- | :-- |
| A file on disk | `ExcelLabs.SaveFile(title, folder, sheetName, cells)` |
| A byte array (web API, e-mail, database) | `byte[] bytes = ExcelLabs.ToBytes(sheetName, cells);` |
| Any stream (HTTP response, cloud storage) | `ExcelLabs.SaveToStream(stream, sheetName, cells);` |

```csharp
byte[] bytes = ExcelLabs.ToBytes("Products", cells);

using (var stream = File.Create(Path.Combine(path, "first-stream.xlsx")))
{
    ExcelLabs.SaveToStream(stream, "Products", cells);
}
```

`title` is a file name without `.xlsx`. It cannot contain `/`, `\` or `..`: the library refuses paths that would leave the folder.

## Next

- [Cells and Values](Cells-and-Values): how numbers, dates and text are written
- [Styling and Layout](Styling-and-Layout): make the sheet look like a report
- [Tables and Workbooks](Tables-and-Workbooks): a whole `List<T>` in one line
