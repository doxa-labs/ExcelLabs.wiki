*[Türkçe](TR-Nasil-Yapilir)*

# How-To Recipes

## Return an Excel file from ASP.NET Core

```csharp
const string XlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// Minimal API
app.MapGet("/orders.xlsx", (OrderService orders) =>
{
    byte[] bytes = ExcelLabs.ListToBytes("Orders", orders.All());
    return Results.File(bytes, XlsxType, "orders.xlsx");
});

// MVC controller
public IActionResult Export()
{
    byte[] bytes = ExcelLabs.ListToBytes("Orders", _orders.All());
    return File(bytes, XlsxType, "orders.xlsx");
}
```

> **Do not write straight into `Response.Body`.** Excel.Labs writes synchronously, and ASP.NET Core blocks synchronous writes to the response by default. Use `ToBytes`, or for very large exports the temp-file recipe below.

### Very large exports from ASP.NET Core

```csharp
public IActionResult ExportAll()
{
    string temp = Path.GetTempPath();
    string title = "orders-" + Guid.NewGuid().ToString("N");

    using (var writer = ExcelStreamWriter.CreateFile(title, temp, "Orders"))
    {
        writer.WriteHeader("Id", "Customer", "Amount");
        foreach (var o in _orders.Stream())
            writer.WriteRow(o.Id, o.Customer, o.Amount);
    }

    var file = new FileStream(Path.Combine(temp, title + ".xlsx"), FileMode.Open, FileAccess.Read,
                              FileShare.None, 4096, FileOptions.DeleteOnClose);
    return File(file, XlsxType, "orders.xlsx");     // the temp file is deleted when the response ends
}
```

## ASP.NET MVC on .NET Framework

```csharp
public ActionResult Export()
{
    byte[] bytes = ExcelLabs.ListToBytes("Orders", _orders.All());
    return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "orders.xlsx");
}
```

## Send it as an e-mail attachment

```csharp
byte[] bytes = workbook.ToBytes();
var attachment = new System.Net.Mail.Attachment(new MemoryStream(bytes), "report.xlsx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
message.Attachments.Add(attachment);
```

## One sheet per group, with a totals row

```csharp
var workbook = new ExcelWorkbook();
foreach (var group in products.GroupBy(p => p.InStock ? "In stock" : "Sold out"))
{
    ExcelSheet sheet = workbook.AddSheet(group.Key);
    sheet.Options.FreezeRows = 1;
    sheet.Options.AutoFitColumns = true;
    sheet.AddTable(group.ToList(), "A1", new TableOptions { AsExcelTable = false });

    int last = group.Count() + 1;   // header + rows
    sheet.Add(new Cellx(last + 1, "Total", "B") { Style = new CellStyle { Bold = true } });
    sheet.Add(new Cellx(last + 1, new ExcelFormula($"SUM(C2:C{last})"), "C")
    {
        Style = new CellStyle { Bold = true, NumberFormat = "#,##0.00" },
    });
}
byte[] bytes = workbook.ToBytes();
```

## Percentages, Turkish dates and currency

```csharp
var cells = new List<Cellx>
{
    new Cellx(1, 0.183) { Style = new CellStyle { NumberFormat = "0.0%" } },                       // 18.3%
    new Cellx(1, new DateTime(2026, 12, 7)) { Style = new CellStyle { NumberFormat = "dd.mm.yyyy" } }, // 07.12.2026
    new Cellx(1, 1234567.891) { Style = new CellStyle { NumberFormat = "#,##0.00 \"₺\"" } },          // 1,234,567.89 ₺
};
ExcelLabs.SaveFile("formats", path, "Formats", cells, new SheetOptions { AutoFitColumns = true });
```

The thousands and decimal separators follow the reader's Excel settings: the same file shows `1.234.567,89 ₺` on a Turkish Excel.

## Export a database query

```csharp
var table = new DataTable();
using (var reader = command.ExecuteReader())
{
    table.Load(reader);
}

var workbook = new ExcelWorkbook();
workbook.AddSheet("Data").AddTable(table);
workbook.SaveFile("export", path);
```

For millions of rows, read with the data reader and call `ExcelStreamWriter.WriteRow` per row instead. See [Large Files](Large-Files).

## Check a file in a unit test

Excel.Labs writes files; it does not read them. To check the output in a test, open it with DocumentFormat.OpenXml or ClosedXML in the test project only. The library's own tests validate every file with `OpenXmlValidator`.
