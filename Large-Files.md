*[Türkçe](TR-Buyuk-Dosyalar)*

# Large Files

`SaveFile`, `ToBytes` and `ExcelWorkbook` keep all cells in memory until they write the file. That is fine for tens of thousands of rows. For more, use `ExcelStreamWriter`: it writes each row straight into the file, so memory stays flat. 100,000 rows take about half a second.

```csharp
using (var writer = ExcelStreamWriter.CreateFile("orders", path, "Orders"))
{
    // before the first row: written at the top of the sheet
    writer.Options.FreezeRows = 1;
    writer.Options.SetColumnWidth("B", 18).SetColumnWidth("D", 18);
    writer.Properties.Title = "Orders";

    writer.WriteHeader("Id", "Customer", "Amount", "Date");     // bold row
    foreach (var order in orders)
    {
        writer.WriteRow(order.Id, order.Customer, order.Amount, order.Date);
    }

    // rules can be added any time before Dispose
    writer.Options.AddDataBar("C2:C100001");
}   // Dispose finishes the file
```

## Into a stream

```csharp
using (var writer = new ExcelStreamWriter(stream, "Data"))   // the stream stays open
{
    writer.WriteRow(new List<object> { 1, "a", 2.5 });
    writer.WriteRow(new object[] { 2, "b", 3.5 }, new CellStyle { Italic = true });
}
```

Non-seekable streams work too, for example an ASP.NET response body. See [How-To Recipes](How-To-Recipes).

## Rules

| Topic | Behavior |
| :-- | :-- |
| Values | Typed as in `new Cellx(row, object)`. Text is **never** turned into a number: `"007"` stays `"007"`. `null` leaves the cell empty. |
| Set before the first row | Column widths, frozen panes, `ShowGridLines`, `Print.FitToPageWidth` |
| Any time before `Dispose` | Conditional formats, dropdowns, merges, protection, other print settings |
| Ignored | `AutoFitColumns`: the rows are not kept, so nothing can be measured |
| A bad value | `WriteRow` throws and writes nothing of that row. The file stays valid. |
| Limit | 1,048,576 rows per sheet, one sheet per writer |
