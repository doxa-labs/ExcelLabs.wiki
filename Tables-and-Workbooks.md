*[Türkçe](TR-Tablolar-ve-Calisma-Kitaplari)*

# Tables and Workbooks

![Excel table](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/excel-table.png)

## A list in one line

```csharp
public class Product
{
    [ExcelColumn(Order = 0)]
    public int Id { get; set; }

    [ExcelColumn(Name = "Product name", Order = 1)]
    public string Name { get; set; }

    [ExcelColumn(NumberFormat = "#,##0.00")]
    public decimal Price { get; set; }

    [ExcelColumn(NumberFormat = "dd.mm.yyyy")]
    public DateTime Added { get; set; }

    public bool InStock { get; set; }

    [ExcelColumn(Ignore = true)]
    public string InternalCode { get; set; }
}

ExcelLabs.SaveList("products", path, "Products", products);
// or: byte[] bytes = ExcelLabs.ListToBytes("Products", products);
```

`SaveList` writes an Excel table with filter buttons and banded rows, freezes the header row and fits the columns.

### `[ExcelColumn]`

| Setting | Effect |
| :-- | :-- |
| `Name = "Product name"` | Header text (default: the property name) |
| `Order = 0` | Column order; properties without an order follow in declaration order |
| `NumberFormat = "#,##0.00"` | Number format for the whole column |
| `Ignore = true` | Leaves the property out |

Values keep their type: numbers stay numbers, dates stay dates, and **string properties stay text** (`"007"` keeps its zeros). `null` gives an empty cell.

## Several sheets

```csharp
var workbook = new ExcelWorkbook();

workbook.AddSheet("Products")
        .AddTable(products, "A1", new TableOptions { Name = "Products", Style = "TableStyleMedium9" });

ExcelSheet plain = workbook.AddSheet("Plain");
plain.AddTable(products, "B2", new TableOptions { AsExcelTable = false });   // plain cells, bold header

workbook.Properties.Title = "Product report";
workbook.Properties.Author = "Doxa Labs";

workbook.SaveFile("workbook", path);    // or workbook.ToBytes(), workbook.SaveToStream(stream)
```

- Sheet names must be unique (not case sensitive).
- `ExcelSheet.Add(cell)` and `ExcelSheet.Cells` work like the cell list of `SaveFile`.
- Each sheet has its own `Options` (see [Styling and Layout](Styling-and-Layout)).

### `TableOptions`

| Option | Default | Notes |
| :-- | :-- | :-- |
| `AsExcelTable` | `true` | `false` writes plain cells with a bold header |
| `Name` | `Table1`, `Table2`... | Used in formulas such as `SUM(Products[Price])`; letters, digits, `_` and `.` |
| `Style` | `TableStyleMedium2` | `TableStyleLight1-21`, `TableStyleMedium1-28`, `TableStyleDark1-11`, or `null` |
| `ShowRowStripes` | `true` | Banded rows |
| `ShowColumnStripes`, `ShowFirstColumn`, `ShowLastColumn` | `false` | |
| `HeaderStyle` | bold | Only for `AsExcelTable = false` |

Tables cannot overlap each other or merged cells. Duplicate or empty headers are made unique (`city2`, `Column4`).

## DataTable

```csharp
var data = new DataTable();
data.Columns.Add("City", typeof(string));
data.Columns.Add("Population", typeof(int));
data.Rows.Add("Istanbul", 15655924);
data.Rows.Add("Ankara", 5864049);

workbook.AddSheet("Cities").AddTable(data);
```

`DBNull` gives an empty cell. The column `Caption` is used as the header when it is set.
