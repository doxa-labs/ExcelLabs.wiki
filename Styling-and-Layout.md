*[Türkçe](TR-Stil-ve-Duzen)*

# Styling and Layout

![Styled report](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/styled-report.png)

## Cell styles

Create a `CellStyle` once and give it to as many cells as you like. Equal styles are stored once in the file.

```csharp
var title  = new CellStyle { Bold = true, FontSize = 16, FontColor = "#FFFFFF", FillColor = "#1F4E78", HorizontalAlign = HorizontalAlign.Center };
var header = new CellStyle { Bold = true, FillColor = "#DDEBF7", Border = BorderLine.Thin, BorderColor = "#9BC2E6" };
var money  = new CellStyle { NumberFormat = "#,##0.00", Border = BorderLine.Thin };
var date   = new CellStyle { NumberFormat = "dd.mm.yyyy" };

var cells = new List<Cellx>
{
    new Cellx(1, "Sales 2026") { Style = title },
    new Cellx(1, "") { Style = title },             // styled empty cells carry the fill across the merged title
    new Cellx(1, "") { Style = title },

    new Cellx(2, "Region") { Style = header },
    new Cellx(2, "Amount") { Style = header },
    new Cellx(2, "Date") { Style = header },

    new Cellx(3, "Europe"),
    new Cellx(3, 120500.5) { Style = money },
    new Cellx(3, new DateTime(2026, 3, 31)) { Style = date },
};
```

| Property | Values |
| :-- | :-- |
| `Bold`, `Italic`, `Underline`, `Strikethrough`, `WrapText` | `true` / `false` |
| `FontName`, `FontSize` | `"Arial"`, `12` (default Calibri 11) |
| `FontColor`, `FillColor`, `BorderColor` | `"#C00000"`, `"C00000"` or `"FFC00000"` |
| `Border` | `BorderLine.Thin`, `Medium`, `Thick`, `Dashed`, `Dotted`, `Double` |
| `HorizontalAlign` | `Left`, `Center`, `Right`, `Justify` |
| `VerticalAlign` | `Top`, `Center`, `Bottom` |
| `NumberFormat` | Any Excel format, see below |
| `Locked` | `false` keeps a cell editable on a protected sheet |

### Number formats

A number format changes how a number looks, not its value.

| Format | 1234567.891 shows | Use for |
| :-- | :-- | :-- |
| `#,##0` | 1,234,568 | Whole amounts |
| `#,##0.00` | 1,234,567.89 | Money |
| `0.0%` | (0.183 →) 18.3% | Percentages; store 0.183, not 18.3 |
| `#,##0.00 "₺"` | 1,234,567.89 ₺ | Currency text after the number |
| `dd.mm.yyyy` | (a date →) 07.12.2026 | A fixed date format |
| `[h]:mm:ss` | (a duration →) 26:30:00 | Durations over 24 hours |

Dates without a format use the user's own short date format.

## Sheet layout

`SheetOptions` holds everything about the sheet itself. Its methods chain.

```csharp
var layout = new SheetOptions { FreezeRows = 2, AutoFitColumns = true }
    .Merge("A1:C1")              // a title across three columns
    .SetRowHeight(1, 28)
    .SetColumnWidth("A", 20);    // manual widths win over auto-fit

ExcelLabs.SaveFile("styled", path, "Sales", cells, layout);
```

| Option | What it does |
| :-- | :-- |
| `FreezeRows`, `FreezeColumns` | Keep the top rows / left columns visible while scrolling |
| `AutoFitColumns` | Sets widths from the longest value, as it is shown (with its number format) |
| `SetColumnWidth("A", 20)` | Width in characters (Excel's default is 8.43) |
| `SetRowHeight(1, 28)` | Height in points (Excel's default is 15) |
| `Merge("A1:C1")` | One cell across a range; Excel shows only the top-left value |
| `ShowGridLines = false` | Hides the gray grid for a clean report |

`ToBytes` and `SaveToStream` take the same options: `ExcelLabs.ToBytes("Sales", cells, options: layout)`.
