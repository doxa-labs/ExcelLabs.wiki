*[Türkçe](TR-Formuller-ve-Baglantilar)*

# Formulas and Links

![Formulas and links](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/formulas-links.png)

## Formulas

```csharp
var workbook = new ExcelWorkbook();
workbook.AddSheet("Products").AddTable(products, "A1", new TableOptions { Name = "Products" });

workbook.AddSheet("Summary")
    .Add(new Cellx(1, "Products"))
    .Add(new Cellx(1, new ExcelFormula("COUNTA(Products[Name])")))
    .Add(new Cellx(2, "Total"))
    .Add(new Cellx(2, new ExcelFormula("=SUM(Products[Price])")) { Style = new CellStyle { NumberFormat = "#,##0.00" } })
    .Add(new Cellx(3, "Average"))
    .Add(new Cellx(3, new ExcelFormula("ROUND(AVERAGE(Products[Price]),2)")));

workbook.SaveFile("formulas", path);
```

- The leading `=` is optional.
- Write formulas as the file format stores them: **English function names and commas** between arguments (`ROUND(A1,2)`), whatever the language of Excel. Excel shows them translated (`YUVARLA(A1;2)`) on a Turkish Excel.
- Excel calculates the formulas when it opens the file. The library writes no cached result.
- Text never becomes a formula. Only `ExcelFormula` writes one, so user input such as `=HYPERLINK(...)` stays harmless text.

Useful references:

| Reference | Meaning |
| :-- | :-- |
| `SUM(B2:B10)` | A range on the same sheet |
| `SUM(Products!C2:C10)` | A range on another sheet |
| `SUM('Sales 2026'!C2:C10)` | A sheet name with spaces needs quotes |
| `SUM(Products[Price])` | A column of the Excel table named `Products` |

## Links

```csharp
sheet.Add(new Cellx(4, new ExcelLink("https://github.com/doxa-labs/ExcelLabs", "ExcelLabs on GitHub")));
sheet.Add(new Cellx(5, new ExcelLink("mailto:info@example.com", "Write to us")));
sheet.Add(new Cellx(6, new ExcelLink("#Products!A1", "Go to the list")));   // a place in this workbook
```

- Links get the blue underlined look unless you set a `Style`.
- A target that starts with `#` is a place in the workbook. The sheet must exist, or saving throws.
- Web links must be absolute (`https://...`). `file:` links work only when written out in full (`file:///C:/reports/a.xlsx`).
