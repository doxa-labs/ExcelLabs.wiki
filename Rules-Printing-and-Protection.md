*[Türkçe](TR-Kurallar-Yazdirma-ve-Koruma)*

# Rules, Printing and Protection

![Conditional formats](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/conditional-formats.png)

All of these are methods and properties of a sheet's `SheetOptions`. Ranges use the `A1:B10` style.

## Conditional formats

```csharp
sheet.Options
    .AddDataBar("B2:B50")                                     // a bar as long as the value
    .AddColorScale("C2:C50")                                  // red → yellow → green
    .AddHighlight("C2:C50", HighlightCondition.LessThan, 50,
                  new CellStyle { FontColor = "#9C0006", FillColor = "#FFC7CE" })
    .AddHighlight("C2:C50", HighlightCondition.Between, 80, 100,
                  new CellStyle { Bold = true });
```

- `AddColorScale(range, lowColor, highColor, middleColor)`: pass `middleColor: null` for a two-color scale.
- `HighlightCondition`: `GreaterThan`, `GreaterThanOrEqual`, `LessThan`, `LessThanOrEqual`, `Equal`, `NotEqual`, `Between`, `NotBetween`.
- A highlight uses the font style and color, fill and border of its `CellStyle`.

## Dropdowns and number rules

```csharp
sheet.Options
    .AddDropdown("D2:D50", new[] { "Open", "Done", "Late" }, "Use Open, Done or Late.")
    .AddDropdownFromRange("E2:E50", "Lists!$A$1:$A$20")       // choices from cells
    .AddNumberRule("C2:C50", 0, 100, wholeNumbersOnly: true);
```

Dropdown items cannot contain commas and can have 255 characters in total. For longer lists, put the choices on a sheet and use `AddDropdownFromRange`.

## Notes

```csharp
sheet.Add(new Cellx(1, "Status") { Note = "Pick a status from the list" });
```

`workbook.Properties.Author` is shown as the note author.

## Sheet protection

```csharp
sheet.Add(new Cellx(2, "Open", "D") { Style = new CellStyle { Locked = false } });   // stays editable
sheet.Options.Protect("s3cret");     // or Protect() without a password
```

The password is stored as a salted SHA-512 hash, as Excel does. Protection stops accidental edits. It is not encryption: the data can still be read.

## Printing

```csharp
sheet.Options.ShowGridLines = false;
sheet.Options.Print.Landscape = true;
sheet.Options.Print.PaperSize = PaperSize.A4;
sheet.Options.Print.FitToPageWidth = true;
sheet.Options.Print.RepeatHeaderRows = 1;
sheet.Options.Print.Header = "Targets && Results";      // && prints one &
sheet.Options.Print.Footer = "Page &P of &N";
```

| Code | Prints |
| :-- | :-- |
| `&P` | Page number |
| `&N` | Number of pages |
| `&D` | Date |
| `&A` | Sheet name |
| `&L`, `&C`, `&R` at the start | Left, center (default) or right section |
| `&&` | A literal `&` |

## Document properties

```csharp
workbook.Properties.Title = "Targets 2026";
workbook.Properties.Subject = "Q4";
workbook.Properties.Author = "Doxa Labs";
workbook.Properties.Company = "Doxa Labs Ltd";
workbook.Properties.Keywords = "sales, 2026";
```

They show in Excel under File → Info.
