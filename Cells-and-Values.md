*[Türkçe](TR-Hucreler-ve-Degerler)*

# Cells and Values

## Rows and columns

```csharp
var cells = new List<Cellx>
{
    new Cellx(1, "A1"),           // no column: next free column of row 1 → A
    new Cellx(1, "B1"),           // → B
    new Cellx(1, "D1", "D"),      // explicit column
    new Cellx(1, "E1"),           // continues after the last used column → E
};
```

- Cells can be added **in any order**. The library sorts rows and columns.
- The same cell twice: the last value wins.
- Column names are letters from `A` to `XFD`, not case sensitive.

Convert between numbers and letters:

```csharp
for (int i = 1; i <= 5; i++)
{
    string column = ExcelLabs.ColumnIndexToColumnLetter(i);   // 1 → "A", 5 → "E"
    cells.Add(new Cellx(4, $"Column {column}", column));
}

int index = ExcelLabs.ColumnLetterToColumnIndex("AB");        // 28
```

## How values are written

There are two constructors, and they treat text differently.

| Constructor | Value | In Excel |
| :-- | :-- | :-- |
| `new Cellx(row, string)` | `"1500"`, `"-2.5"`, `"1e3"` | Number |
| | `"1,500"`, `"12abc"` | Text |
| `new Cellx(row, object)` | `42`, `19.99m`, `2.5` | Number |
| | `true` | TRUE |
| | `DateTime`, `DateTimeOffset` | Date (the user's short date format) |
| | `TimeSpan` | Duration such as 26:30:00 |
| | `(object)"007"` | Text, exactly as given |
| either | `null` or `""` | Empty cell |

```csharp
cells.Add(new Cellx(2, "1500"));                       // number
cells.Add(new Cellx(2, "1,500"));                      // text
cells.Add(new Cellx(2, (object)"007"));                // text: keeps its zeros
cells.Add(new Cellx(2, 42));                           // int
cells.Add(new Cellx(2, 19.99m));                       // decimal
cells.Add(new Cellx(2, true));                         // TRUE
cells.Add(new Cellx(2, new DateTime(2026, 12, 7)));    // date
cells.Add(new Cellx(2, TimeSpan.FromHours(26.5)));     // 26:30:00
```

> **Culture never matters.** A text value is a number only in the invariant form (`1500.75`). On a Turkish or German machine `"1,5"` stays text. Pass a `decimal` or `double` when you have a number.

> **Codes with leading zeros** (postcodes, product codes, phone numbers): pass them as `object`, or use a string property with `AddTable`. Both keep `"007"` as text.

## Notes

A note shows when the mouse is over the cell. A red triangle marks it.

```csharp
cells.Add(new Cellx(3, "Checked") { Note = "Checked by the finance team" });
```

## Characters Excel cannot store

Some control characters (for example `\u0001`) are not allowed in Excel files.

- `SaveFile` throws an `ArgumentException` that names the cell.
- `SaveFileWithCleanXmlText` removes them, and `ExcelLabs.CleanTextForXml(text)` does the same for one value.

```csharp
ExcelLabs.SaveFileWithCleanXmlText("clean", path, "Values", cells);
```

## Limits

| Limit | Value |
| :-- | :-- |
| Rows | 1,048,576 |
| Columns | 16,384 (`XFD`) |
| Text in one cell | 32,767 characters |
| Sheet name | 31 characters; `: \ / ? * [ ]` become `_` |
