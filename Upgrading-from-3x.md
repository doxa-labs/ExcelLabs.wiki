*[Türkçe](TR-3x-ten-Gecis)*

# Upgrading from 3.x

```
dotnet add package Excel.Labs --version 4.3.1
```

4.3.0 is the first 4.x package on NuGet. Existing code keeps working: `SaveFile`, `SaveFileWithCleanXmlText`, `CleanTextForXml`, `ColumnIndexToColumnLetter` and `Cellx` have the same signatures.

## What changes for you

| Change | What to do |
| :-- | :-- |
| DocumentFormat.OpenXml is no longer pulled in | If your app uses OpenXml directly, add the package yourself |
| `title` must be a plain file name | Pass the folder as `path`; `"reports/2026"` as a title now throws |
| `"1,500"` is text | Pass numbers as `decimal`/`double`, or as invariant text (`"1500"`) |
| Invalid XML characters throw in `SaveFile` | Use `SaveFileWithCleanXmlText`, or clean the value first |
| `""` and `null` are empty cells | Nothing, unless a test expected an empty text cell |
| Invalid sheet names are made valid | `: \ / ? * [ ]` become `_`, the name is cut to 31 characters |

## What was fixed

- Cells without a column name got the invalid reference `-1`. They now get `A1`, `B1`...
- On some machines a value such as `"1,500"` was marked as a number, and Excel asked to repair the file.
- Cells had to be added row by row. Any order works now.

## What is new

- No dependencies, one DLL of about 100 KB
- `ToBytes`, `SaveToStream`, `ColumnLetterToColumnIndex`
- [Styles and layout](Styling-and-Layout), [tables and workbooks](Tables-and-Workbooks), [formulas and links](Formulas-and-Links)
- [Rules, printing and protection](Rules-Printing-and-Protection), [the streaming writer](Large-Files)

Full list: [release notes](https://github.com/doxa-labs/ExcelLabs/releases/tag/v4.3.0).
