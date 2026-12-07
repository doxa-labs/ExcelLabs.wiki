*[English](Tables-and-Workbooks)*

# Tablolar ve Çalışma Kitapları

![Excel tablosu](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/excel-table.png)

## Tek satırda bir liste

```csharp
public class Product
{
    [ExcelColumn(Order = 0)]
    public int Id { get; set; }

    [ExcelColumn(Name = "Ürün adı", Order = 1)]
    public string Name { get; set; }

    [ExcelColumn(NumberFormat = "#,##0.00")]
    public decimal Price { get; set; }

    [ExcelColumn(NumberFormat = "dd.mm.yyyy")]
    public DateTime Added { get; set; }

    public bool InStock { get; set; }

    [ExcelColumn(Ignore = true)]
    public string InternalCode { get; set; }
}

ExcelLabs.SaveList("urunler", path, "Ürünler", products);
// ya da: byte[] bytes = ExcelLabs.ListToBytes("Ürünler", products);
```

`SaveList`, filtre düğmeli ve bantlı satırlı bir Excel tablosu yazar. Başlık satırını sabitler ve sütun genişliklerini ayarlar.

### `[ExcelColumn]`

| Ayar | Etkisi |
| :-- | :-- |
| `Name = "Ürün adı"` | Başlık metni (varsayılan: property adı) |
| `Order = 0` | Sütun sırası. Sırası verilmeyen property'ler tanımlandıkları sırayla gelir |
| `NumberFormat = "#,##0.00"` | Bütün sütunun sayı formatı |
| `Ignore = true` | Property'yi dışarıda bırakır |

Değerler tipini korur: sayılar sayı, tarihler tarih kalır. **String property'ler metin kalır**, `"007"` baştaki sıfırlarını kaybetmez. `null` değer boş hücre olur.

## Birden çok sayfa

```csharp
var workbook = new ExcelWorkbook();

workbook.AddSheet("Ürünler")
        .AddTable(products, "A1", new TableOptions { Name = "Products", Style = "TableStyleMedium9" });

ExcelSheet plain = workbook.AddSheet("Düz");
plain.AddTable(products, "B2", new TableOptions { AsExcelTable = false });   // düz hücreler, kalın başlık

workbook.Properties.Title = "Ürün raporu";
workbook.Properties.Author = "Doxa Labs";

workbook.SaveFile("calisma-kitabi", path);    // ya da workbook.ToBytes(), workbook.SaveToStream(stream)
```

- Sayfa adları benzersiz olmalıdır. Büyük-küçük harf fark etmez.
- `ExcelSheet.Add(hücre)` ve `ExcelSheet.Cells`, `SaveFile`'daki hücre listesi gibi çalışır.
- Her sayfanın kendi `Options` ayarı vardır. Bkz. [Stil ve Düzen](TR-Stil-ve-Duzen).

### `TableOptions`

| Ayar | Varsayılan | Not |
| :-- | :-- | :-- |
| `AsExcelTable` | `true` | `false` değeri kalın başlıklı düz hücre yazar |
| `Name` | `Table1`, `Table2`... | `SUM(Products[Price])` gibi formüllerde kullanılır. Harf, rakam, `_` ve `.` içerebilir |
| `Style` | `TableStyleMedium2` | `TableStyleLight1-21`, `TableStyleMedium1-28`, `TableStyleDark1-11` ya da `null` |
| `ShowRowStripes` | `true` | Bantlı satırlar |
| `ShowColumnStripes`, `ShowFirstColumn`, `ShowLastColumn` | `false` | |
| `HeaderStyle` | kalın | Yalnız `AsExcelTable = false` iken kullanılır |

Tablolar birbirinin ya da birleşik hücrelerin üstüne gelemez. Tekrar eden ya da boş başlıklar benzersiz yapılır (`city2`, `Column4`).

## DataTable

```csharp
var data = new DataTable();
data.Columns.Add("Şehir", typeof(string));
data.Columns.Add("Nüfus", typeof(int));
data.Rows.Add("İstanbul", 15655924);
data.Rows.Add("Ankara", 5864049);

workbook.AddSheet("Şehirler").AddTable(data);
```

`DBNull` değer boş hücre olur. Sütunun `Caption` değeri doluysa başlık olarak o kullanılır.
