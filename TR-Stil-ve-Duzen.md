*[English](Styling-and-Layout)*

# Stil ve Düzen

![Stilli rapor](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/styled-report.png)

## Hücre stilleri

Bir `CellStyle` nesnesini bir kez oluştur, istediğin kadar hücrede kullan. Aynı stiller dosyada bir kez saklanır.

```csharp
var title  = new CellStyle { Bold = true, FontSize = 16, FontColor = "#FFFFFF", FillColor = "#1F4E78", HorizontalAlign = HorizontalAlign.Center };
var header = new CellStyle { Bold = true, FillColor = "#DDEBF7", Border = BorderLine.Thin, BorderColor = "#9BC2E6" };
var money  = new CellStyle { NumberFormat = "#,##0.00", Border = BorderLine.Thin };
var date   = new CellStyle { NumberFormat = "dd.mm.yyyy" };

var cells = new List<Cellx>
{
    new Cellx(1, "Satışlar 2026") { Style = title },
    new Cellx(1, "") { Style = title },             // stilli boş hücreler, birleşik başlığın zeminini taşır
    new Cellx(1, "") { Style = title },

    new Cellx(2, "Bölge") { Style = header },
    new Cellx(2, "Tutar") { Style = header },
    new Cellx(2, "Tarih") { Style = header },

    new Cellx(3, "Avrupa"),
    new Cellx(3, 120500.5) { Style = money },
    new Cellx(3, new DateTime(2026, 3, 31)) { Style = date },
};
```

| Özellik | Değerler |
| :-- | :-- |
| `Bold`, `Italic`, `Underline`, `Strikethrough`, `WrapText` | `true` / `false` |
| `FontName`, `FontSize` | `"Arial"`, `12` (varsayılan Calibri 11) |
| `FontColor`, `FillColor`, `BorderColor` | `"#C00000"`, `"C00000"` ya da `"FFC00000"` |
| `Border` | `BorderLine.Thin`, `Medium`, `Thick`, `Dashed`, `Dotted`, `Double` |
| `HorizontalAlign` | `Left`, `Center`, `Right`, `Justify` |
| `VerticalAlign` | `Top`, `Center`, `Bottom` |
| `NumberFormat` | Herhangi bir Excel formatı, aşağıya bak |
| `Locked` | `false` değeri, korumalı sayfada hücreyi düzenlenebilir bırakır |

### Sayı formatları

Sayı formatı sayının görünüşünü değiştirir, değerini değiştirmez.

| Format | 1234567.891 değeri böyle görünür | Kullanım |
| :-- | :-- | :-- |
| `#,##0` | 1.234.568 | Tam tutarlar |
| `#,##0.00` | 1.234.567,89 | Para |
| `0.0%` | (0.183 →) %18,3 | Yüzde. 18.3 değil, 0.183 sakla |
| `#,##0.00 "₺"` | 1.234.567,89 ₺ | Sayının ardından para birimi |
| `dd.mm.yyyy` | (bir tarih →) 07.12.2026 | Sabit tarih formatı |
| `[h]:mm:ss` | (bir süre →) 26:30:00 | 24 saati aşan süreler |

Formatta nokta ve virgül İngilizce yazılır: `,` binlik ayırıcı, `.` ondalık ayırıcıdır. Türkçe Excel aynı dosyayı kendi ayarlarıyla gösterir. Yukarıdaki görünümler Türkçe Excel'e göredir.

Format verilmeyen tarihler kullanıcının kendi kısa tarih formatıyla görünür.

## Sayfa düzeni

`SheetOptions`, sayfanın kendisiyle ilgili ayarları tutar. Metotları zincirlenebilir.

```csharp
var layout = new SheetOptions { FreezeRows = 2, AutoFitColumns = true }
    .Merge("A1:C1")              // üç sütuna yayılan başlık
    .SetRowHeight(1, 28)
    .SetColumnWidth("A", 20);    // elle verilen genişlik, auto-fit'ten önce gelir

ExcelLabs.SaveFile("stilli", path, "Satışlar", cells, layout);
```

| Ayar | Ne yapar |
| :-- | :-- |
| `FreezeRows`, `FreezeColumns` | Kaydırırken üstteki satırları ya da soldaki sütunları sabit tutar |
| `AutoFitColumns` | Genişliği en uzun değere göre, değerin görünen haliyle ayarlar |
| `SetColumnWidth("A", 20)` | Karakter cinsinden genişlik (Excel varsayılanı 8,43) |
| `SetRowHeight(1, 28)` | Punto cinsinden yükseklik (Excel varsayılanı 15) |
| `Merge("A1:C1")` | Bir aralığı tek hücre yapar. Excel yalnız sol üstteki değeri gösterir |
| `ShowGridLines = false` | Gri kılavuz çizgilerini gizler, rapor daha temiz görünür |

`ToBytes` ve `SaveToStream` aynı ayarları alır: `ExcelLabs.ToBytes("Satışlar", cells, options: layout)`.
