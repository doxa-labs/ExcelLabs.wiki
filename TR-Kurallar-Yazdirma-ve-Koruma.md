*[English](Rules-Printing-and-Protection)*

# Kurallar, Yazdırma ve Koruma

![Koşullu biçimler](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/conditional-formats.png)

Bu ayarların hepsi bir sayfanın `SheetOptions` nesnesinde durur. Aralıklar `A1:B10` biçiminde yazılır.

## Koşullu biçimler

```csharp
sheet.Options
    .AddDataBar("B2:B50")                                     // değer kadar uzun bir çubuk
    .AddColorScale("C2:C50")                                  // kırmızı → sarı → yeşil
    .AddHighlight("C2:C50", HighlightCondition.LessThan, 50,
                  new CellStyle { FontColor = "#9C0006", FillColor = "#FFC7CE" })
    .AddHighlight("C2:C50", HighlightCondition.Between, 80, 100,
                  new CellStyle { Bold = true });
```

- `AddColorScale(aralık, düşükRenk, yüksekRenk, ortaRenk)`: iki renkli skala için `middleColor: null` ver.
- `HighlightCondition` değerleri: `GreaterThan`, `GreaterThanOrEqual`, `LessThan`, `LessThanOrEqual`, `Equal`, `NotEqual`, `Between`, `NotBetween`.
- Vurgu, `CellStyle` içindeki yazı stilini ve rengini, zemini ve kenarlığı kullanır.

## Açılır listeler ve sayı kuralları

```csharp
sheet.Options
    .AddDropdown("D2:D50", new[] { "Açık", "Bitti", "Gecikti" }, "Açık, Bitti ya da Gecikti seçin.")
    .AddDropdownFromRange("E2:E50", "Listeler!$A$1:$A$20")    // seçenekler hücrelerden
    .AddNumberRule("C2:C50", 0, 100, wholeNumbersOnly: true);
```

Liste öğeleri virgül içeremez ve toplam 255 karakteri geçemez. Daha uzun listelerde seçenekleri bir sayfaya yaz ve `AddDropdownFromRange` kullan.

## Notlar

```csharp
sheet.Add(new Cellx(1, "Durum") { Note = "Listeden bir durum seçin" });
```

Notun yazarı olarak `workbook.Properties.Author` görünür.

## Sayfa koruma

```csharp
sheet.Add(new Cellx(2, "Açık", "D") { Style = new CellStyle { Locked = false } });   // düzenlenebilir kalır
sheet.Options.Protect("s3cret");     // ya da şifresiz: Protect()
```

Şifre, Excel'in yaptığı gibi tuzlu SHA-512 hash olarak saklanır. Koruma yanlışlıkla yapılan değişiklikleri engeller. Şifreleme değildir: veri yine okunabilir.

## Yazdırma

```csharp
sheet.Options.ShowGridLines = false;
sheet.Options.Print.Landscape = true;
sheet.Options.Print.PaperSize = PaperSize.A4;
sheet.Options.Print.FitToPageWidth = true;
sheet.Options.Print.RepeatHeaderRows = 1;
sheet.Options.Print.Header = "Hedefler && Sonuçlar";     // && tek bir & yazdırır
sheet.Options.Print.Footer = "Sayfa &P / &N";
```

| Kod | Yazdırılan |
| :-- | :-- |
| `&P` | Sayfa numarası |
| `&N` | Toplam sayfa |
| `&D` | Tarih |
| `&A` | Sayfa adı |
| Başta `&L`, `&C`, `&R` | Sol, orta (varsayılan) ya da sağ bölüm |
| `&&` | Düz bir `&` karakteri |

## Belge özellikleri

```csharp
workbook.Properties.Title = "Hedefler 2026";
workbook.Properties.Subject = "4. çeyrek";
workbook.Properties.Author = "Doxa Labs";
workbook.Properties.Company = "Doxa Labs Ltd";
workbook.Properties.Keywords = "satış, 2026";
```

Bu bilgiler Excel'de Dosya → Bilgi bölümünde görünür.
