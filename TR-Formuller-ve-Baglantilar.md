*[English](Formulas-and-Links)*

# Formüller ve Bağlantılar

![Formüller ve bağlantılar](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/formulas-links.png)

## Formüller

```csharp
var workbook = new ExcelWorkbook();
workbook.AddSheet("Ürünler").AddTable(products, "A1", new TableOptions { Name = "Products" });

workbook.AddSheet("Özet")
    .Add(new Cellx(1, "Ürün sayısı"))
    .Add(new Cellx(1, new ExcelFormula("COUNTA(Products[Name])")))
    .Add(new Cellx(2, "Toplam"))
    .Add(new Cellx(2, new ExcelFormula("=SUM(Products[Price])")) { Style = new CellStyle { NumberFormat = "#,##0.00" } })
    .Add(new Cellx(3, "Ortalama"))
    .Add(new Cellx(3, new ExcelFormula("ROUND(AVERAGE(Products[Price]),2)")));

workbook.SaveFile("formuller", path);
```

- Baştaki `=` isteğe bağlıdır.
- Formülü dosya formatının sakladığı gibi yaz: **İngilizce fonksiyon adları** ve argümanlar arasında **virgül** (`ROUND(A1,2)`). Excel'in dili ne olursa olsun kural aynıdır. Türkçe Excel formülü kendisi çevirip `YUVARLA(A1;2)` olarak gösterir.
- Excel formülleri dosyayı açarken hesaplar. Kütüphane önceden hesaplanmış sonuç yazmaz.
- Metin hiçbir zaman formüle dönüşmez. Formülü yalnız `ExcelFormula` yazar. Bu yüzden `=HYPERLINK(...)` gibi bir kullanıcı girdisi zararsız metin olarak kalır.

İşe yarayan başvurular:

| Başvuru | Anlamı |
| :-- | :-- |
| `SUM(B2:B10)` | Aynı sayfadaki aralık |
| `SUM(Products!C2:C10)` | Başka sayfadaki aralık |
| `SUM('Satış 2026'!C2:C10)` | Boşluklu sayfa adı tırnak ister |
| `SUM(Products[Price])` | `Products` adlı Excel tablosunun bir sütunu |

## Bağlantılar

```csharp
sheet.Add(new Cellx(4, new ExcelLink("https://github.com/doxa-labs/ExcelLabs", "GitHub'da ExcelLabs")));
sheet.Add(new Cellx(5, new ExcelLink("mailto:info@example.com", "Bize yazın")));
sheet.Add(new Cellx(6, new ExcelLink("#Ürünler!A1", "Listeye dön")));   // çalışma kitabının içinde bir yer
```

- Stil verilmezse bağlantı mavi ve altı çizili görünür.
- `#` ile başlayan hedef, çalışma kitabının içindeki bir yerdir. Sayfa var olmalıdır, yoksa kaydetme hata verir.
- Web bağlantıları tam adres olmalıdır (`https://...`). `file:` bağlantıları yalnız açıkça yazılınca çalışır (`file:///C:/raporlar/a.xlsx`).
