*[English](How-To-Recipes)*

# Nasıl Yapılır

## ASP.NET Core'dan Excel dosyası döndürme

```csharp
const string XlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// Minimal API
app.MapGet("/siparisler.xlsx", (OrderService orders) =>
{
    byte[] bytes = ExcelLabs.ListToBytes("Siparişler", orders.All());
    return Results.File(bytes, XlsxType, "siparisler.xlsx");
});

// MVC controller
public IActionResult Export()
{
    byte[] bytes = ExcelLabs.ListToBytes("Siparişler", _orders.All());
    return File(bytes, XlsxType, "siparisler.xlsx");
}
```

> **Doğrudan `Response.Body`'ye yazma.** Excel.Labs senkron yazar. ASP.NET Core ise yanıta senkron yazmayı varsayılan olarak engeller. `ToBytes` kullan. Çok büyük dosyalarda aşağıdaki geçici dosya tarifini uygula.

### ASP.NET Core'dan çok büyük dosyalar

```csharp
public IActionResult ExportAll()
{
    string temp = Path.GetTempPath();
    string title = "siparisler-" + Guid.NewGuid().ToString("N");

    using (var writer = ExcelStreamWriter.CreateFile(title, temp, "Siparişler"))
    {
        writer.WriteHeader("No", "Müşteri", "Tutar");
        foreach (var o in _orders.Stream())
            writer.WriteRow(o.Id, o.Customer, o.Amount);
    }

    var file = new FileStream(Path.Combine(temp, title + ".xlsx"), FileMode.Open, FileAccess.Read,
                              FileShare.None, 4096, FileOptions.DeleteOnClose);
    return File(file, XlsxType, "siparisler.xlsx");     // yanıt bitince geçici dosya silinir
}
```

## .NET Framework üzerinde ASP.NET MVC

```csharp
public ActionResult Export()
{
    byte[] bytes = ExcelLabs.ListToBytes("Siparişler", _orders.All());
    return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "siparisler.xlsx");
}
```

## E-posta eki olarak gönderme

```csharp
byte[] bytes = workbook.ToBytes();
var attachment = new System.Net.Mail.Attachment(new MemoryStream(bytes), "rapor.xlsx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
message.Attachments.Add(attachment);
```

## Her gruba bir sayfa ve toplam satırı

```csharp
var workbook = new ExcelWorkbook();
foreach (var group in products.GroupBy(p => p.InStock ? "Stokta" : "Tükendi"))
{
    ExcelSheet sheet = workbook.AddSheet(group.Key);
    sheet.Options.FreezeRows = 1;
    sheet.Options.AutoFitColumns = true;
    sheet.AddTable(group.ToList(), "A1", new TableOptions { AsExcelTable = false });

    int last = group.Count() + 1;   // başlık + satırlar
    sheet.Add(new Cellx(last + 1, "Toplam", "B") { Style = new CellStyle { Bold = true } });
    sheet.Add(new Cellx(last + 1, new ExcelFormula($"SUM(C2:C{last})"), "C")
    {
        Style = new CellStyle { Bold = true, NumberFormat = "#,##0.00" },
    });
}
byte[] bytes = workbook.ToBytes();
```

## Yüzde, Türkçe tarih ve para birimi

```csharp
var cells = new List<Cellx>
{
    new Cellx(1, 0.183) { Style = new CellStyle { NumberFormat = "0.0%" } },                       // %18,3
    new Cellx(1, new DateTime(2026, 12, 7)) { Style = new CellStyle { NumberFormat = "dd.mm.yyyy" } }, // 07.12.2026
    new Cellx(1, 1234567.891) { Style = new CellStyle { NumberFormat = "#,##0.00 \"₺\"" } },          // 1.234.567,89 ₺
};
ExcelLabs.SaveFile("formatlar", path, "Formatlar", cells, new SheetOptions { AutoFitColumns = true });
```

Binlik ve ondalık ayırıcılar, dosyayı açan kişinin Excel ayarlarına uyar. Aynı dosya İngilizce Excel'de `1,234,567.89 ₺` olarak görünür.

## Veritabanı sorgusunu dışa aktarma

```csharp
var table = new DataTable();
using (var reader = command.ExecuteReader())
{
    table.Load(reader);
}

var workbook = new ExcelWorkbook();
workbook.AddSheet("Veri").AddTable(table);
workbook.SaveFile("disa-aktarim", path);
```

Milyonlarca satır için veriyi data reader ile oku ve her satırda `ExcelStreamWriter.WriteRow` çağır. Bkz. [Büyük Dosyalar](TR-Buyuk-Dosyalar).

## Birim testinde dosyayı kontrol etme

Excel.Labs dosya yazar, dosya okumaz. Çıktıyı testte kontrol etmek için dosyayı yalnız test projesinde DocumentFormat.OpenXml ya da ClosedXML ile aç. Kütüphanenin kendi testleri de ürettiği her dosyayı `OpenXmlValidator` ile doğrular.
