*[English](Large-Files)*

# Büyük Dosyalar

`SaveFile`, `ToBytes` ve `ExcelWorkbook` bütün hücreleri dosyayı yazana kadar bellekte tutar. On binlerce satır için bu sorun değildir. Daha fazlası için `ExcelStreamWriter` kullan: her satırı doğrudan dosyaya yazar, bellek kullanımı sabit kalır. 100.000 satır yaklaşık yarım saniye sürer.

```csharp
using (var writer = ExcelStreamWriter.CreateFile("siparisler", path, "Siparişler"))
{
    // ilk satırdan önce: sayfanın en üstüne yazılır
    writer.Options.FreezeRows = 1;
    writer.Options.SetColumnWidth("B", 18).SetColumnWidth("D", 18);
    writer.Properties.Title = "Siparişler";

    writer.WriteHeader("No", "Müşteri", "Tutar", "Tarih");     // kalın satır
    foreach (var order in orders)
    {
        writer.WriteRow(order.Id, order.Customer, order.Amount, order.Date);
    }

    // kurallar Dispose'dan önce herhangi bir anda eklenebilir
    writer.Options.AddDataBar("C2:C100001");
}   // Dispose dosyayı tamamlar
```

## Bir stream'e yazma

```csharp
using (var writer = new ExcelStreamWriter(stream, "Veri"))   // stream açık kalır
{
    writer.WriteRow(new List<object> { 1, "a", 2.5 });
    writer.WriteRow(new object[] { 2, "b", 3.5 }, new CellStyle { Italic = true });
}
```

Arama yapılamayan (non-seekable) stream'ler de çalışır. ASP.NET için [Nasıl Yapılır](TR-Nasil-Yapilir) sayfasına bak.

## Kurallar

| Konu | Davranış |
| :-- | :-- |
| Değerler | `new Cellx(satır, object)` gibi tipli yazılır. Metin **hiçbir zaman** sayıya dönmez: `"007"` olduğu gibi kalır. `null` hücreyi boş bırakır. |
| İlk satırdan önce ayarlananlar | Sütun genişlikleri, sabit satır ve sütunlar, `ShowGridLines`, `Print.FitToPageWidth` |
| `Dispose`'dan önce herhangi bir anda | Koşullu biçimler, açılır listeler, birleştirmeler, koruma, diğer yazdırma ayarları |
| Yok sayılan | `AutoFitColumns`: satırlar bellekte tutulmadığı için ölçülemez |
| Hatalı değer | `WriteRow` hata fırlatır ve o satırdan hiçbir şey yazmaz. Dosya bozulmaz. |
| Sınır | Sayfa başına 1.048.576 satır, writer başına bir sayfa |
