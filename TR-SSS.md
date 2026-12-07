*[English](FAQ)*

# Sık Sorulan Sorular

**Bilgisayarda Excel kurulu olmalı mı?**
Hayır. Kütüphane dosya formatını kendisi yazar. Sunucuda, Linux'ta, macOS'ta, Docker'da ve Azure Functions'ta çalışır.

**Var olan bir .xlsx dosyasını okuyabilir ya da düzenleyebilir mi?**
Hayır. Excel.Labs yalnız dosya üretir. Dosya okumak için DocumentFormat.OpenXml, ClosedXML ya da ExcelDataReader kullan.

**.xls ya da .csv yazabilir mi?**
Hayır. `.xlsx` yazar. Bu formatı 2007'den beri her Excel, LibreOffice, Google Sheets ve Numbers açar. CSV düz metindir, kütüphane gerektirmez.

**Grafik, resim, pivot tablo?**
Desteklenmiyor. Koşullu biçimler (data bar, renk skalası) çoğu zaman küçük bir grafiğin işini görür.

**Sayı neden metin olarak çıkıyor?**
Metin bir değer yalnız invariant biçimde sayı olur: `"1500.75"`. `"1,500"` ve `"1.500,75"` metin kalır. Bunun yerine `decimal` ya da `double` ver. Bkz. [Hücreler ve Değerler](TR-Hucreler-ve-Degerler).

**Kodumun başındaki sıfırlar neden kayboluyor?**
`new Cellx(satır, "007")` sayı algılar. `new Cellx(satır, (object)"007")` kullan, `AddTable` ile string property ver ya da `ExcelStreamWriter` kullan. Bunlar metni metin olarak korur.

**Tarihler `####` olarak görünüyor.**
Sütun dar kalmıştır. `AutoFitColumns = true` ya da `SetColumnWidth` kullan.

**Formül `#AD?` (`#NAME?`) gösteriyor.**
İngilizce fonksiyon adı ve virgül kullan: `ROUND(A1,2)`, `YUVARLA(A1;2)` değil. Bkz. [Formüller ve Bağlantılar](TR-Formuller-ve-Baglantilar).

**Thread-safe mi?**
Her thread için ayrı bir `ExcelWorkbook`, hücre listesi ya da `ExcelStreamWriter` oluştur. Ayrı nesneler paralel çalışabilir. `CellStyle` nesnelerini değiştirmeyi bitirdikten sonra paylaşabilirsin.

**Dosya ne kadar büyük olabilir?**
Excel'deki gibi sayfa başına 1.048.576 satır ve 16.384 sütun. Birkaç yüz bin hücreden sonra [`ExcelStreamWriter`](TR-Buyuk-Dosyalar) kullan.

**Hangi .NET sürümleri destekleniyor?**
.NET Framework 4.6.2 ve üstü, .NET Core 2.0 ve üstü, .NET 5'ten .NET 10'a, Mono, Xamarin ve Unity. Excel.Labs, Microsoft desteği bittikten sonra da bu sürümleri desteklemeye devam eder. Bkz. [platform grafiği](https://github.com/doxa-labs/ExcelLabs/blob/master/README.tr.md).

**Hatayı ya da güvenlik sorununu nereye bildireyim?**
Hatalar: [issues](https://github.com/doxa-labs/ExcelLabs/issues). Güvenlik sorunları: gizli olarak, bkz. [SECURITY.md](https://github.com/doxa-labs/ExcelLabs/blob/master/SECURITY.md).
