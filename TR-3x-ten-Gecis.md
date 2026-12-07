*[English](Upgrading-from-3x)*

# 3.x'ten Geçiş

```
dotnet add package Excel.Labs --version 4.3.0
```

4.3.0, NuGet'teki ilk 4.x paketidir. Mevcut kod çalışmaya devam eder: `SaveFile`, `SaveFileWithCleanXmlText`, `CleanTextForXml`, `ColumnIndexToColumnLetter` ve `Cellx` aynı imzaya sahip.

## Senin için ne değişiyor

| Değişiklik | Ne yapmalısın |
| :-- | :-- |
| DocumentFormat.OpenXml artık gelmiyor | Uygulaman OpenXml'i doğrudan kullanıyorsa paketi kendin ekle |
| `title` düz bir dosya adı olmalı | Klasörü `path` olarak ver. `"raporlar/2026"` başlığı artık hata verir |
| `"1,500"` metin oluyor | Sayıları `decimal`/`double` olarak ya da invariant metinle (`"1500"`) ver |
| Geçersiz XML karakterleri `SaveFile`'da hata verir | `SaveFileWithCleanXmlText` kullan ya da değeri önce temizle |
| `""` ve `null` boş hücre oluyor | Bir şey yapma. Yalnız boş metin hücresi bekleyen bir testin varsa onu güncelle |
| Geçersiz sayfa adları düzeltiliyor | `: \ / ? * [ ]` karakterleri `_` olur, ad 31 karakterde kesilir |

## Neler düzeltildi

- Sütun adı verilmeyen hücreler geçersiz `-1` adresini alıyordu. Artık `A1`, `B1`... alıyor.
- Bazı bilgisayarlarda `"1,500"` gibi bir değer sayı olarak işaretleniyordu ve Excel dosyayı onarmak istiyordu.
- Hücreler satır satır eklenmek zorundaydı. Artık her sıra çalışıyor.

## Neler yeni

- Bağımlılık yok, yaklaşık 100 KB'lık tek DLL
- `ToBytes`, `SaveToStream`, `ColumnLetterToColumnIndex`
- [Stil ve düzen](TR-Stil-ve-Duzen), [tablolar ve çalışma kitapları](TR-Tablolar-ve-Calisma-Kitaplari), [formüller ve bağlantılar](TR-Formuller-ve-Baglantilar)
- [Kurallar, yazdırma ve koruma](TR-Kurallar-Yazdirma-ve-Koruma), [streaming writer](TR-Buyuk-Dosyalar)

Tam liste: [sürüm notları](https://github.com/doxa-labs/ExcelLabs/releases/tag/v4.3.0).
