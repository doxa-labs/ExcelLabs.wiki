*[English](Cells-and-Values)*

# Hücreler ve Değerler

## Satırlar ve sütunlar

```csharp
var cells = new List<Cellx>
{
    new Cellx(1, "A1"),           // sütun yok: 1. satırın bir sonraki boş sütunu → A
    new Cellx(1, "B1"),           // → B
    new Cellx(1, "D1", "D"),      // sütun açıkça verildi
    new Cellx(1, "E1"),           // en son kullanılan sütundan devam eder → E
};
```

- Hücreleri **istediğin sırayla** ekleyebilirsin. Kütüphane satırları ve sütunları kendisi sıralar.
- Aynı hücreye iki değer yazılırsa sonuncusu kalır.
- Sütun adları `A` ile `XFD` arasındaki harflerdir. Büyük-küçük harf fark etmez.

Sütun numarasını harfe ya da harfi numaraya çevirme:

```csharp
for (int i = 1; i <= 5; i++)
{
    string column = ExcelLabs.ColumnIndexToColumnLetter(i);   // 1 → "A", 5 → "E"
    cells.Add(new Cellx(4, $"Sütun {column}", column));
}

int index = ExcelLabs.ColumnLetterToColumnIndex("AB");        // 28
```

## Değerler nasıl yazılır

İki constructor var. Metni farklı ele alırlar.

| Constructor | Değer | Excel'de |
| :-- | :-- | :-- |
| `new Cellx(satır, string)` | `"1500"`, `"-2.5"`, `"1e3"` | Sayı |
| | `"1,500"`, `"12abc"` | Metin |
| `new Cellx(satır, object)` | `42`, `19.99m`, `2.5` | Sayı |
| | `true` | TRUE (DOĞRU) |
| | `DateTime`, `DateTimeOffset` | Tarih (kullanıcının kısa tarih formatı) |
| | `TimeSpan` | 26:30:00 gibi süre |
| | `(object)"007"` | Metin, verildiği gibi |
| ikisi de | `null` ya da `""` | Boş hücre |

```csharp
cells.Add(new Cellx(2, "1500"));                       // sayı
cells.Add(new Cellx(2, "1,500"));                      // metin
cells.Add(new Cellx(2, (object)"007"));                // metin: baştaki sıfırlar kalır
cells.Add(new Cellx(2, 42));                           // int
cells.Add(new Cellx(2, 19.99m));                       // decimal
cells.Add(new Cellx(2, true));                         // DOĞRU
cells.Add(new Cellx(2, new DateTime(2026, 12, 7)));    // tarih
cells.Add(new Cellx(2, TimeSpan.FromHours(26.5)));     // 26:30:00
```

> **Bilgisayarın kültür ayarı sonucu değiştirmez.** Metin bir değer yalnız invariant biçimde (`1500.75`) sayı olur. Türkçe bir bilgisayarda da `"1,5"` metin kalır. Elinde sayı varsa `decimal` ya da `double` olarak ver.

> **Başında sıfır olan kodlar** (posta kodu, ürün kodu, telefon): `object` olarak ver ya da `AddTable` ile string property kullan. İkisi de `"007"` değerini metin olarak korur.

## Notlar

Fare hücrenin üstüne gelince not görünür. Hücrenin köşesinde kırmızı bir üçgen çıkar.

```csharp
cells.Add(new Cellx(3, "Kontrol edildi") { Note = "Finans ekibi kontrol etti" });
```

## Excel'in saklayamadığı karakterler

Bazı kontrol karakterleri (örneğin `\u0001`) Excel dosyasında yer alamaz.

- `SaveFile` bu durumda hücreyi belirten bir `ArgumentException` fırlatır.
- `SaveFileWithCleanXmlText` bu karakterleri siler. `ExcelLabs.CleanTextForXml(metin)` aynı işi tek bir değer için yapar.

```csharp
ExcelLabs.SaveFileWithCleanXmlText("temiz", path, "Değerler", cells);
```

## Sınırlar

| Sınır | Değer |
| :-- | :-- |
| Satır | 1.048.576 |
| Sütun | 16.384 (`XFD`) |
| Bir hücredeki metin | 32.767 karakter |
| Sayfa adı | 31 karakter. `: \ / ? * [ ]` karakterleri `_` olur |
