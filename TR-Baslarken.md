*[English](Getting-Started)*

# Başlarken

Excel.Labs, C# ile `.xlsx` dosyası üretir. Başka bir pakete ya da kurulu Excel'e ihtiyaç duymaz. Bu yüzden Windows, Linux ve macOS'ta, Docker'da ve bulutta çalışır.

## 1. Kurulum

```
dotnet add package Excel.Labs
```

Paket .NET Standard 2.0 hedefler: .NET Framework 4.6.2 ve üstünde, .NET Core 2.0 ve üstünde, .NET 5'ten .NET 10'a kadar çalışır.

## 2. İlk dosya

Bütün public tipler tek namespace'te durur:

```csharp
using Doxa.Labs.Excel.Models;
```

Her hücre bir `Cellx` nesnesidir: satır numarası, değer ve istersen sütun harfi.

```csharp
string path = AppContext.BaseDirectory;

var cells = new List<Cellx>
{
    new Cellx(1, "Ürün"),    new Cellx(1, "Fiyat"),
    new Cellx(2, "Klavye"),  new Cellx(2, 1499.90m),
    new Cellx(3, "Fare"),    new Cellx(3, 349m),
};

ExcelLabs.SaveFile("ilk", path, "Ürünler", cells);   // path/ilk.xlsx dosyasını yazar
```

- Satırlar **1**'den başlar.
- Sütun adı verilmeyen hücre, kendi satırındaki bir sonraki boş sütuna gider: önce `A`, sonra `B`.
- `1499.90m` bir `decimal` değer. Excel bu değeri gerçek sayı olarak alır.

## 3. Başka bir yere kaydetme

| İhtiyaç | Çağrı |
| :-- | :-- |
| Diskte dosya | `ExcelLabs.SaveFile(başlık, klasör, sayfaAdı, hücreler)` |
| Byte dizisi (web API, e-posta, veritabanı) | `byte[] bytes = ExcelLabs.ToBytes(sayfaAdı, hücreler);` |
| Herhangi bir stream (HTTP yanıtı, bulut depolama) | `ExcelLabs.SaveToStream(stream, sayfaAdı, hücreler);` |

```csharp
byte[] bytes = ExcelLabs.ToBytes("Ürünler", cells);

using (var stream = File.Create(Path.Combine(path, "ilk-stream.xlsx")))
{
    ExcelLabs.SaveToStream(stream, "Ürünler", cells);
}
```

`title` parametresi `.xlsx` uzantısı olmadan dosya adıdır. `/`, `\` ya da `..` içeremez. Kütüphane, klasörün dışına çıkan yolları reddeder.

## Sonraki adımlar

- [Hücreler ve Değerler](TR-Hucreler-ve-Degerler): sayı, tarih ve metin nasıl yazılır
- [Stil ve Düzen](TR-Stil-ve-Duzen): sayfayı rapora çevirme
- [Tablolar ve Çalışma Kitapları](TR-Tablolar-ve-Calisma-Kitaplari): bütün bir `List<T>` tek satırda
