# Kâr Merkezi Kârlılık Raporu

🇬🇧 [English](README.md) · 🇹🇷 **Türkçe**

ERP'den (SAP) alınan muhasebe hareketlerini Excel ile yükleyip **kâr merkezi bazında kârlılık (P&L) raporuna** dönüştüren web uygulaması. Veriler periyot bazında versiyonlanır. Yöneticiler yalnızca sorumlu oldukları kâr merkezlerini görür. Her rakamın arkasındaki muhasebe kaydına tek tıkla inilebilir.

![ASP.NET](https://img.shields.io/badge/ASP.NET%20Web%20Forms-512BD4?logo=dotnet&logoColor=white)
![C#](https://img.shields.io/badge/C%23-239120?logo=csharp&logoColor=white)
![SQL Server](https://img.shields.io/badge/SQL%20Server-CC2927?logo=microsoftsqlserver&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?logo=javascript&logoColor=black)
![AG Grid](https://img.shields.io/badge/AG%20Grid-Community-0f5bb5)
![SheetJS](https://img.shields.io/badge/SheetJS-Excel-217346)

> **Not:** Bu repo, kurumsal bir müşteri için geliştirilen bir çalışmanın **anonimleştirilmiş** sürümüdür. Şirket, kişi, kâr merkezi ve tutar bilgileri kaldırılmış; hesap eşleştirmeleri örnek değerlerle değiştirilmiştir. Demodaki tüm veriler sentetiktir.

**🔗 Canlı demo** (veritabanı gerektirmez, sentetik veriyle çalışır):
- [Görüntüleme sayfası](https://mertakg.github.io/profit-center-pnl-report/demo/): raporu inceleyin, ana hesapları açın, bir hücreye tıklayıp hareket detayına inin.
- [Veri yükleme sayfası](https://mertakg.github.io/profit-center-pnl-report/demo/veri-yukleme.html): [örnek Excel'i](https://mertakg.github.io/profit-center-pnl-report/demo/ornek-hareketler.xlsx) indirip **Excel İçe Aktar** ile yükleyin. Aynı periyodu tekrar yüklediğinizde versiyonun arttığını, *Final* işaretlediğinizde periyodun kilitlendiğini görebilirsiniz. Yüklenen veriler yalnızca tarayıcı sekmesinde tutulur.

![Özet rapor](docs/ozet-rapor.png)

## Problem

<!-- TODO (Mert): Önceki durumu ve kazanımı kendi rakamlarınla yaz. Örn:
     "Finans ekibi her ay N kâr merkezinin raporunu Excel'de elle birleştiriyordu (~X saat).
      Artık yükleme birkaç dakika sürüyor ve M yönetici raporu kendisi görüntülüyor." -->

Çok sayıda kâr merkezi (şube, tesis, işletme) olan şirketlerde aylık kârlılık raporu genellikle şöyle hazırlanır: ERP'den hareket dökümü alınır, Excel'de pivotlanır, ana hesaplara elle gruplanır ve her yöneticiye ayrı dosya olarak gönderilir. Bu süreçte:

- Her ay aynı manuel işler tekrarlanıyor, gruplama hatalarına açık bir süreç işliyor.
- Bir periyodun verisi düzeltilip yeniden gönderildiğinde hangi sürümün güncel olduğu belli olmuyor.
- Yöneticiler rakamın arkasındaki kaydı göremediği için her soru finans ekibine dönüyor.
- Dosyalar e-postayla dolaştığı için kimin hangi kâr merkezini görebileceği kontrol edilemiyor.

## Çözüm

İki sayfadan oluşan bir yapı:

| Sayfa | Kim kullanır? | Ne yapar? |
|---|---|---|
| **Veri Yükleme** (`KarlilikRaporu_VeriYukleme.aspx`) | Finans / raporlama ekibi | Excel'i içe alır, periyot seçtirir, veritabanına yazar, versiyonlar, isteğe bağlı olarak periyodu *Final* olarak kilitler. Raporun tamamını görür. |
| **Görüntüleme** (`KarlilikRaporu_Goruntuleme.aspx`) | Kâr merkezi sorumluları ve yöneticileri | Salt okunur. Kullanıcı yalnızca sorumlu ya da yönetici olarak tanımlı olduğu kâr merkezlerini görür. |

![Detaylı rapor ve hareket detayı](docs/detayli-rapor.png)

![Excel içe aktarma](docs/veri-yukleme.png)

## Nasıl Çalışır?

```mermaid
flowchart LR
    A[SAP hareket dökümü<br/>Excel] -->|tarayıcıda okunur<br/>SheetJS| B[Veri Yükleme sayfası]
    B -->|hesap kodu → ana hesap<br/>eşleştirmesi| B
    B -->|JSON POST| C[(SQL Server)]
    C -->|tek transaction:<br/>periyodu sil + toplu ekle<br/>+ versiyon +1| C
    C -->|yetkiye göre<br/>sunucuda filtrelenir| D[Görüntüleme sayfası]
    D --> E[AG Grid pivot<br/>ana hesap / alt hesap]
    E -->|hücreye tıkla| F[Hareket detayı]
    E --> G[Excel'e aktar]
```

### Rapor yapısı

| Satır | Kaynak |
|---|---|
| a) Normalize Birim Sayısı | Excel'in 2. sayfası: kâr merkezinin o periyottaki hacmi (birim sayısı) |
| b) Toplam Ciro | Ana hesap (600'lü hesaplar) |
| c) Hammadde Maliyeti | Ana hesap |
| d) Personel Maliyeti | Ana hesap |
| e) Diğer Giderler | Ana hesap |
| f) Amortisman Giderleri | Ana hesap |
| **g) CONTRIBUTION** | **= b + c + d + e + f** |
| h) Toplam Ciro Primi | Ana hesap |
| i) Şüpheli Alacak Karşılığı | Ana hesap |
| **j) GROSS PROFIT** | **= g + h + i** |

Ana hesap satırları açılınca altındaki hesap kodları görünür. Herhangi bir hücreye tıklanınca o kalem, kâr merkezi ve periyoda ait muhasebe hareketleri alttaki detay tablosuna gelir.

### Öne çıkan iş kuralları

- **Hesap eşleştirmesi (öncelik sırası):** Her alt hesap kodu bir ana hesap grubuna bağlanır. Sırayla şunlara bakılır:
  1. Özel eşleştirme listesi: işletmenin bildirdiği istisnalar
  2. Alt hesap tanım tablosu
  3. Veritabanında kayıtlı değer
  4. Hesap kodu ön ekine göre kural (örn. `740.01*` → Hammadde)

  Özel liste her yüklemede ve her görüntülemede uygulanır. Böylece geçmişte yanlış gruba kaydedilmiş satırlar yeniden yükleme gerekmeden doğru gruplanır.
- **İşaret düzeltmesi:** ERP'de gelirler alacak (−), giderler borç (+) olarak gelir. Raporda okunabilirlik için tüm tutarlar −1 ile çarpılır (ciro pozitif, gider negatif). Birim sayısı satırı ve detay tablosundaki ham tutarlar bu dönüşümden etkilenmez. Hesaplanan satırlar ekranda görünen değerlerle hesaplanır, böylece formüller rapordan gözle doğrulanabilir.
- **İki pivot modu:**
  - Tek kâr merkezi ve birden fazla periyot seçilirse periyotlar kolon olur (trend görünümü).
  - Birden fazla kâr merkezi seçilirse tek periyot seçilebilir ve kâr merkezleri kolon olur (karşılaştırma görünümü).
- **Versiyonlama ve kilit:** Aynı periyot yeniden yüklendiğinde eski satırlar silinip yenileri eklenir ve versiyon numarası artar. Silme, toplu ekleme (`SqlBulkCopy`, 5.000'lik partiler) ve versiyon güncellemesi tek bir transaction içinde yapılır; hata olursa hiçbir şey yarım kalmaz. *Final* işaretlenen periyot kilitlenir ve bir daha veri yüklenemez.
- **Satır bazlı yetki (sunucuda):** Oturumdaki kullanıcı adı önce kullanıcı Id'sine çevrilir, sonra kâr merkezi sorumluları tablosunda *Sorumlu*, *1. Yönetici* veya *2. Yönetici* olarak geçtiği kâr merkezleri bulunur. Filtre SQL sorgusunda uygulanır, yetkisiz kâr merkezinin verisi tarayıcıya hiç gönderilmez. Kurulumu doğrulamak için `?action=yetki` teşhis ucu var.

### Çözülen ilginç bir hata: ondalık ayracı

İlk sürümde bazı tutarlar veritabanına **100 kat büyük** kaydediliyordu. Sebep şuydu: sayı önce sunucunun Türkçe kültürüyle metne çevriliyordu (`16382.07` → `"16382,07"`). Ardından InvariantCulture ile tekrar sayıya çevriliyordu, bu sırada virgül binlik ayracı sayılıyordu (`1638207`). Karışık işaretli satırlarda bu yüzden toplamın yönü bile değişebiliyordu. Çözümde sayısal değerler metne hiç çevrilmeden dönüştürülüyor. Değer gerçekten metin olarak geldiğinde de hem `1234.56` hem `1.234,56` biçimi doğru okunuyor (bkz. `DCell()`).

## Teknolojiler

- **Sunucu:** ASP.NET Web Forms (tek dosya `.aspx`, sayfa içi C#), ADO.NET, `SqlBulkCopy`, parametreli sorgular
- **Veritabanı:** Microsoft SQL Server
- **İstemci:** Vanilla JavaScript, [AG Grid Community](https://www.ag-grid.com/) (pivot ve detay tabloları), [SheetJS](https://sheetjs.com/) (Excel okuma ve yazma)
- Uçlar `?action=load | isletmeler | import | yetki` sorgu parametreleriyle aynı sayfadan JSON döner; ScriptManager/WebMethod gerekmez.

## Dosya Yapısı

| Yol | İçerik |
|---|---|
| `src/KarlilikRaporu_VeriYukleme.aspx` | Yönetici sayfası: Excel içe aktarma, versiyonlama, rapor |
| `src/KarlilikRaporu_Goruntuleme.aspx` | Salt okunur, yetkiye göre filtreli rapor sayfası |
| `src/web.config.example` | Bağlantı cümlesi ve istek boyutu ayarları örneği |
| `sql/schema.sql` | Tablo tanımları |
| `demo/index.html` | Görüntüleme sayfasının veritabanı olmadan çalışan demosu |
| `demo/veri-yukleme.html` | Veri yükleme sayfasının demosu (içe aktarma tarayıcı belleğinde çalışır) |
| `demo/mock-data.js` | Sunucu uçlarını (`load`, `isletmeler`, `import`) sentetik veriyle taklit eden script |
| `demo/ornek-hareketler.xlsx` | İçe aktarma için beklenen Excel formatına örnek |

## Kurulum

1. `sql/schema.sql` ile tabloları oluşturun. Rapor tabloları ilk içe aktarmada otomatik olarak da oluşturulur.
2. `src/web.config.example` içindeki `KarlilikDb` bağlantı cümlesini ve istek boyutu ayarlarını uygulamanızın `web.config` dosyasına ekleyin.
3. İki `.aspx` dosyasını IIS'teki uygulama klasörüne kopyalayın.
4. Görüntüleme sayfası için `?action=yetki` adresini açarak kullanıcının ve yetkili kâr merkezlerinin doğru çözümlendiğini kontrol edin.
5. Veri yükleme sayfasından `demo/ornek-hareketler.xlsx` formatında bir dosya yükleyin.

**Beklenen Excel formatı:**
- 1. sayfa: `Hesap adı` (örn. `740.01.01.01 - Hammadde kullanımı`), `Profit Center (Kâr merkezi)`, `Tarih`, `Hareket metni`, `Fiş`, `Tutar`, `Deftere nakleden`
- 2. sayfa (`normalize`): `PROFITCENTER`, `BIRIMSAYISI`

## Bilinen Kısıtlar ve Geliştirme Fikirleri

- Veri yükleme sayfasının kendi içinde rol kontrolü yok. Erişimin IIS / portal katmanında kısıtlanması gerekiyor.
- Hesap eşleştirme listesi istemci kodunda duruyor. Bir tabloya taşınırsa finans ekibi kod değişikliği olmadan güncelleyebilir.
- İçe aktarılabilir periyot listesi sabit tanımlı. Bir periyot tablosundan beslenmesi daha doğru olur.
- Kütüphaneler CDN'den yükleniyor. İnternete kapalı ağlarda yerel kopyaya geçilmesi gerekir.

## Geliştirici

<!-- TODO (Mert): Rolünü netleştir. Örn: "Analiz, geliştirme, test ve canlıya alma" -->

**Mert Akgündüz** · [LinkedIn](https://www.linkedin.com/in/mert-akg%C3%BCnd%C3%BCz-350b02149/) · [GitHub](https://github.com/MertAkg)
