# MAGLY STOK

Fabrika için stok takip programı. Tarayıcıdan kullanılır: malzeme girişi, depo transferleri, enjeksiyon, fason gönderim ve dönüş, ultrasonik, paketleme, sevkiyat ve sayım.

- 7 depo (KRN, HMD, ENJ, FSN, MNT, SPP, MMD). Her fasoncu ayrı bir konum olarak izlenir.
- Fason takibi "ilk giren ilk çıkar" mantığıyla çalışır: açık formlar ve kaç gündür beklediği görünür.
- Her kayıtta kendini yenileyen kayıt Excel'i (`MAGLY_STOK_KAYITLAR.xlsx`), günlük yedek ve Excel arşivi tutulur.
- Bir bilgisayar sunucu olur. Fabrikadaki diğer bilgisayarlar, telefonlar ve tabletler tarayıcıdan bağlanır.

## Çalıştırma

Yalnızca **Python 3** gerekir. Ek paket yok, sadece standart kütüphane kullanılır.

```
BASLAT.bat          (Windows'ta çift tıklayın)
python baslat.py    (ya da komut satırından)
```

Program `http://localhost:8780` adresinde açılır. Fabrika ağında sunucu kurulumu için `SUNUCU_KUR.bat` dosyasını yönetici olarak çalıştırın.

**Yönetici şifresi:** yeni kurulumda `1234`. İlk açılışta Ayarlar'dan değiştirin.

## Klasörler

| Yol | İçerik |
|---|---|
| `stok/` | Sunucu (`server.py`), veritabanı (`db.py`), Excel okuma/yazma, ilk veri aktarımı |
| `web/` | Arayüz (HTML, CSS, JavaScript) |
| `KULLANIM.md` | Ayrıntılı kullanım rehberi |
| `MAGLY_STOK_TANITIM.html` | Tanıtım sayfası |

## Bu depoda olmayanlar

Gerçek şirket verisi ve şifreler `.gitignore` ile depodan çıkarılmıştır:

- `veriler/`: veritabanı (yönetici şifresi dahil), günlük yedekler, Excel arşivi
- `*.xlsx`: kayıt Excel'i, kod listesi, ürün ağacı ve firma tanımları

Program ilk açılışta bu klasörü kendisi oluşturur. Kod listesi ve ürün ağacı, Masaüstündeki şirket Excel'lerinden ya da Ayarlar'daki Tanım Excel'inden yüklenir.
