# MAGLY STOK – Kullanım

## Başlatma
1. `BASLAT.bat` dosyasına çift tıklayın. Siyah bir pencere açılır ve program tarayıcıda açılır (http://localhost:8780).
2. Siyah pencere açık kaldığı sürece program çalışır. Pencereyi kapatırsanız program da kapanır.
3. **İlk açılışta** program Masaüstündeki iki Excel'i kendisi okur:
   - `Yeni Microsoft Excel Çalışma Sayfası.xlsx` → 12 haneli kod listesi
   - `magly plan v28 GÜNCEL STOK.xlsx` → ürün ağacı (BOM), makineler, fason firmaları, fasoncu açılış bakiyeleri
4. Ek kurulum gerekmez, yalnızca Python 3 yeterli. Veriler `veriler/magly_stok.db` dosyasında durur. Program her gün `veriler/yedek/` klasörüne kendiliğinden yedek alır (son 30 gün saklanır).

## Fabrikadaki bütün bilgisayarlarda, telefonlarda ve tabletlerde kullanma

Program **yalnızca bir bilgisayarda** çalışır (sunucu). Diğer bilgisayarlar, telefonlar ve tabletler tarayıcıdan ona bağlanır. Herkes aynı veriyi görür, herkesin kaydı aynı yere ve aynı Excel'e düşer.

**Diğer bilgisayarlara programı kopyalamayın.** Her kopya kendi ayrı veritabanını açar. Kayıtlar dağılır ve stoklar tutmaz.

### 1. Sunucu bilgisayarı seçin
- Fabrikada **sürekli açık duran, kabloyla ağa bağlı** bir masaüstü bilgisayar seçin. Dizüstü ya da Wi-Fi'lı bir bilgisayar iyi seçim değildir: kapanır, uyur ya da adresi değişir.
- `magly-stok` klasörünü **`veriler` klasörüyle birlikte** o bilgisayara kopyalayın. Şimdiye kadarki kayıtlar `veriler` klasöründe. Kopyalamadan önce eski bilgisayarda programı kapatın. Python 3 yüklü olmalı.

### 2. Bir kez kurulum
`SUNUCU_KUR.bat` dosyasına **sağ tıklayın → "Yönetici olarak çalıştır"**. Bu dosya üç şey yapar:
1. Windows güvenlik duvarında 8780 portunu açar. Böylece diğer bilgisayarlar bağlanabilir.
2. Bilgisayar açılıp oturum açıldığında program kendiliğinden başlar (küçültülmüş siyah pencere).
3. Prize takılıyken bilgisayarın uyku moduna geçmesini kapatır.

En sonda bu bilgisayarın adresini yazar, örneğin `http://192.168.1.50:8780`. Ağ ayarı **"Özel" (Private)** olmalıdır: Ayarlar → Ağ ve İnternet → ağın özellikleri.

### 3. Adres sabit kalsın
Modem ya da bilgi işlem, sunucu bilgisayara **sabit IP** vermelidir ("DHCP rezervasyonu"). Yoksa modem yeniden başlayınca adres değişebilir ve kısayollar çalışmaz. Bilgisayar adıyla da girilebilir, örneğin `http://BILGISAYARADI:8780`. Bu, ağların çoğunda çalışır.

### 4. Diğer bilgisayarlarda, telefonda ve tablette
- Chrome ya da Edge'de sunucunun adresini açın (aynı ağda olmalı).
- Bilgisayarda: ana sayfanın altındaki **"🖥️ Bu bilgisayarın masaüstüne kısayol indir"** düğmesine basın. İnen **MAGLY STOK** dosyasını masaüstüne sürükleyin. Bundan sonra çift tıklamak yeterli.
- Telefonda ve tablette: tarayıcı menüsünden **"Ana ekrana ekle"**yi seçin.
- İlk açılışta herkes kendi adını seçer. Kayıtlarda o isim görünür.
- Sunucu bilgisayar kapanırsa kimse bağlanamaz.

### Kayıt Excel'ine diğer bilgisayarlardan ulaşmak
- En kolayı: ana sayfadaki **"⭳ Tüm kayıtları Excel olarak indir"** düğmesi. O anki en güncel hâli iner.
- Ya da sunucu bilgisayarda `magly-stok` klasörünü ağda **yalnızca okuma** izniyle paylaşın. Dosyayı açık bırakmayın; açıkken güncellenmez.

## İlk iş: açılış stoğu (Sayım)
Excel'deki STOK sayfasındaki miktarların çoğu "4321" gibi deneme değerleriydi. Bu yüzden program depo stoklarını **sıfırdan** başlatır.
1. **Sayım** ekranında depoyu seçin (ör. Hammadde Depo).
2. Sayılan miktarları yazın **ya da** "⭳ Excel şablonu"nu indirin, *Sayılan* sütununu doldurun ve "⭱ Excel'den yükle" ile geri yükleyin.
3. Kaydedin. Program, sistemdeki miktarla aradaki farkı düzeltme hareketi olarak yazar.
4. Bunu 7 deponun her biri için yapın.

## Sıfırdan başlama ve fason açılışı
Ayarlar → yönetici girişi → **🧹 Sıfırlama / yeni başlangıç** kartı. Her düğme önce yedek alır (`veriler\yedek`) ve onay için kutuya **SIFIRLA** yazdırır.
- **🤝 Fasonda bekleyenleri sıfırla:** bütün fasoncular 0 olur, fason takibi baştan başlar. Geçmiş kayıtlar silinmez.
- **🏬 Depo stoklarını sıfırla:** bütün depolar 0 olur. Geçmiş kayıtlar silinmez.
- **🧨 TAM SIFIRLAMA:** bütün hareket kayıtları (deneme kayıtları dahil) silinir. Kalemler, ürün ağacı, firmalar, makineler ve kullanıcılar kalır. Belge numaraları kaldığı yerden devam eder, eski kâğıt formlarla karışmaz.

Sıra:
1. Tam sıfırlama.
2. **Sayım** ekranından her deponun stoğunu girin (yukarıdaki bölüm).
3. **Fason Durumu → 🧾 Açılış bakiyesi gir:** fasoncularda şu an bekleyenleri girin.
   - Tek tek: fasoncuyu seçin, ürünleri ve adetleri yazın. Gönderim tarihini ve form no'yu biliyorsanız yazın.
   - Toplu: "⭳ Boş şablonu indir", her satıra fasoncu + ürün + adet (+ tarih, form no) yazın, "⭱ Doldurulmuş şablonu yükle". Önce özet gösterilir, onaylayınca kaydedilir. Tek hatalı satır varsa hiçbir şey kaydedilmez.
   - Açılış bakiyesi depodan bir şey düşmez.
4. Bundan sonra her gönderim **Fasona Gönder**, her dönüş **Fasondan Teslim Al** ile girilir.

Fason takibinin mantığı:
- Gelen ürün, o fasoncudaki **en eski** bakiyeden düşülür. Tarihi bilinmeyen açılış bakiyesi en eski sayılır ve önce o kapanır.
- Fasoncu sayfasında her ürün için giden, gelen, fire, firmada kalan ve kaç gündür beklediği görünür. Açık formlar listesi gönderim tarihi ve gün sayısıyla gelir. 30 günü geçen kırmızı görünür.
- Fasoncunun kırdığı ya da kaybettiği ve artık gelmeyecek adet, teslim alırken "Fire / eksik" sütununa yazılır.
- Fasoncuda sayım yapıldıysa: fasoncu sayfasında "🧮 Firmada sayım / düzeltme".

## Depolar
| Kod | Depo | Ne durur |
|---|---|---|
| KRN | Hammadde Karantina | Yeni gelen granül (kalite onayı bekleyen) |
| HMD | Hammadde Depo | Onaylı hammadde, mıknatıs, ambalaj |
| ENJ | Enjeksiyon Depo | Enjeksiyondan çıkan kapak, gövde, lego, boru |
| FSN | Fason Depo | Fasona gidecek parçalar |
| MNT | Montaj Depo | Fasondan dönen, ultrasoniğe girmemiş mıknatıslı parça |
| SPP | Sonik / Paketleme Proses | Ultrasonikli parça, poşetli setler |
| MMD | Mamul Depo | Kutulanmış mamul |

Fasoncular da birer "konum" gibi izlenir: hangi fasoncuda ne kadar parça olduğu her an görünür.

## Akış
```
Mal Girişi ─► KRN ─(Transfer: kalite onayı)─► HMD
HMD ─(Enjeksiyon: granül düşer)─► ENJ ─(Transfer)─► FSN
FSN ─(Fasona Gönder: kapak + gövde + mıknatıs düşer)─► FASONCU
FASONCU ─(Fasondan Teslim Al)─► MNT ─(Ultrasonik)─► SPP ─(Paketleme)─► MMD ─(Mal Çıkışı: sevkiyat)
```

## Ekranlar
| Ekran | Ne yapar |
|---|---|
| 📥 Mal Girişi | Satınalma, iade ya da diğer giriş. Granül seçilince depo kendiliğinden **Karantina** olur. |
| 📤 Mal Çıkışı | Satış/sevkiyat, fire/hurda, numune. Depoda kalacak miktarı gösterir. |
| 🔁 Depo Transferi | Depolar arası taşıma. Sık kullanılan geçişler tek tuşla seçilir (ör. Karantina → Hammadde). |
| 🏭 Enjeksiyon | Makine, vardiya, parça, sağlam/fire adedi. **Aynı kalıptan çıkan gövde de** stoğa girer. Hammadde ürün ağacından hesaplanıp HMD'den düşülür. Makinede son üretilen parçalar düğme olarak gelir. |
| 🚚 Fasona Gönder | Fasoncu seçilir, ürün (ör. KARE KIRMIZI) ve takım adedi yazılır. Kapak, gövde (FSN) ve mıknatıs (HMD) otomatik düşer. Form yazdırılabilir. AHŞAP TOP gibi mıknatıssız fason işleri de gönderilebilir. |
| 📦 Fasondan Teslim Al | Fasoncu seçince firmada bekleyen ürünler listelenir. Gelen adet yazılır ya da "Tamamı"na basılır. Kırılan veya kaybolan adetler "Fire / eksik" alanına yazılır. |
| 🔊 Ultrasonik | Mıknatıslı parça MNT'den düşer, ultrasonikli parça SPP'ye girer. |
| 🎁 Paketleme | Mamul, poşetli set ya da montajlı teker. Ürün ağacındaki tüm malzemeler listelenir. Gerekirse miktar ve depo satırda değiştirilir. |
| 📊 Stok Durumu | Her kalemin hangi depoda ne kadar olduğunu gösterir. Arama, grup ve depo süzgeci, eksi stoklar ve Excel'e aktarma vardır. Kaleme tıklayınca **tüm hareket geçmişi** (kim, ne zaman, nereden nereye) açılır. |
| 🤝 Fason Durumu | Hangi fasoncuda ne kadar ürün var, en eski açık gönderinin kaç gündür beklediği ve açık formlar. Ürün bazında "bu ürün kimlerde" tablosu da burada. |
| 🧾 Hareketler | Tüm kayıtlar. Tarih, işlem, kullanıcı ve serbest arama süzgeci vardır. Kayıtlar yazdırılabilir, iptal edilebilir ve Excel'e aktarılabilir. |
| 🧮 Sayım | Depo ya da fasoncu sayımı. Aradaki fark otomatik düzeltilir. |
| ⚙️ Ayarlar | Kullanıcı, fasoncu/tedarikçi/müşteri, makine ve depo tanımları, Excel'den güncelleme ve şifre. **İlk şifre: 1234** |

## Kayıt Excel'i (her kayıtta kendini yeniler)

Program açıkken her kayıt ve iptalden birkaç saniye sonra `MAGLY_STOK_KAYITLAR.xlsx` dosyası kendiliğinden yenilenir. Dosya `BASLAT.bat` ile aynı klasördedir. İçindeki sayfalar:

- **Üretim:** Enjeksiyon, ultrasonik ve paketleme kayıtları. Makine, vardiya, operatör, sağlam ve fire adedi, kaydı giren kişi ve saat.
- **Fason Hareketleri:** Fasona giden ve fasondan gelen her şey.
- **Tüm Hareketler:** Her kayıt, iptal edilenler dahil ("Durum" sütununda İPTAL yazar).
- **Stok, Fasonda Bekleyen, Açık Formlar:** O anki durum.

- Dosyayı açıp bakabilirsiniz. Ancak açıkken program onu güncelleyemez. Kapatınca kendisi güncellenir; kayıt kaybolmaz.
- İçine elle yazmayın. Bir sonraki kayıtta program dosyayı baştan yazar ve elle yazılanlar silinir.
- Her günün son hâli ayrıca `veriler/excel_arsiv/Kayitlar_YYYY-AA-GG.xlsx` olarak saklanır (son 120 gün).
- Telefondan da indirebilirsiniz: Ana sayfa → "Tüm kayıtları Excel olarak indir".

## Kurallar
- **Kim girdi:** Her cihaz ilk açılışta "Kim kullanıyor?" diye sorar. Her kayıtta kullanıcının adı ve kayıt saati saklanır.
- **Silme yok, iptal var:** Yanlış kayıt silinmez, iptal edilir. İptal edilen kayıt üstü çizili kalır ve stoğa etkisi geri alınır. Kendi bugünkü kaydını herkes iptal edebilir. Başkasının ya da eski günün kaydı için yönetici şifresi gerekir.
- **Eksi stok:** Program engellemez, kaydetmeden önce uyarır. Eksi stoklar Stok Durumu'nda "⚠ Yalnız eksi stoklar" ile bulunur ve sayımla düzeltilir.
- **Fason takibi:** Gelenler, firmanın en eski açık gönderisinden düşülür (ilk giren ilk çıkar). Böylece hangi formun açık kaldığı görünür.
- **Fason açılış bakiyesi:** Excel'deki "Fason Gidenler − Gelenler" farkından alındı. Excel'de eksi çıkan satırlar ve toplamı eksi olan birkaç firma veri hatası sayılıp alınmadı. Fasoncuya gidip sayın, sonra Fason Durumu → firma → "🧮 Firmada sayım / düzeltme" ile gerçek rakamı girin.

## Kod listesi ve ürün ağacı değişince (Tanım Excel'i)
Masaüstündeki iki büyük Excel yalnızca ilk açılışta okunur. Bundan sonra kod listesi ve ürün ağacı **programın kendi taslak dosyasıyla** yönetilir. Bu yüzden sunucu bilgisayarda o iki dosyanın bulunması gerekmez.

1. Ayarlar → yönetici girişi → **"⭳ Tanım Excel'ini indir"**. Programdaki her şey sade bir Excel olarak iner. Sayfaları: Açıklama, Kalemler, Ürün Ağacı, Makineler, Firmalar.
2. Excel'de düzeltin ya da yeni satır ekleyin. Grup, birim, depo ve Aktif sütunlarında açılır liste vardır.
3. **"⭱ Düzenlenmiş Excel'i yükle"** ile geri yükleyin. Önce otomatik yedek alınır. Dosyada tek bir hata bile varsa hiçbir şey değişmez ve hatalı satırlar listelenir.

- Satır silmek programdan silmez. Kullanılmayacak kaydın Aktif sütununa **H** yazın.
- Ürün Ağacı sayfasında en az bir satır varsa programdaki ürün ağacının tamamı bu sayfayla değiştirilir.
- Stok miktarları bu dosyada yoktur. Onlar Sayım ekranından girilir.

Eski yöntem de duruyor: Ayarlar → "Excel'den güncelle" büyük MRP dosyasını yeniden okur.
