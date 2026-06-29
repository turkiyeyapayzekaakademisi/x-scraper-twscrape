# X (Twitter) Scraper Analizi: `twscrape`

`twscrape`, X'in resmi paid API'si yerine **GraphQL ve Arama API** uç noktalarını simüle ederek veri çeken, gelişmiş bir açık kaynaklı Python kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **AKTİF (Çok Yüksek)** |
| **Son Güncelleme** | v0.19.0 (16 Haziran 2026) |
| **Geliştirici / Kaynak** | [vladkens/twscrape](https://github.com/vladkens/twscrape) |
| **Çalışma Yöntemi** | Hesap Havuzu (Account Pool) ve Cookie/Kimlik Doğrulama |
| **Çalışma Modu** | Asenkron (`asyncio` / `httpx`) |
| **Lisans & Maliyet** | **Ücretsiz (Açık Kaynak)** (Ekstra hesap/proxy maliyetleri hariç) |

---

## 🛠️ Çalışma Prensibi

`twscrape`, X platformunun resmi API'si yerine tarayıcıların ve resmi X web uygulamasının kullandığı dahili **GraphQL** ve **Search** API isteklerini taklit eder. 

1. **Hesap Havuzu Yönetimi:** Kütüphane, verdiğiniz X hesap bilgilerini veya oturum çerezlerini (cookies) yerel bir SQLite veritabanında (`accounts.db`) saklar.
2. **Rate Limit Rotasyonu:** Bir hesap rate limit (istek sınırı) aldığında, kütüphane otomatik olarak havuzdaki bir sonraki aktif hesaba geçer. Bu sayede kesintisiz veri toplanabilir.
3. **Fingerprinting (İz Takibi Engelleme):** `curl-cffi` kütüphanesi entegrasyonu sayesinde HTTP/2 TLS parmak izlerini tarayıcı gibi taklit eder ve X'in anti-bot sistemlerine yakalanma riskini minimize eder.

---

## 🚀 Yetenekler ve Kapsam

`twscrape` aşağıdaki okuma (read) işlemlerini başarıyla gerçekleştirebilir:

- [x] **Kullanıcı Detayları:** Kullanıcı adı veya kullanıcı ID'sine göre profil bilgilerini çekme.
- [x] **Takipçi / Takip Edilen Listesi:** Bir hesabın takip ettiği (`friends`) ve takipçisi (`followers`) olan tüm hesapları listeleme.
- [x] **Tweet Arama (Search):** X'in gelişmiş arama parametreleriyle (örneğin: `ChatGPT lang:tr`) tweet araması.
- [x] **Tweet Detayları:** Tek bir tweet ID'sine ait tüm detaylar (beğeni sayısı, yeniden paylaşım sayısı, izlenme sayısı vb.).
- [x] **Retweet Edenler:** Bir tweet'i retweet edenleri listeleme.
- [x] **Excel Çıktısı (Raporlama):** Toplanan tüm verilerin farklı sekmeler halinde profesyonelce Excel formatında kaydedilmesi.

❌ **Yapamadıkları (Sınırları):**
- Tweet gönderme, DM atma, profil güncelleme gibi **yazma (write)** işlemlerini desteklemez (Sadece okuma odaklıdır).
- X'in getirdiği kısıtlamalar nedeniyle beğenenler (favoriters) listesi son sürümlerde devre dışı bırakılmıştır.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme

Gerekli tüm paketleri yüklemek için proje dizininde şu komutu çalıştırın:
```bash
pip install -r twscrape/requirements.txt
```

### 2. Hesap ve Çerez (Cookie) Tanımlama

X API'yi simüle etmek için kütüphaneye en az bir adet geçerli hesap eklemelisiniz:

1. Tarayıcınızda `x.com` adresine gidin ve giriş yapın.
2. Geliştirici Araçlarını açın (F12) -> **Uygulama (Application)** sekmesi -> **Çerezler (Cookies)** bölümüne girin.
3. Buradaki `auth_token` ve `ct0` değerlerini kopyalayın.
4. Terminalden şu komutla hesabı ekleyin:

```bash
# Çerez ile hesap ekleme:
twscrape add_cookie <kullanici_adi> "auth_token=KOPYALANAN_AUTH_TOKEN; ct0=KOPYALANAN_CT0"

# Hesapları login durumuna getir
twscrape login_accounts
```

### 3. Test Scriptini Çalıştırma

Projede bulunan [example.py](example.py) scripti tüm yetenekleri test eder ve verileri Excel'e kaydeder:
```bash
python twscrape/example.py
```

Bu script çalıştırıldığında başarılı olursa şu çıktıyı üretecektir:
* `twscrape/twscrape_results.xlsx` adında 5 farklı sekmeden oluşan bir Excel dosyası.
  * **Sekme 1:** `Profil Detayları` (Kullanıcı metrikleri ve biyografisi)
  * **Sekme 2:** `Takipçiler` (Hedef hesabın takipçi listesi)
  * **Sekme 3:** `Takip Edilenler` (Hedef hesabın takip ettiği kişiler)
  * **Sekme 4:** `Tweet Arama Sonuçları` (İçerik, tarih, beğeni, retweet vb.)
  * **Sekme 5:** `Tweet Detay ve Etkileşimler` (Belirli bir tweetin analizi)
