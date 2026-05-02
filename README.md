# 📄 MAPEG PDF Reader

MAPEG (Maden ve Petrol İşleri Genel Müdürlüğü) tarafından düzenlenen PDF belgelerini otomatik ayrıştıran, tablolayan ve takip eden Python tabanlı masaüstü uygulamasıdır.

Maden ruhsat sahalarına ait kurum yazışmaları, faaliyet raporları ve izin belgelerinden; ruhsat sahibi, sicil/erişim numarası, il/ilçe, tarih, konu, sayı gibi alanları otomatik olarak çıkarır; yapılandırılmış formatta listeler ve takvim, istatistik, hatırlatma görünümleriyle takibini sağlar.

## 🎯 Ne İşe Yarar?

Maden danışmanlık ofislerinde MAPEG'den gelen onlarca PDF belgesi her gün manuel olarak okunup Excel'e işlenir. Bu işlem hem zaman alır hem de hata riski taşır.

Bu araç, aynı süreci **otomatik** yürütür:

- PDF dosyalarını sürükle-bırak ile sisteme yükler
- İçerikteki tabloları ve serbest metni birlikte ayrıştırır
- 12 farklı alanı tanımlayıp yapılandırır
- Bitim tarihlerini izler, kritik tarihler için renkli uyarı verir
- Tüm kayıtları yerel JSON veritabanında saklar (internet bağımlılığı yoktur)

## ✨ Özellikler

### 📥 PDF İşleme
- PDF metin ve tablo ayrıştırma (`pdfplumber` motoru)
- Birden çok sayfa, birden çok belge desteği
- Sürükle-bırak ile toplu yükleme
- Akıllı alan çıkarımı: ruhsat sahibi, sicil no, erişim no, il/ilçe, tarih, konu, sayı, bitim tarihi
- Tablo hücresi → değer eşleştirme + regex tabanlı yedek (fallback) çıkarım

### 📊 Görselleştirme
- **Tablo görünümü:** Sıralanabilir, filtrelenebilir, satır içi düzenlenebilir
- **Takvim görünümü:** Aylık takvim üzerinde bitim tarihlerinin işaretlenmesi
  - Kritik (≤7 gün) — kırmızı
  - Yaklaşan (8–15 gün) — sarı
  - Normal — mavi
  - Tamamlandı — yeşil
- **İstatistik penceresi:** Çubuk grafik (aylık dağılım) + Pasta grafik (durum / il dağılımı)

### 🎨 Arayüz
- Açık / koyu tema desteği
- Masaüstü widget modu (her zaman üstte mini görünüm)
- Türkçe arayüz, MAPEG terminolojisine uygun
- Klavye kısayolları (Enter, Esc, Del)

### 💾 Veri Yönetimi
- Yerel JSON kalıcı saklama (`kayitlar.json`)
- Excel (.xlsx) ve CSV dışa aktarım
- Satır bazında düzenleme, durum atama, not ekleme
- Toplu sil / toplu durum güncelleme

## 🚀 Kurulum

### Yöntem 1 — EXE olarak (Önerilen)

```bash
git clone https://github.com/mertberk1/mapeg-pdf-reader.git
cd mapeg-pdf-reader
KURULUM_VE_BUILD.bat
```

`MAPEG_PDF_Reader.exe` dosyası `dist/` klasöründe oluşur. Bu dosyayı çift tıklayarak Python yüklü olmasa bile çalıştırabilirsiniz.

### Yöntem 2 — Python ile

```bash
git clone https://github.com/mertberk1/mapeg-pdf-reader.git
cd mapeg-pdf-reader
pip install -r requirements.txt
python main.py
```

## 📋 Sistem Gereksinimleri

- **Python:** 3.8+
- **İşletim Sistemi:** Windows (test edildi), macOS / Linux (Tkinter destekli sistemlerde çalışır)
- **Bellek:** Minimum 200 MB
- **Disk:** ~50 MB (uygulamada) + kayıt veritabanı

## 📖 Kullanım

### 1. PDF Yükleme

Uygulamayı açın → **PDF dosyalarını ana pencereye sürükleyip bırakın** veya **Dosya → Aç** menüsünü kullanın.

### 2. Otomatik Ayrıştırma

Sistem her PDF için aşağıdaki alanları otomatik çıkarır:

| Alan | Açıklama |
|---|---|
| Ruhsat Sahibi | Tüzel kişi unvanı |
| Sicil No | MAPEG sicil numarası |
| Erişim No | MAPEG erişim numarası |
| İl / İlçe | Ruhsat sahasının coğrafi konumu |
| Tarih | Belge tarihi |
| Konu | Belgenin konu satırı |
| Sayı | MAPEG sayı numarası |

### 3. Bitim Tarihi Atama

Süresi sınırlı belgeler (izin yenileme, başvuru süresi, vb.) için **bitim tarihi** atayabilirsiniz. Sistem otomatik olarak:

- 7 gün kalanları **kırmızı** olarak gösterir
- 8–15 gün kalanları **sarı** olarak gösterir
- Süresi geçenleri **kırmızı zemin** üzerinde uyarır

### 4. Takvim ve İstatistik

Üst menüden **Takvim** veya **İstatistik** sekmelerine geçerek toplu görünüm alın.

## 🛠 Teknik Detaylar

### Mimari

```
main.py
├── PDF Ayrıştırıcı       (pdfplumber + PyMuPDF)
├── Alan Çıkarıcı         (regex + tablo eşleştirme)
├── Veri Modeli           (JSON kalıcı saklama)
├── Tablo Görünümü        (ttk.Treeview + özel hücre boyama)
├── Takvim Görünümü       (CalendarWindow)
├── İstatistik Penceresi  (StatsWindow + Canvas-based grafikler)
├── Düzenleme Diyaloğu    (EditDialog)
└── Masaüstü Widget       (DesktopWidget — her zaman üstte mini görünüm)
```

### Kullanılan Kütüphaneler

| Paket | Amaç |
|---|---|
| `tkinter` | Yerel Python GUI (ek kurulum yok) |
| `pdfplumber` | PDF metin ve tablo ayrıştırma |
| `PyMuPDF` (fitz) | Ek PDF render desteği |
| `Pillow` | Görsel ve logo desteği (opsiyonel) |
| `tkinterdnd2` | Sürükle-bırak desteği (opsiyonel) |
| `openpyxl` | Excel dışa aktarım |

### Ayrıştırma Algoritması

1. **Tablo öncelikli:** Önce PDF'deki tablo hücreleri taranır, etiket → değer eşleştirmesi yapılır
2. **Regex yedek:** Tablo bulunamazsa serbest metin üzerinde regex desenler aranır
3. **Çoklu format desteği:** Tarih için `DD.MM.YYYY`, `DD/MM/YYYY`, `YYYY-MM-DD` formatlarının hepsi tanınır
4. **Akıllı temizlik:** Sayı alanından gereksiz tarih kuyrukları, format karakterleri otomatik atılır

## 📁 Dosya Yapısı

```
mapeg-pdf-reader/
├── main.py                # Ana uygulama (~2200 satır)
├── requirements.txt       # Python paket bağımlılıkları
├── KURULUM_VE_BUILD.bat   # Tek tıkla kurulum + .exe oluşturucu
├── README.md              # Bu dosya
└── LICENSE                # MIT lisansı
```

## 🧪 Geliştirme Süreci

Bu araç, bir maden danışmanlık firmasında çalışırken gerçek bir iş yükü problemine çözüm olarak geliştirilmiştir. MAPEG'den gelen PDF yazışmalarının manuel okunup Excel'e işlenmesi sürecini otomatikleştirmek üzere tasarlanmıştır. Yapay zekâ destekli geliştirme süreci kullanılarak; PDF ayrıştırma motoru, takvim/istatistik görselleştirme ve takip otomasyonu tek bir masaüstü uygulamasında birleştirilmiştir.

## 📄 Lisans

Bu proje [MIT lisansı](LICENSE) altında yayınlanmıştır.

## 👤 Geliştirici

**Mert Berk**

GitHub: [@mertberk1](https://github.com/mertberk1)

## 🤝 Katkıda Bulunma

Pull request'ler memnuniyetle karşılanır. Büyük değişiklikler için önce bir issue açarak ne değiştirmek istediğinizi belirtmenizi rica ederim.
