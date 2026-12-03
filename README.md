# Tarama → Düzenlenebilir Excel / Word

Tarayıcıdan çıkan **PDF veya resim** (JPG, PNG, TIFF) dosyalarını, sayfa düzenini
koruyarak düzenlenebilir **Excel (.xlsx)** ve **Word (.docx)** dosyalarına çeviren,
pencereli (tkinter) bir Python aracıdır. Uzun tabloları elle yeniden yazmayı ortadan
kaldırmak için yapılmıştır.

## Özellikler

- PDF (dijital veya taranmış), JPG, PNG, TIFF (çok sayfalı dahil) girdisi; birden fazla dosya birden
- Eğik taramayı otomatik düzeltme (±3°)
- Tesseract OCR (Türkçe + İngilizce); dijital PDF'te metin katmanını kullanma
- Çizgili tabloları ve **birleşik hücreleri** algılama; çizgisiz sütunlu listeleri tahmin etme
- **Excel:** sayfa başına bir sayfa; sütun genişliği, satır yüksekliği, kenarlık, hizalama ve punto korunur
- **Hücre içi listeleri satırlara açma:** her kişi/madde ayrı satırda; ayrıca `Liste` sayfası
  (`Kurul / Liste | No | Adı Soyadı`)
- **Word:** gerçek Word tablosu, sayfa boyutu, kenar boşlukları, hizalama, girinti ve boşluklar
- İsteğe bağlı: sayıları gerçek sayıya çevirme (`1.234,56`), düz metin (.txt) çıktısı

## Kurulum

1. [Python 3.10+](https://www.python.org/downloads/) kurun.
2. [Tesseract-OCR](https://github.com/UB-Mannheim/tesseract/wiki) kurun.
   Kurulumda **"Additional language data"** altında **Turkish** seçeneğini işaretleyin.
   (Aksi halde ç, ğ, ı, ö, ş, ü bozuk okunur.)
3. Kütüphaneleri kurun:

```bash
python -m venv .venv
.venv\Scripts\activate        # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
```

## Kullanım

Pencereli:

```bash
python main.py
```

Dosya ekleyin → seçenekleri ayarlayın → **Dönüştür**. Çıktılar, çıktı klasörü boşsa
kaynak dosyanın yanına `<dosya>_duzenlenebilir.xlsx` / `.docx` olarak yazılır.

Komut satırı:

```bash
python main.py evrak.pdf tarama.jpg
```

## Çıktı

| Dosya | İçerik |
|-------|--------|
| `*_duzenlenebilir.xlsx` | `Liste` sayfası (kişi başına satır) + her sayfa için düzen sayfası |
| `*_duzenlenebilir.docx` | Orijinal düzene yakın, düzenlenebilir Word belgesi |
| `*_duzenlenebilir.txt` | (isteğe bağlı) düz metin |

## Sınırlamalar

- **OCR %100 doğru değildir.** İsim, tutar, tarih, TC kimlik gibi alanları mutlaka orijinalle karşılaştırın.
  Günlükte sayfa başına OCR güven yüzdesi görünür; %70'in altı düşük kaliteye işarettir.
- En iyi sonuç için 300 dpi ve üzeri, düz ve temiz tarama kullanın.
- Kalın/italik ve orijinal yazı tipi tanınmaz; yazı tipi arayüzden seçilir.
- Yan yana duran iki ayrı tablo Excel'de alt alta dizilir.
- Fotoğrafla çekilmiş, buruşuk veya çok eğik belgelerde sonuç zayıflar.

## Gizlilik / KVKK

Program tamamen yerel çalışır, dosyalar internete gönderilmez. İşlediğiniz evraklar
kişisel veri içerebilir; bunları (ve çıktılarını) **repoya yüklemeyin**. `.gitignore`
bu dosya türlerini varsayılan olarak dışarıda bırakır.

## Sorun giderme

| Hata | Çözüm |
|------|-------|
| `Tesseract-OCR bulunamadı` | Tesseract'ı kurun veya PATH'e ekleyin |
| `Türkçe dil verisi yok` uyarısı | Tesseract'ı yeniden kurup **Turkish** dilini seçin |
| `Eksik kütüphane` | `pip install -r requirements.txt` |
| Çıktıda hata/kayma | Günlüğü ve örnek sayfayı (kişisel veriler kapatılmış) Issue olarak açın |