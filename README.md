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

## Hızlı kurulum (başka bilgisayarda)

Gerekenler: [Python 3.10+](https://www.python.org/downloads/) (kurulumda **"Add python.exe to PATH"** işaretli olsun) ve [Git](https://git-scm.com/downloads).

**Windows**

```bat
git clone https://github.com/NihatKaracengel/pdf-tablo-aktarici.git
cd pdf-tablo-aktarici
setup.bat
run.bat
```

`setup.bat` bir kez çalışır ve şunları yapar: sanal ortam (`.venv`) oluşturur, `requirements.txt`'i kurar,
Tesseract-OCR yoksa `winget` ile kurar, Türkçe + İngilizce dil verisini `tessdata/` klasörüne indirir.
Sonra programı `run.bat` (çift tıklama) ile açarsınız. İnternet bağlantısı yalnızca kurulumda gerekir.

**Linux / macOS**

```bash
git clone https://github.com/KULLANICI_ADIN/pdf-tablo-aktarici.git
cd pdf-tablo-aktarici
./setup.sh
./run.sh
```

Güncellemek için: `git pull` (kütüphaneler değiştiyse ardından `setup.bat` / `./setup.sh` tekrar).

### Elle kurulum

1. Python 3.10+ ve [Tesseract-OCR](https://github.com/UB-Mannheim/tesseract/wiki) kurun
   (kurulumda **Turkish** dil verisini işaretleyin).
2. ```bash
   python -m venv .venv
   .venv\Scripts\activate        # Linux/macOS: source .venv/bin/activate
   pip install -r requirements.txt
   python main.py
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
| `Tesseract-OCR bulunamadı` | `setup.bat` çalıştırın veya Tesseract'ı elle kurun |
| `Türkçe dil verisi yok` uyarısı | Tesseract'ı yeniden kurup **Turkish** dilini seçin |
| `Eksik kütüphane` | `pip install -r requirements.txt` |
| Çıktıda hata/kayma | Günlüğü ve örnek sayfayı (kişisel veriler kapatılmış) Issue olarak açın |
