# PDF Tablo Aktarıcı (Universal PDF OCR)

Bu program, PDF dosyalarındaki tabloları yapay zeka (Docling) ve OCR (Tesseract) kullanarak algılar, düzenli bir Excel tablosu haline getirir ve NVIDIA GPU (CUDA) desteği ile hızlıca dışa aktarır.

## Özellikler
- CUDA (GPU) Desteği (NVIDIA ekran kartları ile çok hızlı çalışır)
- Docling TableFormer ile yüksek doğrulukta tablo algılama
- Türkçe ve İngilizce OCR (Tesseract)
- Sonuçları tek bir Excel sayfasında (Birlesik_Tablo) düzgün formatta kaydetme

## Gereksinimler
- Python 3.11+
- Tesseract OCR (Bilgisayarınızda kurulu olmalıdır. [İndir](https://github.com/UB-Mannheim/tesseract/wiki))
- Tesseract için Türkçe dil paketi (`tur.traineddata`)

## Kurulum
1. Projeyi klonlayın:
   `git clone https://github.com/KULLANICI_ADINIZ/Proje_Adi.git`
2. Sanal ortam oluşturun ve aktifleştirin.
3. Gerekli kütüphaneleri yükleyin:
   `pip install -r requirements.txt`
4. GPU kullanacaksanız PyTorch'un CUDA sürümünü kurun (Örn: `cu121` veya `cu124`).

## Kullanım
Programı çalıştırın:
`python main.py`