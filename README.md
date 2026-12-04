# CV Oluşturucu

`cv_data.json` dosyasındaki bilgilerden Jake's Resume tarzında **Word (`.docx`)** ve **PDF (`.pdf`)** CV üreten basit bir Python aracı.

## Gereksinimler

- Python 3.9+
- Microsoft Word (yalnızca PDF çıktısı için, Windows)

## Kurulum

```bash
pip install -r requirements.txt
```

## Kullanım

1. `cv_data.json` dosyasını kendi bilgilerinle düzenle.
2. Terminalde çalıştır:

```bash
python generate_cv.py
```

Word ve PDF dosyaları proje klasöründe oluşur.

### Seçenekler

```bash
python generate_cv.py --data cv_data.json    # veri dosyasını belirt
python generate_cv.py --output Ad_Soyad_CV   # çıktı dosya adını belirt
python generate_cv.py --no-pdf               # sadece Word üret, PDF'e çevirme
```

> Not: PDF dönüştürme işlemi Microsoft Word kullanır ve yalnızca Windows'ta çalışır. PDF istemiyorsan `--no-pdf` ile sadece Word dosyası üretebilirsin.

## Dosyalar

- `generate_cv.py` — CV'yi üreten ana kod
- `cv_data.json` — CV bilgilerini tutar (düzenlenecek dosya)
- `requirements.txt` — bağımlılıklar
