# SUT Reçete Kontrol Uygulaması (Streamlit)

Bu uygulama SUT kurallarına göre reçeteleri kontrol eder, TEB sitesinden SUT PDF'lerini indirip snippet çıkarır ve sonuçları grafiklerle sunar.

## Kurulum

1) Python 3.9+ kurulu olmalı.
2) (Önerilir) Sanal ortam oluşturun:
```bash
python -m venv .venv
.\.venv\Scripts\activate  # Windows
```
3) Bağımlılıkları yükleyin:
```bash
pip install -r requirements.txt
```

## Çalıştırma
```bash
streamlit run sut_streamlit_app.py
```

## Klasörler
- `data/sut_docs/`: İndirilen SUT PDF'leri (git'e dahil değil)
- `data/sut_snippets.json`: Üretilen snippet dosyası
- `uploads/`: Yüklenen dosyalar (git'e dahil değil)
- `reports/`: Rapor çıktıları (git'e dahil değil)

## Notlar
- `.xlsx` okumak için `openpyxl` gerekir.
- `.docx` için `python-docx`, PDF metin çıkarımı için `pdfplumber` kullanılır.
- Grafikler `plotly` ile oluşturulur.

## Lisans
Bu proje örnek amaçlıdır.
