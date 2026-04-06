# Halici Stok Elektrifikasyon

Bu proje, ABB siparis Excel dosyasini okuyup masaustu ekraninda listeleyen bir Python uygulamasidir.

## Proje Yapisi

```text
HaliciStokElektrifikasyon/
|-- src/
|   |-- __init__.py
|   |-- config.py
|   |-- excel_reader.py
|   |-- ui.py
|   `-- main.py
|-- testler/
|   `-- test_excel_reader.py
|-- veri/
|   `-- .gitkeep
|-- main.py
|-- app.py
|-- requirements.txt
|-- README.md
`-- .gitignore
```

## Calistirma

```powershell
pip install -r requirements.txt
python main.py
```

Eski aliskanlik icin `python app.py` da ayni sekilde calisir.

## Ozellikler

- `.xlsx` dosyasi secip acma
- Ilk sayfayi okuyup tablo halinde gosterme
- Tum kolonlarda genel arama yapma
- Duruma gore filtreleme
- Kolon basligina tiklayarak siralama
- Secili kaydin detaylarini sag panelde gosterme
- Filtrelenmis veriyi CSV olarak disa aktarma
- `veri/` klasorundeki veya kok klasordeki ilk Excel dosyasini otomatik bulma
- Ayni dosyayi tek tusla yeniden yukleme

## Beklenen Excel Yapisi

- 1. satir: teknik kolon adlari
- 2. satir: ekranda gosterilecek kolon adlari
- 3. satirdan itibaren veri satirlari

## Test

```powershell
pip install -r requirements.txt
pytest
```

## EXE Olusturma

```powershell
build_exe.bat
```

Bu komut `.venv` olusturur, paketleri kurar ve `dist/HaliciStokElektrifikasyon.exe` uretir.
