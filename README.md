# WebBeds Canvas Automation

GitHub + Streamlit Community Cloud için hazır WebBeds Canvas otomasyonu.

## Ne yapar?

- Kontrat Excel'ini okur.
- `ALL INCLUSIVE / EUR`, `ULTRA ALL INCLUSIVE / EUR` gibi Meal Plan + Currency bilgisini otomatik arar.
- Çocuk yaşlarını `11,99`, `12,99`, `14,99` gibi tam haliyle korur.
- General Information bilgilerini Canvas'ta C sütununa yazar.
- Standard oda tiplerinde 1 yetişkin kondisyonu varsa Single + Standard ayrımı önerir.
- Connection / 2 Bedroom odalarda 1-6 yetişkin varsa 1-2 AD / 3 AD / 4-6 AD ayrımı önerir.
- Oda tablosu ekranda düzenlenebilir.
- Gerekirse oda tablosuna yeni satırlar ekler.
- Currency ve Meal Plan alanlarını label'a göre bulup doğru satıra yazar.
- Adults Only notu gibi İngilizce not eklenebilir.

## GitHub'a yükle

Bu dosyaları aynı repository'ye yükle:

- `app.py`
- `requirements.txt`
- `.gitignore`
- `README.md`
- `rules.json`

## Streamlit'te yayınla

1. https://share.streamlit.io adresine git.
2. GitHub hesabını bağla.
3. Repository'yi seç.
4. Main file path: `app.py`
5. Deploy.

## Kullanım

1. Otel kontratını yükle.
2. Boş WebBeds Canvas şablonunu yükle.
3. Meal Plan / Currency / çocuk yaşlarını kontrol et.
4. General Information alanlarını doldur.
5. Oda önerilerini kontrol et ve gerektiğinde düzenle.
6. `Canvas'ı Hazırla` butonuna bas.
7. Excel dosyasını indir.

Not: Family Room gibi özel fiyat kondisyonları kontrattan kontrata değişebildiği için uygulama oda tablosunu kullanıcıya düzenletir. Böylece 4-5 AD gibi özel ayrımlar son kontrolden geçirilebilir.
