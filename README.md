
# WebBeds Canvas Automation

Bu proje, otel kontratı ve WebBeds Hotel Canvas Excel şablonunu kullanarak Canvas dosyasını otomatik doldurmak için hazırlanmış bir Streamlit uygulamasıdır.

## Şu an otomatik / yarı otomatik yaptığı işlemler

- Kontrat `B9` hücresini okur.
- `ALL INCLUSIVE / EUR` gibi bir değeri ayırır:
  - Meal Plan → Canvas `A186`
  - Currency → Canvas `A181`
- Çocuk yaş aralıklarını kontrat içinde tarar ve öneri olarak getirir.
- Çocuk yaşlarını `11,99` gibi tam haliyle metin olarak yazar.
- Otel genel bilgilerini şu hücrelere yazar:
  - Accommodation Name → `C2`
  - City → `C5`
  - Country → `C7`
  - Address → `C8`
  - Latitude → `C10`
  - Longitude → `C11`
  - Hotel Website → `C19`
- CATEGORY seçimini ilgili satıra `X` koyarak yapar.
- ACCOMMODATION TYPE seçimini ilgili satıra `X` koyarak yapar.
- Oda occupancy tablosunu `A174:I178` aralığına yazar.
- Eski yanlış Meal Plan değeri varsa `B185` hücresini temizler.

## GitHub + Streamlit Community Cloud ile yayınlama

1. GitHub'da yeni bir repository oluştur.
2. Bu klasördeki dosyaları repository'ye yükle:
   - `app.py`
   - `requirements.txt`
   - `.gitignore`
3. Streamlit Community Cloud'a gir.
4. GitHub hesabını bağla.
5. Repository'yi seç.
6. Main file path olarak `app.py` seç.
7. Deploy et.

Uygulama açıldığında kullanıcı:
1. Otel kontratını yükler.
2. Boş WebBeds Canvas şablonunu yükler.
3. Otel bilgilerini girer.
4. Otomatik bulunan Meal Plan / Currency / çocuk yaşlarını kontrol eder.
5. Oda occupancy tablosunu düzenler.
6. `Canvas'ı Hazırla` butonuna basar.
7. Doldurulmuş `.xlsx` dosyasını indirir.

## Önemli

Bu sürümde internetten otomatik otel bilgisi araştırması yapılmaz. Accommodation Name, City, Country, Address, Latitude, Longitude, Hotel Website, Category ve Accommodation Type kullanıcı tarafından girilir.

Bunun sebebi, güvenilir internet araması için ayrıca bir arama API'si veya backend entegrasyonu gerekmesidir. Daha sonra Google Places API / SerpAPI / başka bir sağlayıcı eklenerek otel adı yazıldığında bu alanlar otomatik getirilebilir.

## Sonraki geliştirmeler

- Otel adını yazınca internetten adres / koordinat / website / yıldız bulma
- Kontrattan oda isimlerini otomatik tespit etme
- Çocuk fiyat kondisyonlarını karşılaştırıp Single / Standard oda ayrımını otomatik yapma
- Birden fazla oda tipini otomatik üretme
- WebBeds şablon sürüm kontrolü
- Hatalı / eksik alan uyarıları
