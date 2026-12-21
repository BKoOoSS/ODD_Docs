# ODD Doküman Doldurucu (MVP)

`docxtpl` tabanlı, **web sunucusu ve RDP otomasyonu kullanmayan** CLI aracı.
Sarı (`{{ alan }}`) alanlar doldurulur, görseller `InlineImage` olarak gömülür,
şablon düzenlenebilir kalır.

## Klasör yapısı

```
ODD_docs/
├─ build_doc.py                 # CLI (prepare / shot / build / validate / from-json)
├─ requirements.txt
├─ 945596 - Talep - ODD Dokümanı.docx   # kaynak (değiştirilmez)
├─ templates/
│  └─ odd_template.docx         # prepare ile üretilir, Word'de düzenlenebilir
├─ profiles/
│  ├─ schema_example.yaml       # açıklamalı şema örneği
│  └─ 945596.yaml               # gerçek profil
├─ shots/
│  ├─ inbox/                    # shot ile gelen ham ekran görüntüleri
│  ├─ processed/                # profile'a bağlanan görseller
│  └─ manifest.json             # yakalama kayıtları (sha256, boyut, crop...)
├─ builds/
│  └─ 945596_ODD_V1.docx        # build çıktısı
└─ tools/
   └─ profile_form.html         # tek dosya JSON üretici (sunucu yok)
```

## Kurulum

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Kullanım

```powershell
# 1) Kaynak docx'teki sarı alanları {{ }} tag'lerine çevir (bir kez / şablon değişince)
.\.venv\Scripts\python.exe build_doc.py prepare

# 2) Profili doğrula (eksik tag uyarısı verir; --strict ile hata kodu döner)
.\.venv\Scripts\python.exe build_doc.py validate --profile profiles/945596.yaml

# 3) Belgeyi üret -> builds\945596_ODD_V1.docx
.\.venv\Scripts\python.exe build_doc.py build --profile profiles/945596.yaml

# Ekran görüntüsü: panodan (varsayılan), son SS'den veya dosyadan
.\.venv\Scripts\python.exe build_doc.py shot --talep-no 945596 --name kontrol --crop 0,0,1200,700
.\.venv\Scripts\python.exe build_doc.py shot --source latest --talep-no 945596
.\.venv\Scripts\python.exe build_doc.py shot --source file --file C:\temp\ss.png --scale 0.5

# HTML formunun ürettiği JSON'u YAML profile çevir
.\.venv\Scripts\python.exe build_doc.py from-json --json profil.json
```

### Çıktı adı kuralı

`builds/<talep_no>_ODD_<odd_versiyonu>.docx` → `945596_ODD_V1.docx`.
Profilde `belge.cikti_adi` verilirse o ad kullanılır.

## Şablon (skeleton) davranışı

- `prepare`, kaynak docx'teki **sarı** alanları `{{ alan }}` etiketlerine çevirir;
  etiketler sarı vurgulu kalır → `templates/odd_template.docx` Word'de açılıp
  serbestçe düzenlenebilir.
- `prepare` şu dönüşümleri yapar:
  - Başlık tablosu (sorumlu, talep no, versiyon, açıklama, kategori)
  - Gereksinim / fonksiyonel tanım paragrafları
  - Yeni nesnelerdeki 2 görsel → `{{ yeni_nesneler_gorsel }}` / `..._ekran_gorsel`
  - Önkoşullar tablosu (Evet/Hayır + detay)
  - "Canlı Devreye Alım" ve "Çalıştırma Şekli" tabloları → `{%tr for %}` döngüsü
    (YAML'a satır eklendikçe tablo büyür)
  - Kontrol adımları: 13 satır SQL bloğu tek `{{ kontrol_sql }}` etiketine indirilir,
    öncesi/sonrası görsel yer tutucuları eklenir
  - Rollback tablosu (`rollback.sira`, `rollback.aciklama`, `rollback.ortam`)
- `build`, render sonrası **çıktıdaki** sarı vurguları temizler (şablon değişmez).
  İsterseniz `--keep-highlight` ile koruyabilirsiniz.
- Çok satırlı değerler (SQL, uzun notlar) docx'te `<w:br/>` satır sonlarına çevrilir,
  paragraf/run biçimi korunur.

## Doğrulama ve uyarılar

`validate` / `build` şunları raporlar:

- Şablonda olup profilde karşılığı olmayan tag'ler → **"profilde değeri olmayan
  şablon tag'leri (boş render edilir)"**
- Profilde olup şablonda tag'i olmayan alanlar → "şablonda karşılığı olmayan profil
  alanları"
- Profilde tanımlı ama diskte bulunmayan görseller
- `build` ayrıca çıktıda çözülmemiş `{{ }}` kalmışsa uyarır.
- `--strict` verilirse uyarı varken süreç `1` koduyla döner (CI için).

## Profil şeması (Pydantic v2)

Zorunlu alanlar: `belge.talep_no`, `belge.odd_versiyonu`, `icerik.gereksinim`,
`icerik.yeni_nesneler`, `icerik.kontrol`, `icerik.rollback`.
`extra=forbid` → yazım hatası olan anahtar doğrulama hatası verir.
Tüm alanlar ve açıklamaları: `profiles/schema_example.yaml`.

### HTML JSON üretici

`tools/profile_form.html` tek dosyadır, tarayıcıda `file://` ile açılır
(sunucu gerekmez). Formu doldurup **"JSON üret"** → **"JSON indir"**; ardından:

```powershell
.\.venv\Scripts\python.exe build_doc.py from-json --json indirilen.json --out profiles\945596.yaml
```

## `shot` komutu

- Kaynaklar: `--source clipboard` (varsayılan, pano), `latest`
  (`Pictures\Screenshots` içindeki en yeni dosya, `--from-dir` ile değişir),
  `file` (`--file`).
- Opsiyonel `--crop sol,ust,sag,alt` (px) ve `--scale 0-1`.
- Dosya adı: `<talep_no>_<zaman>[_etiket].png`, çakışırsa `_1`, `_2` eklenir.
- Her yakalama `shots/manifest.json`'a yazılır: yol, kaynak, boyut, crop, scale,
  sha256, not. RDP/uzak masaüstü erişimi yoktur.
- Profilde görsel olarak kullanmak için `shots/inbox/...` yolunu YAML'a yazın
  (örn. `kontrol.oncesi_gorsel.dosya`).

## Kısıtlar (MVP)

- Windows panosu yalnızca Windows'ta çalışır; diğer platformlarda `--source file`
  veya `latest` kullanın.
- Aynı anda birden fazla süreç `manifest.json`'a yazarsa son yazan kazanır
  (küçük ekip kullanımı için yeterli).
- Şablon etiket adları `build_doc.py` içindeki `PROFILE_KEYS` ile eşleşmelidir;
  şablonu elle değiştirirseniz `validate` farkı gösterir.
