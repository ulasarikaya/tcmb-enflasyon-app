# TCMB Enflasyon Verisi Uygulaması

TCMB'nin **EVDS (Elektronik Veri Dağıtım Sistemi)** API'sinden TÜFE ve Yİ-ÜFE (yurt içi ÜFE) verilerini seçtiğin gün veya ay aralığı için çeken, basit bir masaüstü uygulaması. Teknik bilgi gerektirmez — API anahtarını girip birkaç tık ile veriyi tablo halinde görebilir, Excel'e aktarabilirsin.

![Python](https://img.shields.io/badge/python-3.8%2B-blue)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)

## Özellikler

- **TÜFE** ve **Yİ-ÜFE** için Genel Endeks, Aylık % Değişim, Yıllık % Değişim
- Gün aralığı veya ay aralığı seçimi
- 2025 TÜFE rebaz'ından (2003=100 → 2025=100) etkilenmeyen, **kesintisiz % değişim serisi** — eski ve yeni EVDS kodları otomatik zincirlenir
- İstediğin herhangi bir EVDS seri kodunu ek olarak çekebilme
- **Excel'e doğrudan aktarım** (`.xlsx`) — yüzde sütunları doğru hücre formatıyla kaydedilir, bölgesel ayarlardan (nokta/virgül) etkilenmez
- Panoya kopyalama (hızlı Ctrl+V için)
- "Seri Kodlarını Doğrula" — kullandığın EVDS kodlarının hâlâ güncel olup olmadığını, veri aralığını ve frekansını EVDS'den anlık sorgular

## Gereksinimler

- Python 3.8+
- Ücretsiz bir [EVDS hesabı](https://evds2.tcmb.gov.tr/) ve API anahtarı (Kayıt ol → "Profilim" → "API Key Kopyala")

```bash
pip install requests openpyxl
```

## Kullanım

```bash
python tcmb_enflasyon_app.py
```

1. EVDS API anahtarını gir.
2. "Bağlantıyı Test Et" ile anahtarını doğrula.
3. Tarih modunu (gün/ay) ve çekmek istediğin verileri seç.
4. "Veriyi Getir" — sonuç tabloda görünür.
5. "Excel Dosyası Olarak Kaydet" ile `.xlsx` olarak indir, ya da "Panoya Kopyala" ile Excel'e yapıştır.

> **Not:** TÜFE/ÜFE gibi veriler aylık yayınlanır. "Gün aralığı" modunda çok dar bir tarih aralığı seçersen (örn. birkaç gün), o aralığa hiç aylık veri noktası düşmeyebilir — bu durumda "Ay aralığı" modunu kullanman önerilir.

## Tek dosya .exe olarak paylaşma (Windows)

Teknik bilgisi olmayan biriyle paylaşmak istiyorsan, tek bir çalıştırılabilir dosya üretebilirsin:

```powershell
pip install pyinstaller
python -m PyInstaller --onefile --windowed --name "TCMB_Enflasyon" tcmb_enflasyon_app.py
```

`dist/TCMB_Enflasyon.exe` dosyası oluşur — bu tek dosyayı paylaşman yeterli, karşı tarafın Python kurmasına gerek yok.

## Kullanılan EVDS seri kodları

| Gösterge | Kod |
|---|---|
| TÜFE (2025=100, güncel) | `TP.TUKFIY2025.GENEL` |
| TÜFE (2003=100, arşiv) | `TP.FG.J0` |
| Yİ-ÜFE (2003=100) | `TP.TUFE1YI.T1` |

EVDS zaman zaman seri kodlarını yeniden bazlar/değiştirir (örn. TÜFE 2025 rebaz'ı). Uygulamadaki **"Seri Kodlarını Doğrula"** butonu bu kodların güncelliğini EVDS'den anlık kontrol eder.

## Lisans

Kişisel/eğitim amaçlı kullanım için serbestçe paylaşılabilir. TCMB EVDS verilerinin kullanım koşulları için [EVDS](https://evds2.tcmb.gov.tr/) sitesine bakınız.
