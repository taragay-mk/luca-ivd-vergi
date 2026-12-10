# luca-ivd-vergi

İnteraktif Vergi Dairesi (**İVD**) vergi ödeme makbuzu `.pdf` ve `.zip` dosyalarını tamamen **çevrimdışı** okuyup **Luca MMP 14 sütunlu** `Luca_Odeme_Fisi.xlsx` ve `Luca_Tahakkuk_Fisi.xlsx` dosyalarını üreten CLI aracı.

### Öne Çıkan Özellikler
* **Doğrudan PDF + ZIP Desteği:** Klasördeki hem tekil `.pdf` makbuzlarını hem de `.zip` arşivlerindeki tüm PDF'leri birlikte işler.
* **Esnek Binek / Ticari Araç Ayrımı (`--arac-listesi`):** İki formatı otomatik algılar:
  1. **Basit Plaka Listesi (`.csv` / `.xlsx`):** Yalnızca `Plaka` ve `Tür` (`Binek` / `Ticari`) sütunlarını içeren sade tablo (`plakalar.csv` veya `plakalar.xlsx`).
  2. **Luca Sabit Kıymet Listesi (`.xlsx` / `.csv`):** `sabit_kiymet_listesi*` çıktısındaki başlık satırını (`KODU`, `ADI`, `AÇIKLAMA`) otomatik bulur; `--binek-onekleri` (varsayılan `254.05,254.06,254.07`) ile binek/ticari ayrımı yapar.
  3. **İstisna / Kiralık Araçlar:** `vergi_config.json` içindeki `plakalar` sözlüğü en yüksek öncelikle uygulanır. Listede bulunmayan plakalar güvenli tarafta kalmak için `Binek (KKEG)` alınır ve terminalde uyarılır.
* **Günlük Karşı Hesap Kapanışı:** Ödeme fişinde her günün vergi ödemeleri toplamı tek satırda karşı hesaba (varsayılan `431.01.0001`, `--karsi-hesap 102.01.0001` ile değiştirilebilir) alacak yazılarak günlük denge sağlanır.

---

## Kurulum

### Linux (CachyOS / Arch)
```bash
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/luca-ivd-vergi.git
```

### Windows 11 (PowerShell)
```powershell
winget install --id=Git.Git -e
winget install --id=astral-sh.uv -e
uv tool install git+https://github.com/taragay-mk/luca-ivd-vergi.git
```

---

## Kullanım

```bash
# Mevcut klasördeki İVD PDF/ZIP makbuzlarını ve otomatik bulunan araç listesini işle
luca-ivd-vergi

# Basit plaka CSV/XLSX listesi ve banka karşı hesabı belirterek
luca-ivd-vergi --arac-listesi ./plakalar.csv --karsi-hesap 102.01.0001

# Luca Sabit Kıymet Listesi + firmaya özel binek hesap önekleriyle
luca-ivd-vergi --arac-listesi ./sabit_kiymet_listesi.xlsx --binek-onekleri 254.05,254.06,254.07

# Firmaya özel hesap planı JSON'u ile
luca-ivd-vergi --config ./vergi_config.json
```

### Basit `plakalar.csv` Örneği
```csv
Plaka;Tür
34ABC123;Binek
34XYZ999;Ticari
```

### Opsiyonel Hesap Planı (`vergi_config.json`)
```json
{
  "karsi_hesap": "102.01.0001",
  "binek_onekleri": ["254.05", "254.06", "254.07"],
  "plakalar": {
    "34KIR001": "Binek"
  },
  "hesap_kodlari": {
    "9034": "360.05.0001",
    "0015": "360.02.0003"
  },
  "mtv_hesap_kodlari": {
    "Binek": "770.90.0003",
    "Ticari": "740.03.0009",
    "Bilinmiyor": "770.90.0003"
  },
  "tahakkuk_borc_hesaplari": {
    "0015": "191.109.20",
    "1047": "770.02.0011"
  }
}
```

---

## Geliştirme & Yerel Kontroller

```bash
uv sync --dev
uv run ruff format src tests
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```

## Lisans

MIT
