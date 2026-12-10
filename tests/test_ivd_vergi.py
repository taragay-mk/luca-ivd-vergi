"""İVD vergi ayrıştırma, araç listesi (basit + Luca) ve Luca Excel testleri."""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from luca_ivd_vergi.config import load_config
from luca_ivd_vergi.engine import create_luca_excel, satirlari_olustur
from luca_ivd_vergi.parser import load_vehicle_types, normalize_plaka, parse_amount


def test_helpers() -> None:
    assert normalize_plaka("34 abc 123") == "34ABC123"
    assert parse_amount("Toplam #12.345,67# TL") == 12345.67
    assert parse_amount("Tutar 450,25 TL veya 1.250,50 TL") == 1250.50


def test_load_simple_plate_csv_and_luca_fixed_assets(tmp_path: Path) -> None:
    csv_path = tmp_path / "plakalar.csv"
    csv_path.write_text("Plaka;Tür\n34ABC123;Binek\n34XYZ999;Ticari\n", encoding="utf-8")
    plates, label = load_vehicle_types(tmp_path)
    assert "Basit Plaka Listesi" in label
    assert plates == {"34ABC123": "Binek", "34XYZ999": "Ticari"}

    sk_path = tmp_path / "sabit_kiymet_listesi_ornek.xlsx"
    raw_df = pd.DataFrame(
        [
            ["KODU", "ADI", "AÇIKLAMA"],
            ["254.01.0001", "34 TIC 100 Cekici", "34 TIC 100 Cekici"],
            ["254.05.0001", "34 BIN 200 Otomobil", "34 BIN 200 Otomobil"],
            ["253.01.0001", "Forklift", "Forklift"],
        ],
        columns=["SABIT KIYMET LISTESI", "Unnamed: 1", "Unnamed: 2"],
    )
    raw_df.to_excel(sk_path, index=False)

    plates2, label2 = load_vehicle_types(tmp_path, vehicle_file=sk_path)
    assert "Luca Sabit Kıymet" in label2
    assert plates2 == {"34TIC100": "Ticari", "34BIN200": "Binek"}


def test_satirlari_olustur_and_excel_balanced(tmp_path: Path) -> None:
    df = pd.DataFrame(
        [
            {
                "Tarih": "15.01.2026",
                "Evrak No": "202601-ABC123",
                "Vergi Kodu": "9034",
                "Vergi Adı": "MTV",
                "Plaka": "34TIC100",
                "Tutar": 2500.0,
            },
            {
                "Tarih": "15.01.2026",
                "Evrak No": "202601-DEF456",
                "Vergi Kodu": "1047",
                "Vergi Adı": "DAMGA VERGISI",
                "Plaka": "",
                "Tutar": 500.0,
            },
        ]
    )
    plakalar = {"34TIC100": "Ticari"}
    cfg = load_config(karsi_hesap="102.01.0001")

    odeme, tahakkuk, unmatched = satirlari_olustur(df, plakalar, cfg)
    assert unmatched == []
    assert len(odeme) == 3
    assert len(tahakkuk) == 4
    assert any(s.hesap_kodu == "740.03.0009" for s in tahakkuk)
    assert any(s.hesap_kodu == "102.01.0001" and s.borc_alacak == "A" for s in odeme)

    ob, oa = create_luca_excel(tmp_path / "odeme.xlsx", odeme, is_tahakkuk=False)
    tb, ta = create_luca_excel(tmp_path / "tahakkuk.xlsx", tahakkuk, is_tahakkuk=True)
    assert ob == oa == 3000.0
    assert tb == ta == 3000.0
