"""İVD vergi ayrıştırma, araç listesi (basit + Luca) ve Luca Excel testleri."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from luca_ivd_vergi.config import load_config
from luca_ivd_vergi.engine import BASLIKLAR, create_luca_excel, satirlari_olustur
from luca_ivd_vergi.parser import (
    extract_records_from_stream,
    load_vehicle_types,
    normalize_plaka,
    parse_amount,
)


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
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["SABIT KIYMET LISTESI", "Unnamed: 1", "Unnamed: 2"])
    ws.append(["KODU", "ADI", "AÇIKLAMA"])
    ws.append(["254.01.0001", "34 TIC 100 Cekici", "34 TIC 100 Cekici"])
    ws.append(["254.05.0001", "34 BIN 200 Otomobil", "34 BIN 200 Otomobil"])
    ws.append(["253.01.0001", "Forklift", "Forklift"])
    wb.save(sk_path)

    plates2, label2 = load_vehicle_types(tmp_path, vehicle_file=sk_path)
    assert "Luca Sabit Kıymet" in label2
    assert plates2 == {"34TIC100": "Ticari", "34BIN200": "Binek"}


def test_xls_rejected_with_clear_error(tmp_path: Path) -> None:
    xls_path = tmp_path / "sabit_kiymet_listesi.xls"
    xls_path.write_bytes(b"fake xls")
    with pytest.raises(ValueError, match=r"\.xlsx"):
        load_vehicle_types(tmp_path, vehicle_file=xls_path)


def test_satirlari_olustur_and_excel_balanced(tmp_path: Path) -> None:
    summary_rows = [
        {
            "Tarih": "15.01.2026",
            "Evrak No": "202601-ABC123456789",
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
    plakalar = {"34TIC100": "Ticari"}
    cfg = load_config(karsi_hesap="102.01.0001")

    odeme, tahakkuk, unmatched = satirlari_olustur(summary_rows, plakalar, cfg)
    assert unmatched == []
    assert len(odeme) == 3
    assert len(tahakkuk) == 4
    assert any(s.hesap_kodu == "740.03.0009" for s in tahakkuk)
    assert any(s.hesap_kodu == "102.01.0001" and s.borc_alacak == "A" for s in odeme)

    odeme_path = tmp_path / "odeme.xlsx"
    tahakkuk_path = tmp_path / "tahakkuk.xlsx"
    ob, oa = create_luca_excel(odeme_path, odeme, is_tahakkuk=False)
    tb, ta = create_luca_excel(tahakkuk_path, tahakkuk, is_tahakkuk=True)
    assert ob == oa == 3000.0
    assert tb == ta == 3000.0

    wb = load_workbook(odeme_path)
    assert wb.sheetnames == ["Sayfa1"]
    ws = wb["Sayfa1"]
    assert [ws.cell(1, c).value for c in range(1, 15)] == BASLIKLAR
    assert ws.cell(2, 2).value == ws.cell(2, 6).value == "15.01.2026"
    assert ws.cell(2, 5).value == "202601-ABC12345"  # truncated to 15 chars
    assert ws.cell(2, 11).value == "MF"
    assert ws.cell(2, 8).number_format == "#,##0.00"


def test_extract_records_multipage_and_unmapped_code_warning(monkeypatch, caplog) -> None:
    class _FakePage:
        def __init__(self, text: str, tables: list) -> None:
            self._text = text
            self._tables = tables

        def extract_text(self) -> str:
            return self._text

        def extract_tables(self) -> list:
            return self._tables

    class _FakePDF:
        pages = [
            _FakePage(
                "Ödeme Tarihi: 20.01.2026\n202601-XYZ999\nToplam #1.500,00#",
                [
                    [
                        ["Vergi Türü", "Tutar"],
                        ["1047 DAMGA VERGISI", "500,00 TL"],
                        ["TOPLAM", "1.500,00 TL"],
                    ]
                ],
            ),
            _FakePage(
                "",
                [
                    [
                        ["Tax Type", "Amount"],
                        ["9999 OZEL HARC", "1.000,00 TL"],
                    ]
                ],
            ),
        ]

        def __enter__(self):
            return self

        def __exit__(self, *args) -> None:
            return None

    monkeypatch.setattr("luca_ivd_vergi.parser.pdfplumber.open", lambda *_a, **_k: _FakePDF())
    recs = extract_records_from_stream(b"%PDF-fake", "multi.pdf")
    assert [(r.vergi_kodu, r.tutar) for r in recs] == [("1047", 500.0), ("9999", 1000.0)]

    summary_rows = [
        {
            "Tarih": r.tarih,
            "Evrak No": r.evrak_no,
            "Vergi Kodu": r.vergi_kodu,
            "Vergi Adı": r.vergi_adi,
            "Plaka": r.plaka,
            "Tutar": r.tutar,
        }
        for r in recs
    ]
    with caplog.at_level("WARNING"):
        odeme, _, _ = satirlari_olustur(summary_rows, {}, load_config())
    assert any(s.hesap_kodu == "360.XX.XX" for s in odeme)
    assert "Tanımsız vergi kodu 9999" in caplog.text
