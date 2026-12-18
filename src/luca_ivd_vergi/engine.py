"""Ödeme ve Tahakkuk fişi satır üretimi ve Luca 14 sütun Excel yazıcısı."""

from __future__ import annotations

import logging
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import xlsxwriter

from luca_ivd_vergi.config import VergiConfig

log = logging.getLogger(__name__)

BASLIKLAR = [
    "Fiş No",
    "Fiş Tarihi",
    "Fiş Açıklama",
    "Hesap Kodu",
    "Evrak No",
    "Evrak Tarihi",
    "Detay Açıklama",
    "Borç",
    "Alacak",
    "Miktar",
    "Belge Türü",
    "Para Birimi",
    "Kur",
    "Döviz Tutar",
]
SUTUN_GENISLIKLER = [10, 12, 20, 15, 16, 12, 42, 14, 14, 8, 10, 11, 6, 12]


@dataclass(slots=True)
class IslemSatiri:
    tarih: str
    evrak_no: str
    hesap_kodu: str
    aciklama: str
    tutar: float
    borc_alacak: str  # "B" veya "A"


def _resolve_hesap_kodu(config: VergiConfig, code: str, name: str) -> str:
    if code not in config.hesap_kodlari:
        log.warning(
            "Tanımsız vergi kodu %s (%s) — '360.XX.XX' kullanıldı; --config ile tanımlayın.",
            code,
            name,
        )
        return "360.XX.XX"
    return config.hesap_kodlari[code]


def _sort_key(satir: IslemSatiri) -> str:
    """dd.mm.yyyy -> yyyy-mm-dd; boş tarih en sona gönderilir."""
    if not satir.tarih:
        return "9999-99-99"
    parts = satir.tarih.split(".")
    return "-".join(reversed(parts)) if len(parts) == 3 else "9999-99-99"


def satirlari_olustur(
    summary_df: pd.DataFrame,
    plaka_turleri: dict[str, str],
    config: VergiConfig,
) -> tuple[list[IslemSatiri], list[IslemSatiri], list[str]]:
    """Özet tablodan Ödeme, Tahakkuk satırlarını ve eşleşmeyen plakaları üretir."""
    odeme: list[IslemSatiri] = []
    tahakkuk: list[IslemSatiri] = []
    gunluk_odemeler: dict[str, float] = defaultdict(float)
    unmatched_plates: set[str] = set()

    for _, row in summary_df.iterrows():
        code = str(row["Vergi Kodu"])
        name = str(row["Vergi Adı"])
        plate = str(row["Plaka"])
        amount = float(row["Tutar"])
        tarih = str(row["Tarih"])
        evrak = str(row["Evrak No"])

        if code == "9034":
            a_turu = plaka_turleri.get(plate, "Bilinmiyor")
            if plate and a_turu == "Bilinmiyor":
                unmatched_plates.add(plate)
            gider = config.mtv_hesap_kodlari.get(a_turu, config.mtv_hesap_kodlari["Bilinmiyor"])
            odv = config.hesap_kodlari["9034"]
            detay = (
                f"{plate} PLAKALI MTV (TİCARİ)"
                if a_turu == "Ticari"
                else f"{plate} PLAKALI MTV (KKEG)"
            )
            tahakkuk.extend(
                [
                    IslemSatiri(tarih, evrak, gider, f"{detay} TAHAKKUKU", amount, "B"),
                    IslemSatiri(tarih, evrak, odv, f"{detay} TAHAKKUKU", amount, "A"),
                ]
            )
            odeme.append(IslemSatiri(tarih, evrak, odv, f"{detay} ÖDEMESİ", amount, "B"))
            gunluk_odemeler[tarih] += amount

        elif code in config.tahakkuk_borc_hesaplari:
            odv = _resolve_hesap_kodu(config, code, name)
            gider = config.tahakkuk_borc_hesaplari[code]
            tahakkuk.extend(
                [
                    IslemSatiri(tarih, evrak, gider, f"{name} TAHAKKUKU", amount, "B"),
                    IslemSatiri(tarih, evrak, odv, f"{name} TAHAKKUKU", amount, "A"),
                ]
            )
            odeme.append(IslemSatiri(tarih, evrak, odv, f"{name} ÖDEMESİ", amount, "B"))
            gunluk_odemeler[tarih] += amount

        else:
            borc_hesap = _resolve_hesap_kodu(config, code, name)
            detay = (
                f"{plate} PLAKALI ARAÇ {name} (KKEG) ÖDEMESİ"
                if code in {"9050", "9085"}
                else f"{name} ÖDEMESİ"
            )
            odeme.append(IslemSatiri(tarih, evrak, borc_hesap, detay, amount, "B"))
            gunluk_odemeler[tarih] += amount

    for tarih, gunluk_toplam in gunluk_odemeler.items():
        if gunluk_toplam > 0:
            odeme.append(
                IslemSatiri(
                    tarih=tarih,
                    evrak_no="TOPLU",
                    hesap_kodu=config.karsi_hesap,
                    aciklama=f"{tarih} TARİHLİ GÜNLÜK VERGİ ÖDEMELERİ TOPLAMI",
                    tutar=gunluk_toplam,
                    borc_alacak="A",
                )
            )

    odeme.sort(key=_sort_key)
    tahakkuk.sort(key=_sort_key)
    return odeme, tahakkuk, sorted(unmatched_plates)


def create_luca_excel(
    dosya_yolu: Path,
    satirlar: list[IslemSatiri],
    *,
    is_tahakkuk: bool = False,
) -> tuple[float, float]:
    """Luca MMP 14 sütunlu fiş aktarım Excel dosyasını yazar."""
    dosya_yolu.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(dosya_yolu))
    ws = workbook.add_worksheet("Sayfa1")

    fmt_header = workbook.add_format({"bold": True, "bg_color": "#E0E0E0", "border": 1})
    fmt_normal = workbook.add_format({"border": 1})
    fmt_para = workbook.add_format({"num_format": "#,##0.00", "border": 1})

    for col, (baslik, genislik) in enumerate(zip(BASLIKLAR, SUTUN_GENISLIKLER, strict=True)):
        ws.write(0, col, baslik, fmt_header)
        ws.set_column(col, col, genislik)

    fis_aciklama = "VERGİ TAHAKKUK FİŞİ" if is_tahakkuk else "VERGİ ÖDEME FİŞİ"
    toplam_borc = 0.0
    toplam_alacak = 0.0
    tarih_fis_no: dict[str, int] = {}

    for r, satir in enumerate(satirlar, start=1):
        if satir.tarih not in tarih_fis_no:
            tarih_fis_no[satir.tarih] = len(tarih_fis_no) + 1
        fis_no = tarih_fis_no[satir.tarih]

        if len(satir.evrak_no) > 15:
            log.warning("Evrak no kısaltıldı: %s", satir.evrak_no)
        evrak = satir.evrak_no[:15]

        is_borc = satir.borc_alacak == "B"
        borc_val = satir.tutar if is_borc else ""
        alacak_val = "" if is_borc else satir.tutar

        ws.write(r, 0, fis_no, fmt_normal)
        ws.write(r, 1, satir.tarih, fmt_normal)
        ws.write(r, 2, fis_aciklama, fmt_normal)
        ws.write(r, 3, satir.hesap_kodu, fmt_normal)
        ws.write(r, 4, evrak, fmt_normal)
        ws.write(r, 5, satir.tarih, fmt_normal)
        ws.write(r, 6, satir.aciklama, fmt_normal)
        ws.write(r, 7, borc_val, fmt_para if is_borc else fmt_normal)
        ws.write(r, 8, alacak_val, fmt_normal if is_borc else fmt_para)
        ws.write(r, 9, "", fmt_normal)
        ws.write(r, 10, "MF", fmt_normal)
        ws.write(r, 11, "", fmt_normal)
        ws.write(r, 12, "", fmt_normal)
        ws.write(r, 13, "", fmt_normal)

        if is_borc:
            toplam_borc += satir.tutar
        else:
            toplam_alacak += satir.tutar

    workbook.close()
    return toplam_borc, toplam_alacak
