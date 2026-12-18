"""Ödeme ve Tahakkuk fişi satır üretimi ve Luca 14 sütun Excel yazıcısı."""

from __future__ import annotations

import logging
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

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
    summary_rows: Iterable[Mapping[str, Any]],
    plaka_turleri: dict[str, str],
    config: VergiConfig,
) -> tuple[list[IslemSatiri], list[IslemSatiri], list[str]]:
    """Özet tablodan Ödeme, Tahakkuk satırlarını ve eşleşmeyen plakaları üretir."""
    odeme: list[IslemSatiri] = []
    tahakkuk: list[IslemSatiri] = []
    gunluk_odemeler: dict[str, float] = defaultdict(float)
    unmatched_plates: set[str] = set()

    for row in summary_rows:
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
    workbook = Workbook()
    ws = workbook.active
    assert ws is not None
    ws.title = "Sayfa1"

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="E0E0E0")

    for col_idx, (baslik, genislik) in enumerate(
        zip(BASLIKLAR, SUTUN_GENISLIKLER, strict=True), start=1
    ):
        cell = ws.cell(row=1, column=col_idx, value=baslik)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = genislik

    fis_aciklama = "VERGİ TAHAKKUK FİŞİ" if is_tahakkuk else "VERGİ ÖDEME FİŞİ"
    toplam_borc = 0.0
    toplam_alacak = 0.0
    tarih_fis_no: dict[str, int] = {}

    for r, satir in enumerate(satirlar, start=2):
        if satir.tarih not in tarih_fis_no:
            tarih_fis_no[satir.tarih] = len(tarih_fis_no) + 1
        fis_no = tarih_fis_no[satir.tarih]

        if len(satir.evrak_no) > 15:
            log.warning("Evrak no kısaltıldı: %s", satir.evrak_no)
        evrak = satir.evrak_no[:15]

        is_borc = satir.borc_alacak == "B"
        borc_val: float | str = satir.tutar if is_borc else ""
        alacak_val: float | str = "" if is_borc else satir.tutar

        values = [
            fis_no,
            satir.tarih,
            fis_aciklama,
            satir.hesap_kodu,
            evrak,
            satir.tarih,
            satir.aciklama,
            borc_val,
            alacak_val,
            "",
            "MF",
            "",
            "",
            "",
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.border = border
            if (col_idx == 8 and is_borc) or (col_idx == 9 and not is_borc):
                cell.number_format = "#,##0.00"

        if is_borc:
            toplam_borc += satir.tutar
        else:
            toplam_alacak += satir.tutar

    workbook.save(dosya_yolu)
    return toplam_borc, toplam_alacak
