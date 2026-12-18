"""İVD vergi makbuzu PDF/ZIP ayrıştırma ve araç (plaka) listesi okuyucu."""

from __future__ import annotations

import io
import logging
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import pdfplumber

log = logging.getLogger(__name__)

PLAKA_RE = re.compile(r"\b(\d{2}\s*[A-Z]{1,3}\s*\d{2,5})\b")
TARIH_RE = re.compile(r"(?:Ödeme Tarihi|Payment Date).*?(\d{2}\.\d{2}\.\d{4})", re.IGNORECASE)
RECEIPT_RE = re.compile(r"\b(\d{6}-[a-zA-Z0-9]+)\b")
VERGI_KODU_RE = re.compile(r"^(\d{4})[\s\-\.]*(.*)")
TUTAR_RE = re.compile(r"#([0-9.,]+)#")
TUTAR_FALL_RE = re.compile(r"\b(\d{1,3}(?:\.\d{3})*,\d{2})\b")

_PLAKA_COL_ALIASES = {"plaka", "plate", "arac plaka", "araç plaka", "arac_plaka"}
_TUR_COL_ALIASES = {"tür", "tur", "tip", "arac turu", "araç türü", "sinif", "sınıf", "type"}


@dataclass(slots=True)
class VergiKaydi:
    tarih: str = ""
    evrak_no: str = ""
    vergi_kodu: str = "Belirsiz"
    vergi_adi: str = "Bilinmeyen Vergi"
    plaka: str = ""
    tutar: float = 0.0


def normalize_plaka(raw: str) -> str:
    return re.sub(r"\s+", "", str(raw or "")).upper()


def _normalize_tur(raw: str) -> str:
    val = str(raw or "").strip().lower()
    if any(k in val for k in ("ticari", "kamyon", "cekici", "çekici", "dorse", "tir", "tır")):
        return "Ticari"
    if any(k in val for k in ("binek", "oto", "kkeg")):
        return "Binek"
    return "Bilinmiyor"


def parse_amount(text: str) -> float:
    """#değer# kalıbını dene; yoksa Türkçe biçimli en büyük sayıyı al."""
    m = TUTAR_RE.search(text)
    if m:
        try:
            return float(m.group(1).replace(".", "").replace(",", "."))
        except ValueError:
            pass
    candidates: list[float] = []
    for raw in TUTAR_FALL_RE.findall(text):
        try:
            candidates.append(float(raw.replace(".", "").replace(",", ".")))
        except ValueError:
            continue
    return max(candidates) if candidates else 0.0


def _read_table_file(path: Path) -> pd.DataFrame | None:
    if path.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "utf-8", "windows-1254", "latin-1"):
            try:
                return pd.read_csv(path, sep=None, engine="python", encoding=enc, dtype=str)
            except UnicodeDecodeError:
                continue
        log.error("CSV dosyası desteklenen kodlamalarla okunamadı: %s", path.name)
        return None
    return pd.read_excel(path, dtype=object)


def _norm_col(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "").strip().lower())


def _parse_simple_plate_df(df: pd.DataFrame) -> dict[str, str] | None:
    """Basit 2+ sütunlu (Plaka, Tür) tablosunu kontrol eder ve okur."""
    plaka_col = next((c for c in df.columns if _norm_col(c) in _PLAKA_COL_ALIASES), None)
    tur_col = next((c for c in df.columns if _norm_col(c) in _TUR_COL_ALIASES), None)
    if plaka_col is None or tur_col is None:
        return None

    result: dict[str, str] = {}
    for _, row in df.iterrows():
        plaka = normalize_plaka(str(row[plaka_col] or ""))
        if not plaka or plaka == "NAN":
            continue
        tur = _normalize_tur(str(row[tur_col] or ""))
        if tur != "Bilinmiyor":
            result[plaka] = tur
    return result


def _parse_luca_fixed_assets_df(
    df_raw: pd.DataFrame, binek_onekleri: tuple[str, ...]
) -> dict[str, str]:
    """Luca Sabit Kıymet Listesi (başlık satırı 0 veya 1'de olabilir) içinden plakaları okur."""
    df = df_raw
    cols_norm = [_norm_col(c) for c in df.columns]
    if "kodu" not in cols_norm:
        for idx in range(min(5, len(df_raw))):
            row_vals = [_norm_col(v) for v in df_raw.iloc[idx].values]
            if "kodu" in row_vals:
                df = df_raw.iloc[idx + 1 :].copy()
                df.columns = list(df_raw.iloc[idx].values)
                break

    plate_dict: dict[str, str] = {}
    for _, row in df.iterrows():
        hesap_kodu = str(row.iloc[0] or "").strip()
        if not hesap_kodu.startswith("254"):
            continue
        row_str = " ".join(row.fillna("").astype(str)).upper()
        m = PLAKA_RE.search(row_str)
        if not m:
            continue
        plaka = normalize_plaka(m.group(1))
        plate_dict[plaka] = (
            "Binek" if any(hesap_kodu.startswith(p) for p in binek_onekleri) else "Ticari"
        )
    return plate_dict


def _discover_vehicle_file(folder: Path) -> Path | None:
    """Önce basit plaka dosyasını, yoksa Luca sabit kıymet listesini arar."""
    for name in ("plakalar.csv", "plakalar.xlsx", "arac_listesi.csv", "arac_listesi.xlsx"):
        candidate = folder / name
        if candidate.is_file():
            return candidate
    asset_files = sorted(
        f
        for f in folder.iterdir()
        if f.is_file()
        and f.name.lower().startswith("sabit_kiymet_listesi")
        and f.suffix.lower() in (".xlsx", ".xls", ".csv")
    )
    return asset_files[0] if asset_files else None


def load_vehicle_types(
    folder: Path,
    *,
    vehicle_file: Path | None = None,
    binek_onekleri: tuple[str, ...] = ("254.05", "254.06", "254.07"),
    config_overrides: dict[str, str] | None = None,
) -> tuple[dict[str, str], str]:
    """Basit plaka listesi veya Luca Sabit Kıymet'ten plaka -> Binek/Ticari sözlüğü kurar."""
    plate_dict: dict[str, str] = {}
    source_label = "Yok (varsayılan: Binek/KKEG)"

    target = vehicle_file if vehicle_file is not None else _discover_vehicle_file(folder)
    if target is not None and target.is_file():
        try:
            df = _read_table_file(target)
            if df is not None:
                simple = _parse_simple_plate_df(df)
                if simple is not None:
                    plate_dict.update(simple)
                    source_label = f"Basit Plaka Listesi ({target.name})"
                else:
                    plate_dict.update(_parse_luca_fixed_assets_df(df, binek_onekleri))
                    source_label = f"Luca Sabit Kıymet ({target.name})"
                log.info("%s yüklendi (%d plaka).", source_label, len(plate_dict))
        except Exception as exc:
            log.error("Araç listesi okunamadı (%s): %s", target.name, exc)
    else:
        log.warning("Araç/sabit kıymet listesi bulunamadı; plakalar Binek (KKEG) sayılacak.")

    if config_overrides:
        plate_dict.update(config_overrides)

    return plate_dict, source_label


def _parse_cell_amount(raw: Any) -> float:
    text = str(raw or "").strip()
    if not text:
        return 0.0
    m = TUTAR_FALL_RE.search(text)
    if m:
        try:
            return float(m.group(1).replace(".", "").replace(",", "."))
        except ValueError:
            return 0.0
    return 0.0


def extract_records_from_stream(pdf_bytes: bytes, filename: str) -> list[VergiKaydi]:
    """Tek bir İVD ödeme makbuzu PDF akışından tüm vergi satırlarını ayrıştırır."""
    records: list[VergiKaydi] = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            if not pdf.pages:
                return []
            page_texts = [p.extract_text() or "" for p in pdf.pages]
            full_text = "\n".join(page_texts)

            tarih = ""
            if m := TARIH_RE.search(full_text):
                tarih = m.group(1)

            evrak_no = ""
            if m := RECEIPT_RE.search(full_text):
                evrak_no = m.group(1)

            fallback_tutar = parse_amount(full_text)
            rows_found: list[tuple[str, str, float, str]] = []

            for page in pdf.pages:
                for table in page.extract_tables() or []:
                    if not table:
                        continue
                    header_clean = [str(h or "").replace("\n", " ").strip() for h in table[0]]
                    header_str = " ".join(header_clean)
                    if "Vergi Türü" not in header_str and "Tax Type" not in header_str:
                        continue

                    col_idx = next(
                        (
                            i
                            for i, h in enumerate(header_clean)
                            if "Vergi Türü" in h or "Tax Type" in h
                        ),
                        -1,
                    )
                    if col_idx == -1:
                        continue

                    amt_idx = next(
                        (
                            i
                            for i, h in enumerate(header_clean)
                            if any(
                                kw in h.lower()
                                for kw in ("tutar", "ödenen", "odenen", "miktar", "amount")
                            )
                        ),
                        -1,
                    )

                    for row in table[1:]:
                        if not row or col_idx >= len(row) or not row[col_idx]:
                            continue
                        cell = str(row[col_idx]).strip()
                        if "TOPLAM" in cell.upper() or "TOTAL" in cell.upper():
                            continue
                        m2 = VERGI_KODU_RE.match(cell)
                        if not m2:
                            continue
                        v_kodu = m2.group(1)
                        v_adi = m2.group(2).strip()

                        row_tutar = 0.0
                        if amt_idx != -1 and amt_idx < len(row):
                            row_tutar = _parse_cell_amount(row[amt_idx])
                        if row_tutar == 0.0:
                            for idx_c in range(len(row) - 1, -1, -1):
                                if idx_c == col_idx:
                                    continue
                                val = _parse_cell_amount(row[idx_c])
                                if val > 0.0:
                                    row_tutar = val
                                    break

                        row_plaka = ""
                        if v_kodu in {"9034", "9050", "9085"}:
                            row_str = " ".join(str(c or "") for c in row)
                            m3 = PLAKA_RE.search(row_str) or PLAKA_RE.search(full_text)
                            if m3:
                                row_plaka = normalize_plaka(m3.group(1))

                        rows_found.append((v_kodu, v_adi, row_tutar, row_plaka))

            if not rows_found:
                records.append(VergiKaydi(tarih=tarih, evrak_no=evrak_no, tutar=fallback_tutar))
            elif len(rows_found) == 1:
                v_kodu, v_adi, row_tutar, row_plaka = rows_found[0]
                records.append(
                    VergiKaydi(
                        tarih=tarih,
                        evrak_no=evrak_no,
                        vergi_kodu=v_kodu,
                        vergi_adi=v_adi,
                        plaka=row_plaka,
                        tutar=row_tutar if row_tutar > 0 else fallback_tutar,
                    )
                )
            else:
                for v_kodu, v_adi, row_tutar, row_plaka in rows_found:
                    if row_tutar == 0.0:
                        log.warning(
                            "Çoklu vergi satırında tutar okunamadı (%s, kod=%s)",
                            Path(filename).name,
                            v_kodu,
                        )
                    records.append(
                        VergiKaydi(
                            tarih=tarih,
                            evrak_no=evrak_no,
                            vergi_kodu=v_kodu,
                            vergi_adi=v_adi,
                            plaka=row_plaka,
                            tutar=row_tutar,
                        )
                    )
    except Exception as exc:
        log.error("PDF ayrıştırma hatası (%s): %s", Path(filename).name, exc)
        return []

    for rec in records:
        if rec.tutar == 0.0:
            log.warning("Tutar bulunamadı: %s (kod=%s)", Path(filename).name, rec.vergi_kodu)

    return records


def extract_data_from_stream(pdf_bytes: bytes, filename: str) -> VergiKaydi | None:
    """Geriye dönük uyumluluk için ilk vergi kaydını döndürür."""
    records = extract_records_from_stream(pdf_bytes, filename)
    return records[0] if records else None


def read_records_from_zip(zip_path: Path) -> list[VergiKaydi]:
    """ZIP arşivi içindeki tüm PDF makbuzlarını ayrıştırır."""
    kayitlar: list[VergiKaydi] = []
    try:
        with zipfile.ZipFile(zip_path) as zf:
            for name in sorted(zf.namelist()):
                parts = Path(name).parts
                if (
                    not name.lower().endswith(".pdf")
                    or "__MACOSX" in parts
                    or (parts and parts[-1].startswith("._"))
                ):
                    continue
                kayitlar.extend(extract_records_from_stream(zf.read(name), name))
    except Exception as exc:
        log.error("ZIP işlenemedi (%s): %s", zip_path.name, exc)
    return kayitlar


def read_records_from_pdf(pdf_path: Path) -> list[VergiKaydi]:
    """Doğrudan tekil PDF makbuzundaki tüm vergi satırlarını ayrıştırır."""
    return extract_records_from_stream(pdf_path.read_bytes(), pdf_path.name)


def read_record_from_pdf(pdf_path: Path) -> VergiKaydi | None:
    """Doğrudan tekil PDF makbuzunu ayrıştırır (ilk satır)."""
    records = read_records_from_pdf(pdf_path)
    return records[0] if records else None
