"""Varsayılan THP vergi hesap planı ve opsiyonel JSON yapılandırması."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

DEFAULT_HESAP_KODLARI: dict[str, str] = {
    "9034": "360.05.0001",
    "9050": "770.90.0002",
    "9085": "770.90.0002",
    "6183": "368.01.0007",
    "6322": "368.01.0006",
    "0015": "360.02.0003",
    "1047": "360.01.0002",
    "1048": "360.02.0002",
    "0010": "360.08.0001",
    "0003": "360.01.0001",
}

DEFAULT_MTV_HESAP_KODLARI: dict[str, str] = {
    "Binek": "770.90.0003",
    "Ticari": "740.03.0009",
    "Bilinmiyor": "770.90.0003",
}

DEFAULT_TAHAKKUK_BORC_HESAPLARI: dict[str, str] = {
    "0015": "191.109.20",
    "1047": "770.02.0011",
    "1048": "770.02.0011",
    "0010": "193.01.0001",
}

DEFAULT_BINEK_ONEKLERI: tuple[str, ...] = ("254.05", "254.06", "254.07")


@dataclass(slots=True)
class VergiConfig:
    karsi_hesap: str = "431.01.0001"
    binek_onekleri: tuple[str, ...] = DEFAULT_BINEK_ONEKLERI
    plakalar: dict[str, str] = field(default_factory=dict)
    hesap_kodlari: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_HESAP_KODLARI))
    mtv_hesap_kodlari: dict[str, str] = field(
        default_factory=lambda: dict(DEFAULT_MTV_HESAP_KODLARI)
    )
    tahakkuk_borc_hesaplari: dict[str, str] = field(
        default_factory=lambda: dict(DEFAULT_TAHAKKUK_BORC_HESAPLARI)
    )


def load_config(
    path: Path | None = None,
    *,
    karsi_hesap: str | None = None,
    binek_onekleri: str | None = None,
) -> VergiConfig:
    """Varsayılan hesap planını yükler; varsa JSON ve CLI parametreleri ile günceller."""
    cfg = VergiConfig()
    if path is not None:
        raw = json.loads(path.read_text(encoding="utf-8"))
        if "karsi_hesap" in raw and str(raw["karsi_hesap"]).strip():
            cfg.karsi_hesap = str(raw["karsi_hesap"]).strip()
        if isinstance(raw.get("binek_onekleri"), list):
            prefixes = tuple(str(x).strip() for x in raw["binek_onekleri"] if str(x).strip())
            if prefixes:
                cfg.binek_onekleri = prefixes
        if isinstance(raw.get("plakalar"), dict):
            cfg.plakalar = {
                str(k).replace(" ", "").upper(): str(v).strip()
                for k, v in raw["plakalar"].items()
                if str(k).strip()
            }
        if isinstance(raw.get("hesap_kodlari"), dict):
            cfg.hesap_kodlari.update(
                {str(k).strip(): str(v).strip() for k, v in raw["hesap_kodlari"].items()}
            )
        if isinstance(raw.get("mtv_hesap_kodlari"), dict):
            cfg.mtv_hesap_kodlari.update(
                {str(k).strip(): str(v).strip() for k, v in raw["mtv_hesap_kodlari"].items()}
            )
        if isinstance(raw.get("tahakkuk_borc_hesaplari"), dict):
            cfg.tahakkuk_borc_hesaplari.update(
                {str(k).strip(): str(v).strip() for k, v in raw["tahakkuk_borc_hesaplari"].items()}
            )
    if karsi_hesap:
        cfg.karsi_hesap = karsi_hesap.strip()
    if binek_onekleri:
        parsed = tuple(p.strip() for p in binek_onekleri.split(",") if p.strip())
        if parsed:
            cfg.binek_onekleri = parsed
    return cfg
