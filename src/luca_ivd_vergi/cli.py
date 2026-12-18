"""CLI giriş noktası."""

from __future__ import annotations

import argparse
import logging
from pathlib import Path

import pandas as pd
from rich.console import Console
from rich.panel import Panel

from luca_ivd_vergi import __version__
from luca_ivd_vergi.config import load_config
from luca_ivd_vergi.engine import create_luca_excel, satirlari_olustur
from luca_ivd_vergi.parser import (
    VergiKaydi,
    load_vehicle_types,
    read_records_from_pdf,
    read_records_from_zip,
)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="luca-ivd-vergi",
        description=(
            "İVD vergi ödeme makbuzu PDF ve ZIP dosyalarından Luca MMP 14 sütunlu "
            "Ödeme ve Tahakkuk fişi Excel dosyaları üretir."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path.cwd(),
        help="İVD PDF ve ZIP makbuzlarının bulunduğu klasör (varsayılan: mevcut klasör).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Çıktı Excel dosyalarının kaydedileceği klasör (varsayılan: input-dir).",
    )
    parser.add_argument(
        "--arac-listesi",
        type=Path,
        default=None,
        help="Basit plaka listesi (Plaka, Tür) veya Luca Sabit Kıymet Listesi (.xlsx/.csv).",
    )
    parser.add_argument(
        "--binek-onekleri",
        default=None,
        help="Luca Sabit Kıymet'te binek sayılacak 254 önekleri (örn. 254.05,254.06,254.07).",
    )
    parser.add_argument(
        "--karsi-hesap",
        default=None,
        help="Ödeme fişi günlük kapanış karşı hesabı (varsayılan: 431.01.0001).",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=None,
        help="Opsiyonel firma hesap planı JSON dosyası.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    args = _build_parser().parse_args(argv)
    console = Console()

    input_dir = args.input_dir.resolve()
    output_dir = args.output_dir.resolve() if args.output_dir else input_dir

    if not input_dir.is_dir():
        console.print(f"[red]Klasör bulunamadı: {input_dir}[/red]")
        return 1

    config = load_config(
        args.config,
        karsi_hesap=args.karsi_hesap,
        binek_onekleri=args.binek_onekleri,
    )
    plaka_turleri, arac_kaynak = load_vehicle_types(
        input_dir,
        vehicle_file=args.arac_listesi.resolve() if args.arac_listesi else None,
        binek_onekleri=config.binek_onekleri,
        config_overrides=config.plakalar,
    )

    zip_files = sorted(p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() == ".zip")
    pdf_files = sorted(p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")

    if not zip_files and not pdf_files:
        console.print(f"[red]Klasörde işlenecek PDF veya ZIP bulunamadı: {input_dir}[/red]")
        return 1

    tum_kayitlar: list[VergiKaydi] = []
    for zp in zip_files:
        tum_kayitlar.extend(read_records_from_zip(zp))
    for pp in pdf_files:
        tum_kayitlar.extend(read_records_from_pdf(pp))

    if not tum_kayitlar:
        console.print("[red]Geçerli vergi makbuzu verisi bulunamadı.[/red]")
        return 1

    df = pd.DataFrame(
        [
            {
                "Tarih": k.tarih,
                "Evrak No": k.evrak_no,
                "Vergi Kodu": k.vergi_kodu,
                "Vergi Adı": k.vergi_adi,
                "Plaka": k.plaka,
                "Tutar": k.tutar,
            }
            for k in tum_kayitlar
        ]
    )

    summary_df = df.groupby(
        ["Tarih", "Evrak No", "Vergi Kodu", "Vergi Adı", "Plaka"],
        as_index=False,
    )["Tutar"].sum()

    odeme_satirlari, tahakkuk_satirlari, unmatched = satirlari_olustur(
        summary_df, plaka_turleri, config
    )

    odeme_dosyasi = output_dir / "Luca_Odeme_Fisi.xlsx"
    ob, oa = create_luca_excel(odeme_dosyasi, odeme_satirlari, is_tahakkuk=False)

    odeme_denge = (
        "[green]✓ Dengede[/green]"
        if abs(ob - oa) < 0.01
        else f"[red]✗ FARK: {ob - oa:,.2f} TL[/red]"
    )
    lines = [
        f"[bold]Araç Kaynağı:[/bold] {arac_kaynak} ({len(plaka_turleri)} plaka)",
        f"[bold]1) ÖDEME FİŞİ:[/bold] {odeme_dosyasi.name}",
        f"   Karşı Hesap: {config.karsi_hesap} | Borç: {ob:,.2f} TL | Alacak: {oa:,.2f} TL "
        f"| {odeme_denge}",
    ]

    if tahakkuk_satirlari:
        tahakkuk_dosyasi = output_dir / "Luca_Tahakkuk_Fisi.xlsx"
        tb, ta = create_luca_excel(tahakkuk_dosyasi, tahakkuk_satirlari, is_tahakkuk=True)
        tah_denge = (
            "[green]✓ Dengede[/green]"
            if abs(tb - ta) < 0.01
            else f"[red]✗ FARK: {tb - ta:,.2f} TL[/red]"
        )
        lines.extend(
            [
                f"[bold]2) TAHAKKUK FİŞİ:[/bold] {tahakkuk_dosyasi.name}",
                f"   Borç: {tb:,.2f} TL | Alacak: {ta:,.2f} TL | {tah_denge}",
            ]
        )

    if unmatched:
        lines.append(
            f"[yellow]⚠ Listede bulunmayan plakalar (Binek/KKEG alındı):[/yellow] "
            f"{', '.join(unmatched)}"
        )

    unmapped_codes = sorted(
        {
            f"{r['Vergi Kodu']} ({r['Vergi Adı']})"
            for _, r in summary_df.iterrows()
            if str(r["Vergi Kodu"]) not in config.hesap_kodlari
        }
    )
    if unmapped_codes:
        lines.append(
            "[red]⚠ Tanımsız vergi kodları ('360.XX.XX' atandı — "
            f"--config ile tanımlayın):[/red] {', '.join(unmapped_codes)}"
        )

    console.print(Panel("\n".join(lines), title="Luca İVD Vergi Fişi Özeti", border_style="blue"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
