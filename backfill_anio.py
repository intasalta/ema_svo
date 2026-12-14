#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
backfill_anio.py
Descarga el historial diario desde SIGA INTA (param_type=diario) para un rango
de fechas (por defecto todo el año en curso) y actualiza datos_diarios.json,
datos_diarios.csv, NOAAMO.TXT, NOAAYR.TXT, informes.json y los PDFs mensuales.
"""

import json
import argparse
from pathlib import Path
from datetime import datetime, date, timedelta, timezone

from actualizar_clima import (
    load_config, siga_get, parse_siga_dt, fmt_siga_date,
    parse_siga_daily_entry, save_daily_files, build_noaamo_text,
    build_noaayr_text, generate_missing_monthly_pdfs
)

BASE_DIR = Path(__file__).resolve().parent


def backfill(start_date_str, end_date_str, include_current_pdf=False):
    cfg = load_config()
    tz = timezone(timedelta(hours=-3))
    now_local = datetime.now(tz)
    siga_id = cfg["siga_id"]
    has_wind = bool(cfg.get("has_wind", False))

    start_d = datetime.strptime(start_date_str, "%Y-%m-%d").date()
    end_d = datetime.strptime(end_date_str, "%Y-%m-%d").date()

    daily_path = BASE_DIR / "datos_diarios.json"
    daily_map = {}
    if daily_path.exists():
        try:
            with open(daily_path, "r", encoding="utf-8") as f:
                for d in json.load(f):
                    daily_map[d["fecha"]] = d
        except Exception:
            daily_map = {}

    # SIGA permite consultar hasta 1 año por petición en param_type=diario
    cur_start = start_d
    total_loaded = 0
    while cur_start <= end_d:
        cur_end = min(end_d, cur_start + timedelta(days=360))
        param_val = f"{siga_id}/{fmt_siga_date(cur_start)}/{fmt_siga_date(cur_end)}"
        print(f"[{cfg['name']}] Descargando diario SIGA: {cur_start} -> {cur_end} ...")
        raw_daily = siga_get("diario", param_val)
        for entry in raw_daily or []:
            dt = parse_siga_dt(entry.get("fechaHora"), tz)
            if dt is None:
                continue
            d_iso = dt.strftime("%Y-%m-%d")
            existing_recs = None
            parsed = parse_siga_daily_entry(entry, tz, recs_10min=existing_recs, has_wind=has_wind)
            if parsed:
                # Preservar horas máx/mín si ya existían en daily_map
                old = daily_map.get(d_iso)
                if old and old.get("hora_max") not in (None, "--") and parsed.get("hora_max") == "--":
                    parsed["hora_max"] = old["hora_max"]
                    parsed["hora_min"] = old["hora_min"]
                    parsed["hum_max"] = old.get("hum_max")
                    parsed["hum_min"] = old.get("hum_min")
                    parsed["temp_suelo_10_max"] = old.get("temp_suelo_10_max")
                    parsed["temp_suelo_10_min"] = old.get("temp_suelo_10_min")
                    parsed["hora_rafaga"] = old.get("hora_rafaga", "--")
                daily_map[d_iso] = parsed
                total_loaded += 1
        cur_start = cur_end + timedelta(days=1)

    all_days = save_daily_files(daily_map)

    cur_ym_prefix = now_local.strftime("%Y-%m")
    cur_month_days = [d for d in all_days if d["fecha"].startswith(cur_ym_prefix)]
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(build_noaamo_text(now_local.year, now_local.month, cur_month_days, cfg))

    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(build_noaayr_text(now_local.year, all_days, cfg))

    generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=include_current_pdf)
    print(f"[OK] Backfill SIGA finalizado para {cfg['name']}: {total_loaded} días procesados ({len(all_days)} acumulados).")


if __name__ == "__main__":
    today = date.today()
    parser = argparse.ArgumentParser(description="Backfill histórico diario desde SIGA INTA")
    parser.add_argument("--start", default=f"{today.year}-01-01", help="Fecha inicio YYYY-MM-DD")
    parser.add_argument("--end", default=today.strftime("%Y-%m-%d"), help="Fecha fin YYYY-MM-DD")
    parser.add_argument("--include-current-pdf", action="store_true", help="Incluir PDF del mes en curso")
    args = parser.parse_args()
    backfill(args.start, args.end, include_current_pdf=args.include_current_pdf)
