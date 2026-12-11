#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
backfill_anio.py
Descarga el historial diario desde WeatherLink v2 (/v2/historic) para un rango
de fechas (por defecto todo el año en curso) y actualiza datos_diarios.json,
datos_diarios.csv, NOAAMO.TXT, NOAAYR.TXT, informes.json y los PDFs mensuales.
Respeta el límite de tasa de WeatherLink v2 y guarda progreso incrementalmente.
"""

import os
import json
import time
import argparse
from pathlib import Path
from datetime import datetime, date, timedelta, timezone

from actualizar_clima import (
    load_env_file, load_config, api_get, parse_historic_records,
    summarize_day, save_daily_files, build_noaamo_text, build_noaayr_text,
    generate_missing_monthly_pdfs
)

BASE_DIR = Path(__file__).resolve().parent


def backfill(start_date_str, end_date_str, overwrite=False):
    load_env_file()
    cfg = load_config()
    api_key = os.environ.get("WEATHERLINK_API_KEY")
    api_secret = os.environ.get("WEATHERLINK_API_SECRET")
    if not api_key or not api_secret:
        raise RuntimeError("Faltan WEATHERLINK_API_KEY y WEATHERLINK_API_SECRET.")

    tz = timezone(timedelta(hours=-3))
    now_local = datetime.now(tz)
    sid = cfg["station_id"]

    start_d = datetime.strptime(start_date_str, "%Y-%m-%d").date()
    end_d = datetime.strptime(end_date_str, "%Y-%m-%d").date()

    daily_path = BASE_DIR / "datos_diarios.json"
    daily_map = {}
    if daily_path.exists():
        with open(daily_path, "r", encoding="utf-8") as f:
            for d in json.load(f):
                daily_map[d["fecha"]] = d

    cur_d = start_d
    fetched = 0
    while cur_d <= end_d:
        iso = cur_d.strftime("%Y-%m-%d")
        if not overwrite and iso in daily_map and daily_map[iso].get("registros", 0) >= 24:
            cur_d += timedelta(days=1)
            continue

        t0 = int(datetime(cur_d.year, cur_d.month, cur_d.day, 0, 0, 0, tzinfo=tz).timestamp())
        t1 = t0 + 86400
        try:
            payload = api_get(
                f"https://api.weatherlink.com/v2/historic/{sid}?api-key={api_key}&start-timestamp={t0}&end-timestamp={t1}",
                api_secret,
            )
            recs = parse_historic_records(payload, tz)
            if recs:
                summary = summarize_day(iso, recs, tz)
                if summary:
                    daily_map[iso] = summary
            fetched += 1
            if fetched % 15 == 0:
                save_daily_files(daily_map)
                print(f"  [{cfg['name']}] Progreso: {iso} ({len(daily_map)} días)")
            time.sleep(0.18)
        except Exception as e:
            print(f"  [WARN] Error en {iso}: {e}")
            time.sleep(1.0)

        cur_d += timedelta(days=1)

    all_days = save_daily_files(daily_map)

    cur_ym_prefix = now_local.strftime("%Y-%m")
    cur_month_days = [d for d in all_days if d["fecha"].startswith(cur_ym_prefix)]
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(build_noaamo_text(now_local.year, now_local.month, cur_month_days, cfg))

    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(build_noaayr_text(now_local.year, all_days, cfg))

    generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=False)
    print(f"[OK] Backfill finalizado para {cfg['name']}: {len(all_days)} días totales.")


if __name__ == "__main__":
    today = date.today()
    parser = argparse.ArgumentParser(description="Backfill histórico desde WeatherLink v2")
    parser.add_argument("--start", default=f"{today.year}-01-01", help="Fecha inicio YYYY-MM-DD")
    parser.add_argument("--end", default=today.strftime("%Y-%m-%d"), help="Fecha fin YYYY-MM-DD")
    parser.add_argument("--overwrite", action="store_true", help="Sobrescribir días existentes")
    args = parser.parse_args()
    backfill(args.start, args.end, overwrite=args.overwrite)
