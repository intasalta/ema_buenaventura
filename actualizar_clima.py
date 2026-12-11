#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_clima.py
Sincroniza datos de WeatherLink v2 API para una estación Davis del Grupo Lucci
y genera:
  - current.json (condiciones actuales + extremos diarios/mensuales/anuales + sol)
  - archive_cache.json (caché móvil de registros cada 15/30 min últimos 10 días)
  - datos_diarios.json y datos_diarios.csv (acumulado histórico diario persistente)
  - downld02.txt / .csv / .xlsx (últimas 48 horas)
  - downld08.txt / .csv / .xlsx (últimos 8 días)
  - NOAAMO.TXT (resumen diario del mes en curso, formato oficial NOAA)
  - NOAAYR.TXT (resumen mensual del año en curso, formato oficial NOAA)
  - YYYY_MM.pdf e informes.json (informes PDF mensuales cerrados)
"""

import os
import sys
import json
import math
import time
import calendar
import argparse
import urllib.request
import urllib.error
from pathlib import Path
from datetime import datetime, timedelta, timezone

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from generar_pdf_noaa import (
    parse_noaa_txt, generar_pdf, actualizar_historial_json, MESES_ES
)

BASE_DIR = Path(__file__).resolve().parent

COMPASS_16 = [
    "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
    "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"
]

MONTH_ABBR_EN = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
]

COL_NAMES_DOWNLD = [
    "Fecha", "Hora", "Temp Ext (°C)", "Temp Máx", "Temp Mín", "Humedad Ext (%)", "Punto Rocío",
    "Vel Vent", "Dir Vent", "Ráfaga Vent", "Vel Máx", "Dir Máx", "Sens Term Wind",
    "Índice Calor", "THW", "THSW", "Presión (hPa)", "Lluvia (mm)", "Int Lluvia",
    "Rad Solar", "Energía Solar", "Rad Solar Máx", "UV", "Dosis UV", "UV Máx",
    "Grados Día H", "Grados Día C", "Temp Int", "Humedad Int", "Punto Rocío Int", "Heat Int",
    "EMC Int", "Densidad Aire Int", "ET", "Muestras Vent", "Tx Vent", "Recepción ISS", "Intervalo Arc"
]


def load_env_file():
    env_path = BASE_DIR / ".env"
    if env_path.exists():
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip())


def load_config():
    cfg_path = BASE_DIR / "station_config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


def f_to_c(val):
    if val is None:
        return None
    return (float(val) - 32.0) * 5.0 / 9.0


def mph_to_kmh(val):
    if val is None:
        return None
    return float(val) * 1.609344


def inhg_to_hpa(val):
    if val is None:
        return None
    return float(val) * 33.8638866667


def in_to_mm(val):
    if val is None:
        return None
    return float(val) * 25.4


def deg_to_compass(deg):
    if deg is None:
        return "---"
    try:
        d = float(deg) % 360.0
        idx = int((d + 11.25) // 22.5) % 16
        return COMPASS_16[idx]
    except (TypeError, ValueError):
        return "---"


def dominant_direction(dirs_deg_and_speed):
    """Calcula la dirección dominante ponderada por velocidad o frecuencia."""
    valid = [(d, s) for d, s in dirs_deg_and_speed if d is not None]
    if not valid:
        return "---"
    sx = 0.0
    sy = 0.0
    for deg, spd in valid:
        w = max(float(spd or 1.0), 0.5)
        rad = math.radians(float(deg))
        sx += w * math.sin(rad)
        sy += w * math.cos(rad)
    if abs(sx) < 1e-9 and abs(sy) < 1e-9:
        return deg_to_compass(valid[0][0])
    ang = math.degrees(math.atan2(sx, sy)) % 360.0
    return deg_to_compass(ang)


def bar_trend_text(trend_val, is_wlip=False):
    if trend_val is None:
        return "Estable"
    if is_wlip:
        code = int(trend_val)
        if code >= 60:
            return "Subiendo rápidamente"
        if code >= 20:
            return "Subiendo lentamente"
        if code <= -60:
            return "Bajando rápidamente"
        if code <= -20:
            return "Bajando lentamente"
        return "Estable"
    hpa = float(trend_val) * 33.8638866667
    if hpa >= 2.0:
        return "Subiendo rápidamente"
    if hpa >= 0.7:
        return "Subiendo lentamente"
    if hpa <= -2.0:
        return "Bajando rápidamente"
    if hpa <= -0.7:
        return "Bajando lentamente"
    return "Estable"


def calc_sunrise_sunset(lat, lon, date_obj, tz_hours=-3.0):
    """Calcula hora de salida y puesta del sol (HH:MM) según algoritmo solar NOAA."""
    try:
        n = date_obj.timetuple().tm_yday
        lng_hour = lon / 15.0

        def calc_event(is_sunrise):
            t = n + ((6.0 - lng_hour) / 24.0) if is_sunrise else n + ((18.0 - lng_hour) / 24.0)
            M = (0.9856 * t) - 3.289
            L = (M + (1.916 * math.sin(math.radians(M))) +
                 (0.020 * math.sin(math.radians(2 * M))) + 282.634) % 360.0
            RA = math.degrees(math.atan(0.91764 * math.tan(math.radians(L)))) % 360.0
            L_quadrant = (math.floor(L / 90.0)) * 90.0
            RA_quadrant = (math.floor(RA / 90.0)) * 90.0
            RA = (RA + (L_quadrant - RA_quadrant)) / 15.0
            sin_dec = 0.39782 * math.sin(math.radians(L))
            cos_dec = math.cos(math.asin(sin_dec))
            cos_h = (math.cos(math.radians(90.833)) - (sin_dec * math.sin(math.radians(lat)))) / (
                cos_dec * math.cos(math.radians(lat))
            )
            if cos_h > 1 or cos_h < -1:
                return "--:--"
            H = 360.0 - math.degrees(math.acos(cos_h)) if is_sunrise else math.degrees(math.acos(cos_h))
            H = H / 15.0
            T = H + RA - (0.06571 * t) - 6.622
            UT = (T - lng_hour) % 24.0
            local_t = (UT + tz_hours) % 24.0
            hh = int(local_t)
            mm = int(round((local_t - hh) * 60))
            if mm == 60:
                hh = (hh + 1) % 24
                mm = 0
            return f"{hh:02d}:{mm:02d}"

        return calc_event(True), calc_event(False)
    except Exception:
        return "--:--", "--:--"


def api_get(url, api_secret, retries=3):
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"X-Api-Secret": api_secret})
            with urllib.request.urlopen(req, timeout=25) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code == 429 and attempt < retries - 1:
                time.sleep(2.5 * (attempt + 1))
                continue
            raise
        except Exception:
            if attempt < retries - 1:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise


def parse_current_payload(payload, tz):
    """Extrae condiciones actuales normalizadas en unidades métricas."""
    sensors = payload.get("sensors", [])
    by_type = {}
    for s in sensors:
        st = s.get("sensor_type")
        data = s.get("data") or []
        if data:
            by_type[st] = data[0]

    # WeatherLinkIP (sensor_type 34)
    if 34 in by_type:
        d = by_type[34]
        ts = d.get("ts") or int(time.time())
        dt = datetime.fromtimestamp(ts, tz=tz)
        temp_c = f_to_c(d.get("temp_out"))
        hum = d.get("hum_out")
        wind_spd = mph_to_kmh(d.get("wind_speed"))
        wind_deg = d.get("wind_dir")
        wind_gust = mph_to_kmh(d.get("wind_gust_10_min"))
        bar_hpa = inhg_to_hpa(d.get("bar"))
        return {
            "ts": ts,
            "station_date": dt.strftime("%d/%m/%Y"),
            "station_time": dt.strftime("%H:%M"),
            "is_wlip": True,
            "temp_out": round(temp_c, 1) if temp_c is not None else None,
            "hum_out": round(float(hum), 0) if hum is not None else None,
            "dew_point": round(f_to_c(d.get("dew_point")), 1) if d.get("dew_point") is not None else None,
            "heat_index": round(f_to_c(d.get("heat_index")), 1) if d.get("heat_index") is not None else None,
            "wind_chill": round(f_to_c(d.get("wind_chill")), 1) if d.get("wind_chill") is not None else None,
            "temp_in": round(f_to_c(d.get("temp_in")), 1) if d.get("temp_in") is not None else None,
            "hum_in": round(float(d.get("hum_in")), 0) if d.get("hum_in") is not None else None,
            "wind_speed": round(wind_spd, 1) if wind_spd is not None else 0.0,
            "wind_speed_10m": round(mph_to_kmh(d.get("wind_speed_10_min_avg")) or 0.0, 1),
            "wind_gust_10m": round(wind_gust, 1) if wind_gust is not None else 0.0,
            "wind_deg": int(wind_deg) if wind_deg is not None else None,
            "wind_dir": deg_to_compass(wind_deg) if (wind_spd or 0) > 0 or wind_deg is not None else "---",
            "bar": round(bar_hpa, 1) if bar_hpa is not None else None,
            "bar_trend": bar_trend_text(d.get("bar_trend"), is_wlip=True),
            "rain_day": round(float(d.get("rain_day_mm") or 0.0), 1),
            "rain_rate": round(float(d.get("rain_rate_mm") or 0.0), 1),
            "rain_storm": round(float(d.get("rain_storm_mm") or 0.0), 1),
            "rain_month": round(float(d.get("rain_month_mm") or 0.0), 1),
            "rain_year": round(float(d.get("rain_year_mm") or 0.0), 1),
            "et_day": round(in_to_mm(d.get("et_day")) or 0.0, 2),
            "et_month": round(in_to_mm(d.get("et_month")) or 0.0, 1),
            "et_year": round(in_to_mm(d.get("et_year")) or 0.0, 1),
            "solar_rad": round(float(d.get("solar_rad")), 0) if d.get("solar_rad") is not None else None,
            "uv": round(float(d.get("uv")), 1) if d.get("uv") is not None else None,
        }

    # WeatherLink Live (ISS sensor_type 53/55/etc., bar 242, indoor 243)
    iss = None
    for st in (53, 55, 50, 51, 52, 43, 45):
        if st in by_type:
            iss = by_type[st]
            break
    if iss is None:
        for s in sensors:
            data = s.get("data") or []
            if data and "temp" in data[0] and "hum" in data[0]:
                iss = data[0]
                break

    bar_d = by_type.get(242, {})
    in_d = by_type.get(243, {})
    iss = iss or {}

    ts = iss.get("ts") or bar_d.get("ts") or int(time.time())
    dt = datetime.fromtimestamp(ts, tz=tz)

    temp_c = f_to_c(iss.get("temp"))
    hum = iss.get("hum")
    wind_spd = mph_to_kmh(iss.get("wind_speed_last"))
    wind_deg = iss.get("wind_dir_last")
    wind_gust = mph_to_kmh(iss.get("wind_speed_hi_last_10_min"))
    bar_raw = bar_d.get("bar_sea_level") if bar_d.get("bar_sea_level") is not None else bar_d.get("bar_absolute")
    bar_hpa = inhg_to_hpa(bar_raw)

    return {
        "ts": ts,
        "station_date": dt.strftime("%d/%m/%Y"),
        "station_time": dt.strftime("%H:%M"),
        "is_wlip": False,
        "temp_out": round(temp_c, 1) if temp_c is not None else None,
        "hum_out": round(float(hum), 0) if hum is not None else None,
        "dew_point": round(f_to_c(iss.get("dew_point")), 1) if iss.get("dew_point") is not None else None,
        "heat_index": round(f_to_c(iss.get("heat_index")), 1) if iss.get("heat_index") is not None else None,
        "wind_chill": round(f_to_c(iss.get("wind_chill")), 1) if iss.get("wind_chill") is not None else None,
        "thw_index": round(f_to_c(iss.get("thw_index")), 1) if iss.get("thw_index") is not None else None,
        "thsw_index": round(f_to_c(iss.get("thsw_index")), 1) if iss.get("thsw_index") is not None else None,
        "temp_in": round(f_to_c(in_d.get("temp_in")), 1) if in_d.get("temp_in") is not None else None,
        "hum_in": round(float(in_d.get("hum_in")), 0) if in_d.get("hum_in") is not None else None,
        "wind_speed": round(wind_spd, 1) if wind_spd is not None else 0.0,
        "wind_speed_10m": round(mph_to_kmh(iss.get("wind_speed_avg_last_10_min")) or 0.0, 1),
        "wind_gust_10m": round(wind_gust, 1) if wind_gust is not None else 0.0,
        "wind_deg": int(wind_deg) if wind_deg is not None else None,
        "wind_dir": deg_to_compass(wind_deg) if wind_deg is not None else "---",
        "bar": round(bar_hpa, 1) if bar_hpa is not None else None,
        "bar_trend": bar_trend_text(bar_d.get("bar_trend"), is_wlip=False),
        "rain_day": round(float(iss.get("rainfall_daily_mm") or 0.0), 1),
        "rain_rate": round(float(iss.get("rain_rate_last_mm") or 0.0), 1),
        "rain_storm": round(float(iss.get("rain_storm_mm") or 0.0), 1),
        "rain_month": round(float(iss.get("rainfall_monthly_mm") or 0.0), 1),
        "rain_year": round(float(iss.get("rainfall_year_mm") or 0.0), 1),
        "et_day": None,
        "et_month": None,
        "et_year": None,
        "solar_rad": round(float(iss.get("solar_rad")), 0) if iss.get("solar_rad") is not None else None,
        "uv": round(float(iss.get("uv_index")), 1) if iss.get("uv_index") is not None else None,
    }


def parse_historic_records(payload, tz):
    """
    Convierte los registros de /v2/historic/{station_id} en una lista unificada de intervalos métricos.
    Soporta WeatherLink Live (53+242+243) y WeatherLinkIP (34).
    """
    sensors = payload.get("sensors", [])
    by_ts = {}

    def ensure_slot(ts):
        if ts not in by_ts:
            dt = datetime.fromtimestamp(ts, tz=tz)
            by_ts[ts] = {
                "ts": ts,
                "dt_iso": dt.strftime("%Y-%m-%d %H:%M"),
                "date_str": dt.strftime("%d/%m/%y"),
                "time_str": dt.strftime("%H:%M"),
                "arch_int": 15,
            }
        return by_ts[ts]

    for s in sensors:
        st = s.get("sensor_type")
        data = s.get("data") or []
        if not data:
            continue

        if st == 34:
            # WeatherLinkIP archive (data_structure_type 4)
            for r in data:
                ts = r.get("ts")
                if not ts:
                    continue
                slot = ensure_slot(ts)
                arch_min = int((r.get("arch_int") or 1800) / 60)
                slot["arch_int"] = arch_min
                t_avg = f_to_c(r.get("temp_out") if r.get("temp_out") is not None else r.get("temp_avg"))
                t_hi = f_to_c(r.get("temp_out_hi") if r.get("temp_out_hi") is not None else r.get("temp_hi"))
                t_lo = f_to_c(r.get("temp_out_lo") if r.get("temp_out_lo") is not None else r.get("temp_lo"))
                slot["temp_out"] = t_avg
                slot["temp_hi"] = t_hi if t_hi is not None else t_avg
                slot["temp_lo"] = t_lo if t_lo is not None else t_avg
                slot["hum_out"] = r.get("hum_out")
                slot["dew_point"] = f_to_c(r.get("dew_point"))
                slot["wind_speed"] = mph_to_kmh(r.get("wind_speed_avg"))
                wdir = r.get("wind_dir_of_prevail")
                slot["wind_dir_deg"] = wdir
                slot["wind_dir"] = deg_to_compass(wdir)
                slot["wind_hi"] = mph_to_kmh(r.get("wind_speed_hi"))
                whdir = r.get("wind_dir_hi")
                slot["wind_hi_dir"] = deg_to_compass(whdir if whdir is not None else wdir)
                slot["wind_chill"] = f_to_c(r.get("wind_chill"))
                slot["heat_index"] = f_to_c(r.get("heat_index"))
                slot["thw_index"] = f_to_c(r.get("thw_index"))
                slot["thsw_index"] = f_to_c(r.get("thsw_index"))
                slot["bar"] = inhg_to_hpa(r.get("bar"))
                slot["rain_mm"] = float(r.get("rain_mm") if r.get("rain_mm") is not None else (in_to_mm(r.get("rain_in")) or 0.0))
                slot["rain_rate_mm"] = float(r.get("rain_rate_hi_mm") or 0.0)
                slot["solar_rad"] = r.get("solar_rad_avg")
                slot["solar_energy"] = r.get("solar_energy")
                slot["solar_rad_hi"] = r.get("solar_rad_hi")
                slot["uv"] = r.get("uv_index_avg")
                slot["uv_dose"] = r.get("uv_dose")
                slot["uv_hi"] = r.get("uv_index_hi")
                slot["et_mm"] = in_to_mm(r.get("et")) or 0.0
                slot["temp_in"] = f_to_c(r.get("temp_in"))
                slot["hum_in"] = r.get("hum_in")
                slot["wind_samples"] = r.get("wind_num_samples")
                slot["reception"] = r.get("reception")

        elif st in (53, 55, 50, 51, 52, 43, 45):
            for r in data:
                ts = r.get("ts")
                if not ts:
                    continue
                slot = ensure_slot(ts)
                arch_min = int((r.get("arch_int") or 900) / 60)
                slot["arch_int"] = arch_min
                t_avg = f_to_c(r.get("temp_avg") if r.get("temp_avg") is not None else r.get("temp_last"))
                t_hi = f_to_c(r.get("temp_hi"))
                t_lo = f_to_c(r.get("temp_lo"))
                slot["temp_out"] = t_avg
                slot["temp_hi"] = t_hi if t_hi is not None else t_avg
                slot["temp_lo"] = t_lo if t_lo is not None else t_avg
                slot["hum_out"] = r.get("hum_last")
                slot["hum_hi"] = r.get("hum_hi")
                slot["hum_lo"] = r.get("hum_lo")
                slot["dew_point"] = f_to_c(r.get("dew_point_last"))
                slot["wind_speed"] = mph_to_kmh(r.get("wind_speed_avg"))
                wdir = r.get("wind_dir_of_prevail")
                slot["wind_dir_deg"] = wdir
                slot["wind_dir"] = deg_to_compass(wdir)
                slot["wind_hi"] = mph_to_kmh(r.get("wind_speed_hi"))
                whdir = r.get("wind_speed_hi_dir")
                slot["wind_hi_dir"] = deg_to_compass(whdir if whdir is not None else wdir)
                slot["wind_chill"] = f_to_c(r.get("wind_chill_last"))
                slot["heat_index"] = f_to_c(r.get("heat_index_last"))
                slot["thw_index"] = f_to_c(r.get("thw_index_last"))
                slot["thsw_index"] = f_to_c(r.get("thsw_index_last"))
                slot["rain_mm"] = float(r.get("rainfall_mm") if r.get("rainfall_mm") is not None else (in_to_mm(r.get("rainfall_in")) or 0.0))
                slot["rain_rate_mm"] = float(r.get("rain_rate_hi_mm") or 0.0)
                slot["solar_rad"] = r.get("solar_rad_avg")
                slot["solar_energy"] = r.get("solar_energy")
                slot["solar_rad_hi"] = r.get("solar_rad_hi")
                slot["uv"] = r.get("uv_index_avg")
                slot["uv_dose"] = r.get("uv_dose")
                slot["uv_hi"] = r.get("uv_index_hi")
                slot["et_mm"] = in_to_mm(r.get("et")) or 0.0
                slot["reception"] = r.get("reception")
                slot["wind_samples"] = r.get("good_packets_streak")

        elif st == 242:
            for r in data:
                ts = r.get("ts")
                if not ts:
                    continue
                slot = ensure_slot(ts)
                bar_raw = r.get("bar_sea_level") if r.get("bar_sea_level") is not None else r.get("bar_absolute")
                slot["bar"] = inhg_to_hpa(bar_raw)

        elif st == 243:
            for r in data:
                ts = r.get("ts")
                if not ts:
                    continue
                slot = ensure_slot(ts)
                slot["temp_in"] = f_to_c(r.get("temp_in_last"))
                slot["hum_in"] = r.get("hum_in_last")
                slot["dew_in"] = f_to_c(r.get("dew_point_in"))
                slot["heat_in"] = f_to_c(r.get("heat_index_in"))

    # Filtrar slots sin temperatura exterior ni lluvia (ej. sólo health)
    records = [
        v for v in by_ts.values()
        if v.get("temp_out") is not None or v.get("bar") is not None
    ]
    records.sort(key=lambda x: x["ts"])
    return records


def current_to_archive_record(cur, prev_rec, tz):
    """Convierte un paquete current en un registro de archivo (fallback si historic viene vacío)."""
    ts = cur["ts"]
    dt = datetime.fromtimestamp(ts, tz=tz)
    rain_inc = 0.0
    if prev_rec is not None and prev_rec.get("date_str") == dt.strftime("%d/%m/%y"):
        prev_day_rain = prev_rec.get("_rain_day_cum", 0.0) or 0.0
        rain_inc = max(0.0, round((cur.get("rain_day") or 0.0) - prev_day_rain, 2))
    else:
        rain_inc = round(cur.get("rain_day") or 0.0, 2)

    et_inc = 0.0
    if cur.get("et_day") is not None:
        if prev_rec is not None and prev_rec.get("date_str") == dt.strftime("%d/%m/%y"):
            prev_day_et = prev_rec.get("_et_day_cum", 0.0) or 0.0
            et_inc = max(0.0, round((cur.get("et_day") or 0.0) - prev_day_et, 3))
        else:
            et_inc = round(cur.get("et_day") or 0.0, 3)

    t = cur.get("temp_out")
    return {
        "ts": ts,
        "dt_iso": dt.strftime("%Y-%m-%d %H:%M"),
        "date_str": dt.strftime("%d/%m/%y"),
        "time_str": dt.strftime("%H:%M"),
        "arch_int": 30,
        "temp_out": t,
        "temp_hi": t,
        "temp_lo": t,
        "hum_out": cur.get("hum_out"),
        "dew_point": cur.get("dew_point"),
        "wind_speed": cur.get("wind_speed"),
        "wind_dir_deg": cur.get("wind_deg"),
        "wind_dir": cur.get("wind_dir") or "---",
        "wind_hi": cur.get("wind_gust_10m") or cur.get("wind_speed"),
        "wind_hi_dir": cur.get("wind_dir") or "---",
        "wind_chill": cur.get("wind_chill"),
        "heat_index": cur.get("heat_index"),
        "thw_index": cur.get("thw_index") or cur.get("heat_index"),
        "thsw_index": cur.get("thsw_index") or cur.get("heat_index"),
        "bar": cur.get("bar"),
        "rain_mm": rain_inc,
        "rain_rate_mm": cur.get("rain_rate") or 0.0,
        "solar_rad": cur.get("solar_rad"),
        "solar_energy": None,
        "solar_rad_hi": cur.get("solar_rad"),
        "uv": cur.get("uv"),
        "uv_dose": None,
        "uv_hi": cur.get("uv"),
        "et_mm": et_inc,
        "temp_in": cur.get("temp_in"),
        "hum_in": cur.get("hum_in"),
        "_from_current": True,
        "_rain_day_cum": cur.get("rain_day") or 0.0,
        "_et_day_cum": cur.get("et_day") or 0.0,
    }


def summarize_day(date_str_iso, recs, tz):
    """Resume una lista de registros de un mismo día calendario (YYYY-MM-DD)."""
    if not recs:
        return None
    recs = sorted(recs, key=lambda r: r["ts"])

    temps_mean = [r["temp_out"] for r in recs if r.get("temp_out") is not None]
    if not temps_mean:
        return None

    # Extremos térmicos con hora
    max_t = -999.0
    max_t_time = "--"
    min_t = 999.0
    min_t_time = "--"
    heat_dd = 0.0
    cool_dd = 0.0

    for r in recs:
        arch_min = r.get("arch_int") or 15
        dt_frac = arch_min / 1440.0
        tm = r.get("temp_out")
        th = r.get("temp_hi") if r.get("temp_hi") is not None else tm
        tl = r.get("temp_lo") if r.get("temp_lo") is not None else tm
        if th is not None and th > max_t:
            max_t = th
            max_t_time = r["time_str"]
        if tl is not None and tl < min_t:
            min_t = tl
            min_t_time = r["time_str"]
        if tm is not None:
            if tm < 18.3:
                heat_dd += (18.3 - tm) * dt_frac
            elif tm > 18.3:
                cool_dd += (tm - 18.3) * dt_frac

    hums = [r["hum_out"] for r in recs if r.get("hum_out") is not None]
    hum_his = [r.get("hum_hi", r.get("hum_out")) for r in recs if r.get("hum_hi", r.get("hum_out")) is not None]
    hum_los = [r.get("hum_lo", r.get("hum_out")) for r in recs if r.get("hum_lo", r.get("hum_out")) is not None]
    bars = [r["bar"] for r in recs if r.get("bar") is not None]

    # Lluvia y ET (si son snapshots de current, usar acumulado máximo reportado)
    has_cum_rain = any("_rain_day_cum" in r for r in recs) and all(r.get("_from_current") for r in recs)
    if has_cum_rain:
        rain_total = max((r.get("_rain_day_cum") or 0.0) for r in recs)
        et_total = max((r.get("_et_day_cum") or 0.0) for r in recs)
    else:
        rain_total = sum((r.get("rain_mm") or 0.0) for r in recs)
        et_total = sum((r.get("et_mm") or 0.0) for r in recs)

    rain_rate_max = max(((r.get("rain_rate_mm") or 0.0) for r in recs), default=0.0)
    solar_vals = [r.get("solar_rad_hi") if r.get("solar_rad_hi") is not None else r.get("solar_rad") for r in recs]
    solar_vals = [s for s in solar_vals if s is not None]

    winds = [r["wind_speed"] for r in recs if r.get("wind_speed") is not None]
    gust_max = -1.0
    gust_time = "--"
    for r in recs:
        g = r.get("wind_hi") if r.get("wind_hi") is not None else r.get("wind_speed")
        if g is not None and g > gust_max:
            gust_max = g
            gust_time = r["time_str"]

    dom_dir = dominant_direction([(r.get("wind_dir_deg"), r.get("wind_speed")) for r in recs])

    return {
        "fecha": date_str_iso,
        "temp_media": round(sum(temps_mean) / len(temps_mean), 1),
        "temp_max": round(max_t, 1) if max_t > -900 else None,
        "hora_max": max_t_time,
        "temp_min": round(min_t, 1) if min_t < 900 else None,
        "hora_min": min_t_time,
        "hum_media": round(sum(hums) / len(hums), 1) if hums else None,
        "hum_max": round(max(hum_his), 1) if hum_his else None,
        "hum_min": round(min(hum_los), 1) if hum_los else None,
        "presion_med": round(sum(bars) / len(bars), 1) if bars else None,
        "lluvia_mm": round(rain_total, 1),
        "lluvia_max_intensidad": round(rain_rate_max, 1),
        "rad_solar_max": round(max(solar_vals), 0) if solar_vals else None,
        "et_mm": round(et_total, 2),
        "viento_med": round(sum(winds) / len(winds), 1) if winds else 0.0,
        "rafaga_max": round(gust_max, 1) if gust_max >= 0 else 0.0,
        "hora_rafaga": gust_time,
        "dir_dom": dom_dir,
        "grados_calor": round(heat_dd, 1),
        "grados_frio": round(cool_dd, 1),
        "registros": len(recs),
    }


def fmt_num(val, fmt_spec, default="---"):
    if val is None:
        return default
    try:
        return format(float(val), fmt_spec)
    except (TypeError, ValueError):
        return default


def export_downld(records, txt_path, csv_path, xlsx_path, station_title, report_label):
    """Genera downldXX.txt (formato exacto Davis), downldXX.csv y downldXX.xlsx."""
    hdr1 = "                 Temp.  Temp.  Temp.  Hum.   Pto.   Vel.   Dir.   Rec.  Vel.  Dir.  Sens.   Ind.   Ind.  Indice                  Int.    Rad. Energía  Max.Rad. Grad.D. Grad.D.  Temp.  Hum.  Rocío  In.Cal.  EMC     Dens.           Muest   Tx   Recep.  Int."
    hdr2 = "  Date    Time    Ext.   Máx.   Mín.  Ext.  Rocío Viento Viento Viento  Máx.  Max.  Term.  Calor   THW    THSW    Bar   Lluvia  Lluvia  Solar   Solar    Solar   Calor    Frío    Int.  Int.   Int.   Int.    Int.  Int.Aire   ET    Viento Viento   ISS   Arc."
    sep  = "-" * 257

    txt_lines = [hdr1, hdr2, sep]
    rows_table = []

    for r in records:
        t_out = fmt_num(r.get("temp_out"), ".1f")
        t_hi = fmt_num(r.get("temp_hi"), ".1f")
        t_lo = fmt_num(r.get("temp_lo"), ".1f")
        hum = fmt_num(r.get("hum_out"), ".0f")
        dew = fmt_num(r.get("dew_point"), ".1f")
        wspd = fmt_num(r.get("wind_speed"), ".1f")
        wdir = r.get("wind_dir") or "---"
        arch_hr = (r.get("arch_int") or 15) / 60.0
        wrun = fmt_num((r.get("wind_speed") or 0.0) * arch_hr, ".2f") if r.get("wind_speed") is not None else "---"
        whi = fmt_num(r.get("wind_hi"), ".1f")
        whdir = r.get("wind_hi_dir") or "---"
        wchill = fmt_num(r.get("wind_chill"), ".1f")
        heat = fmt_num(r.get("heat_index"), ".1f")
        thw = fmt_num(r.get("thw_index") if r.get("thw_index") is not None else r.get("heat_index"), ".1f")
        thsw = fmt_num(r.get("thsw_index") if r.get("thsw_index") is not None else r.get("heat_index"), ".1f")
        bar = fmt_num(r.get("bar"), ".1f")
        rain = fmt_num(r.get("rain_mm") or 0.0, ".2f")
        rrate = fmt_num(r.get("rain_rate_mm") or 0.0, ".1f")
        sol = fmt_num(r.get("solar_rad"), ".0f")
        sol_e = fmt_num(r.get("solar_energy"), ".2f")
        sol_hi = fmt_num(r.get("solar_rad_hi"), ".0f")
        uv = fmt_num(r.get("uv"), ".1f")
        uv_d = fmt_num(r.get("uv_dose"), ".2f")
        uv_hi = fmt_num(r.get("uv_hi"), ".1f")
        tm = r.get("temp_out")
        dt_frac = (r.get("arch_int") or 15) / 1440.0
        hdd = fmt_num((18.3 - tm) * dt_frac if (tm is not None and tm < 18.3) else 0.0, ".3f")
        cdd = fmt_num((tm - 18.3) * dt_frac if (tm is not None and tm > 18.3) else 0.0, ".3f")
        tin = fmt_num(r.get("temp_in"), ".1f")
        hin = fmt_num(r.get("hum_in"), ".0f")
        din = fmt_num(r.get("dew_in"), ".1f")
        heatin = fmt_num(r.get("heat_in"), ".1f")
        emc = "---"
        adens = "---"
        et = fmt_num(r.get("et_mm") or 0.0, ".2f")
        wsamp = str(r.get("wind_samples") if r.get("wind_samples") is not None else "---")
        txid = "1"
        recp = fmt_num(r.get("reception"), ".1f")
        aint = str(r.get("arch_int") or 15)

        line = (
            f"{r['date_str']:<8s} {r['time_str']:>6s}  "
            f"{t_out:>5s}  {t_hi:>5s}  {t_lo:>5s}  {hum:>4s}  {dew:>5s}  "
            f"{wspd:>5s}  {wdir:>5s}  {wrun:>5s}  {whi:>5s}  {whdir:>4s}  "
            f"{wchill:>5s}  {heat:>5s}  {thw:>5s}  {thsw:>5s}  {bar:>6s}  "
            f"{rain:>5s}  {rrate:>5s}  {sol:>5s}  {sol_e:>7s}  {sol_hi:>6s}  "
            f"{hdd:>6s}  {cdd:>6s}  {tin:>5s}  {hin:>4s}  {din:>5s}  {heatin:>5s}  "
            f"{emc:>5s}  {adens:>7s}  {et:>6s}  {wsamp:>5s}  {txid:>3s}  {recp:>5s}  {aint:>3s}"
        )
        txt_lines.append(line)

        rows_table.append([
            r["date_str"], r["time_str"], t_out, t_hi, t_lo, hum, dew,
            wspd, wdir, wrun, whi, whdir, wchill,
            heat, thw, thsw, bar, rain, rrate,
            sol, sol_e, sol_hi, uv, uv_d, uv_hi,
            hdd, cdd, tin, hin, din, heatin,
            emc, adens, et, wsamp, txid, recp, aint
        ])

    with open(txt_path, "w", encoding="latin-1", errors="replace") as f:
        f.write("\n".join(txt_lines) + "\n")

    df = pd.DataFrame(rows_table, columns=COL_NAMES_DOWNLD)
    df.to_csv(csv_path, index=False, na_rep="", encoding="utf-8-sig")

    # Exportar Excel formateado (mismo estilo institucional que parse_data.py)
    header_fill = PatternFill(start_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    zebra_fill = PatternFill(start_color="F2F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9")
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Datos Meteorológicos"
    last_col_letter = get_column_letter(len(df.columns))
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = f"Estación Meteorológica {station_title} - Reporte {report_label}"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in df.iterrows():
        row_num = r_idx + 4
        fill = zebra_fill if r_idx % 2 == 1 else PatternFill(fill_type=None)
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=row_num, column=c_idx)
            val_str = str(val).strip() if pd.notna(val) else ""
            if val_str in ("---", ""):
                cell.value = ""
            else:
                try:
                    num_val = float(val_str)
                    cell.value = num_val
                    cell.number_format = "0.0" if "." in val_str else "0"
                except (ValueError, TypeError):
                    cell.value = val_str
            cell.font = data_font
            if fill.fill_type:
                cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = 13
    ws.freeze_panes = "A4"
    wb.save(xlsx_path)


def format_dms(deg_val, is_lat=True):
    hemi = ("S" if deg_val < 0 else "N") if is_lat else ("W" if deg_val < 0 else "E")
    v = abs(float(deg_val))
    d = int(v)
    m_full = (v - d) * 60.0
    m = int(m_full)
    s = int(round((m_full - m) * 60.0))
    if s == 60:
        m += 1
        s = 0
    if m == 60:
        d += 1
        m = 0
    return f"{d:2d}° {m:02d}' {s:02d}\" {hemi}"


def build_noaamo_text(year, month, days_list, cfg):
    """Genera el texto exacto de NOAAMO.TXT compatible con resumen.html y generar_pdf_noaa.py."""
    mon_abbr = MONTH_ABBR_EN[month]
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)

    lines = [
        f"                   MONTHLY CLIMATOLOGICAL SUMMARY for {mon_abbr}. {year}",
        "",
        f"NAME: {name}   CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "                   TEMPERATURE (°C), RAIN  (mm), WIND SPEED (km/hr)",
        "",
        "                                      HEAT  COOL        AVG",
        "    MEAN                              DEG   DEG         WIND                 DOM",
        "DAY TEMP  HIGH   TIME   LOW    TIME   DAYS  DAYS  RAIN  SPEED HIGH   TIME    DIR",
        "------------------------------------------------------------------------------------",
    ]

    days_sorted = sorted(days_list, key=lambda x: x["fecha"])
    t_means, t_his, t_los, rains, w_avgs, w_his, dirs = [], [], [], [], [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    abs_hi, abs_hi_day = -999.0, 1
    abs_lo, abs_lo_day = 999.0, 1
    abs_w_hi, abs_w_day = -1.0, 1
    max_rain, max_rain_date = 0.0, ""
    c_ge32, c_le0_max, c_le0_min, c_lem18 = 0, 0, 0, 0
    r_02, r_2, r_20 = 0, 0, 0

    for d in days_sorted:
        day_num = int(d["fecha"].split("-")[2])
        tm = d["temp_media"]
        th = d["temp_max"] if d["temp_max"] is not None else tm
        tl = d["temp_min"] if d["temp_min"] is not None else tm
        th_t = d.get("hora_max") or "--"
        tl_t = d.get("hora_min") or "--"
        hdd = d.get("grados_calor") or 0.0
        cdd = d.get("grados_frio") or 0.0
        rn = d.get("lluvia_mm") or 0.0
        wa = d.get("viento_med") or 0.0
        wh = d.get("rafaga_max") or 0.0
        wh_t = d.get("hora_rafaga") or "--"
        wdir = d.get("dir_dom") or "---"

        lines.append(
            f"{day_num:2d}  {tm:4.1f}  {th:4.1f}  {th_t:>6s}  {tl:4.1f}  {tl_t:>6s}  "
            f"{hdd:4.1f}  {cdd:4.1f}  {rn:4.1f}  {wa:4.1f}  {wh:4.1f}  {wh_t:>6s}  {wdir:>4s}"
        )

        t_means.append(tm)
        t_his.append(th)
        t_los.append(tl)
        rains.append(rn)
        w_avgs.append(wa)
        w_his.append(wh)
        if wdir != "---":
            dirs.append(wdir)

        tot_hdd += hdd
        tot_cdd += cdd
        if th > abs_hi:
            abs_hi, abs_hi_day = th, day_num
        if tl < abs_lo:
            abs_lo, abs_lo_day = tl, day_num
        if wh > abs_w_hi:
            abs_w_hi, abs_w_day = wh, day_num
        if rn > max_rain:
            max_rain = rn
            max_rain_date = f"{day_num:02d}/{month:02d}/{str(year)[-2:]}"

        if th >= 32.0:
            c_ge32 += 1
        if th <= 0.0:
            c_le0_max += 1
        if tl <= 0.0:
            c_le0_min += 1
        if tl <= -18.0:
            c_lem18 += 1
        if rn > 0.2:
            r_02 += 1
        if rn > 2.0:
            r_2 += 1
        if rn > 20.0:
            r_20 += 1

    lines.append("-------------------------------------------------------------------------------------")

    if t_means:
        mean_all = sum(t_means) / len(t_means)
        sum_rain = sum(rains)
        mean_w = sum(w_avgs) / len(w_avgs)
        dom_mo = max(set(dirs), key=dirs.count) if dirs else "---"
        lines.append(
            f"    {mean_all:4.1f}  {abs_hi:4.1f}    {abs_hi_day:2d}    {abs_lo:4.1f}    {abs_lo_day:2d}    "
            f"{tot_hdd:4.1f} {tot_cdd:5.1f}  {sum_rain:4.1f}  {mean_w:4.1f}  {abs_w_hi:4.1f}    {abs_w_day:2d}    {dom_mo:>4s}"
        )
    else:
        lines.append("    --    --      --    --      --     0.0   0.0   0.0   0.0   0.0     --     ---")

    lines.append("")
    lines.append(f"Max >=  32.0: {c_ge32:2d}")
    lines.append(f"Max <=   0.0: {c_le0_max:2d}")
    lines.append(f"Min <=   0.0: {c_le0_min:2d}")
    lines.append(f"Min <= -18.0: {c_lem18:2d}")
    max_rain_txt = f"{max_rain:.2f} ON {max_rain_date}" if max_rain > 0 else "0.00 ON --"
    lines.append(f"Max Rain: {max_rain_txt}")
    lines.append(f"Days of Rain: {r_02} (> .2 mm) {r_2} (> 2 mm) {r_20} (> 20 mm)")
    lines.append("Heat Base:  18.3  Cool Base:  18.3  Method: Integration")
    return "\n".join(lines) + "\n"


def build_noaayr_text(year, all_days, cfg):
    """Genera el texto exacto de NOAAYR.TXT compatible con resumen.html e index.html."""
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)
    yr2 = year % 100

    by_mo = {m: [] for m in range(1, 13)}
    for d in all_days:
        parts = d["fecha"].split("-")
        if int(parts[0]) == year:
            by_mo[int(parts[1])].append(d)

    temp_lines = [
        "                            ANNUAL CLIMATOLOGICAL SUMMARY",
        "",
        f"NAME: {name}  CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "               TEMPERATURE (°C), HEAT BASE 18.3, COOL BASE 18.3",
        "                          DEP.  HEAT  COOL                                          ",
        "        MEAN  MEAN        FROM  DEG   DEG                        MAX  MAX  MIN  MIN ",
        " YR MO  MAX   MIN   MEAN  NORM  DAYS  DAYS  HI  DATE  LOW  DATE  >=32 <=0  <=0  <=-18 ",
        "------------------------------------------------------------------------------------",
    ]
    rain_lines = [
        "",
        "                                PRECIPITATION (mm)",
        "",
        "               DEP.   MAX        DAYS OF RAIN ",
        "               FROM   OBS.          OVER",
        " YR MO  TOTAL  NORM   DAY  DATE  .2   2   20",
        "---------------------------------------------",
    ]
    wind_lines = [
        "",
        "                                WIND SPEED (km/hr)",
        "                          DOM",
        " YR MO   AVG.  HI   DATE  DIR",
        "---------------------------------",
    ]

    all_m_max, all_m_min, all_m_mean = [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    yr_hi, yr_hi_mo = -999.0, "--"
    yr_lo, yr_lo_mo = 999.0, "--"
    yr_c32, yr_c0max, yr_c0min, yr_cm18 = 0, 0, 0, 0

    yr_rain_tot = 0.0
    yr_rain_max, yr_rain_mo = 0.0, "--"
    yr_r02, yr_r2, yr_r20 = 0, 0, 0

    yr_w_avgs, yr_w_dirs = [], []
    yr_w_hi, yr_w_mo = -1.0, "--"

    for m in range(1, 13):
        ds = sorted(by_mo[m], key=lambda x: x["fecha"])
        if not ds:
            temp_lines.append(f" {yr2:02d} {m:2d}")
            rain_lines.append(f" {yr2:02d} {m:2d}")
            wind_lines.append(f" {yr2:02d} {m:2d}")
            continue

        m_max = sum(d["temp_max"] for d in ds if d["temp_max"] is not None) / len(ds)
        m_min = sum(d["temp_min"] for d in ds if d["temp_min"] is not None) / len(ds)
        m_mean = sum(d["temp_media"] for d in ds) / len(ds)
        m_hdd = sum(d.get("grados_calor") or 0.0 for d in ds)
        m_cdd = sum(d.get("grados_frio") or 0.0 for d in ds)

        hi_d = max(ds, key=lambda d: d["temp_max"] if d["temp_max"] is not None else -999)
        lo_d = min(ds, key=lambda d: d["temp_min"] if d["temp_min"] is not None else 999)
        hi_day = int(hi_d["fecha"].split("-")[2])
        lo_day = int(lo_d["fecha"].split("-")[2])

        c32 = sum(1 for d in ds if (d["temp_max"] or -99) >= 32.0)
        c0max = sum(1 for d in ds if (d["temp_max"] or 99) <= 0.0)
        c0min = sum(1 for d in ds if (d["temp_min"] or 99) <= 0.0)
        cm18 = sum(1 for d in ds if (d["temp_min"] or 99) <= -18.0)

        temp_lines.append(
            f" {yr2:02d} {m:2d}  {m_max:4.1f}  {m_min:4.1f}  {m_mean:4.1f}   0.0  "
            f"{round(m_hdd):4d}  {round(m_cdd):4d}  {hi_d['temp_max']:4.1f}  {hi_day:2d}  "
            f"{lo_d['temp_min']:4.1f}  {lo_day:2d}  {c32:3d}  {c0max:3d}  {c0min:3d}  {cm18:3d}"
        )

        all_m_max.append(m_max)
        all_m_min.append(m_min)
        all_m_mean.append(m_mean)
        tot_hdd += m_hdd
        tot_cdd += m_cdd
        if hi_d["temp_max"] > yr_hi:
            yr_hi, yr_hi_mo = hi_d["temp_max"], MONTH_ABBR_EN[m]
        if lo_d["temp_min"] < yr_lo:
            yr_lo, yr_lo_mo = lo_d["temp_min"], MONTH_ABBR_EN[m]
        yr_c32 += c32
        yr_c0max += c0max
        yr_c0min += c0min
        yr_cm18 += cm18

        # Precipitación
        rn_tot = sum(d.get("lluvia_mm") or 0.0 for d in ds)
        rn_d = max(ds, key=lambda d: d.get("lluvia_mm") or 0.0)
        rn_max = rn_d.get("lluvia_mm") or 0.0
        rn_day = int(rn_d["fecha"].split("-")[2])
        r02 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 0.2)
        r2 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 2.0)
        r20 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 20.0)

        rain_lines.append(
            f" {yr2:02d} {m:2d} {rn_tot:5.1f}    0.0  {rn_max:4.1f}  {rn_day:3d}   {r02:2d}   {r2:2d}   {r20:2d}"
        )

        yr_rain_tot += rn_tot
        if rn_max > yr_rain_max:
            yr_rain_max, yr_rain_mo = rn_max, MONTH_ABBR_EN[m]
        yr_r02 += r02
        yr_r2 += r2
        yr_r20 += r20

        # Viento
        w_avg = sum(d.get("viento_med") or 0.0 for d in ds) / len(ds)
        wh_d = max(ds, key=lambda d: d.get("rafaga_max") or 0.0)
        wh_val = wh_d.get("rafaga_max") or 0.0
        wh_day = int(wh_d["fecha"].split("-")[2])
        dirs_m = [d.get("dir_dom") for d in ds if d.get("dir_dom") and d.get("dir_dom") != "---"]
        dom_m = max(set(dirs_m), key=dirs_m.count) if dirs_m else "---"

        wind_lines.append(f" {yr2:02d} {m:2d}  {w_avg:4.1f}  {wh_val:4.1f}  {wh_day:3d}  {dom_m:>4s}")

        yr_w_avgs.append(w_avg)
        if dom_m != "---":
            yr_w_dirs.append(dom_m)
        if wh_val > yr_w_hi:
            yr_w_hi, yr_w_mo = wh_val, MONTH_ABBR_EN[m]

    temp_lines.append("------------------------------------------------------------------------------------")
    if all_m_mean:
        temp_lines.append(
            f"        {sum(all_m_max)/len(all_m_max):4.1f}  {sum(all_m_min)/len(all_m_min):4.1f}  "
            f"{sum(all_m_mean)/len(all_m_mean):4.1f}   0.0  {round(tot_hdd):4d}  {round(tot_cdd):4d}  "
            f"{yr_hi:4.1f} {yr_hi_mo:>3s}  {yr_lo:4.1f} {yr_lo_mo:>3s}   {yr_c32:2d}   {yr_c0max:2d}   {yr_c0min:2d}   {yr_cm18:2d}"
        )

    rain_lines.append("---------------------------------------------")
    if all_m_mean:
        rain_lines.append(
            f"       {yr_rain_tot:5.1f}   0.0  {yr_rain_max:4.1f}  {yr_rain_mo:>3s}  {yr_r02:3d}  {yr_r2:3d}  {yr_r20:3d}"
        )

    wind_lines.append("---------------------------------")
    if yr_w_avgs:
        dom_yr = max(set(yr_w_dirs), key=yr_w_dirs.count) if yr_w_dirs else "---"
        wind_lines.append(
            f"        {sum(yr_w_avgs)/len(yr_w_avgs):4.1f}  {max(0.0, yr_w_hi):4.1f}  {yr_w_mo:>3s}  {dom_yr:>4s}"
        )

    return "\n".join(temp_lines + rain_lines + wind_lines) + "\n"


def save_daily_files(daily_map):
    days_sorted = sorted(daily_map.values(), key=lambda x: x["fecha"])
    with open(BASE_DIR / "datos_diarios.json", "w", encoding="utf-8") as f:
        json.dump(days_sorted, f, indent=2, ensure_ascii=False)

    cols = [
        "fecha", "temp_media", "temp_max", "hora_max", "temp_min", "hora_min",
        "hum_media", "hum_max", "hum_min", "presion_med", "lluvia_mm",
        "lluvia_max_intensidad", "rad_solar_max", "et_mm", "viento_med",
        "rafaga_max", "hora_rafaga", "dir_dom", "grados_calor", "grados_frio", "registros"
    ]
    df = pd.DataFrame(days_sorted, columns=cols)
    df.to_csv(BASE_DIR / "datos_diarios.csv", index=False, encoding="utf-8-sig")
    return days_sorted


def build_current_json(cur, daily_map, archive_records, cfg, now_local):
    today_iso = now_local.strftime("%Y-%m-%d")
    cur_ym = now_local.strftime("%Y-%m")
    cur_yr = now_local.strftime("%Y")

    days_list = list(daily_map.values())
    today_recs = [r for r in archive_records if r["dt_iso"].startswith(today_iso)]
    today_sum = daily_map.get(today_iso)

    month_days = [d for d in days_list if d["fecha"].startswith(cur_ym)]
    year_days = [d for d in days_list if d["fecha"].startswith(cur_yr)]

    # Extremos diarios de temperatura
    d_tmax = today_sum["temp_max"] if today_sum else cur.get("temp_out")
    d_tmax_t = today_sum["hora_max"] if today_sum else cur.get("station_time")
    d_tmin = today_sum["temp_min"] if today_sum else cur.get("temp_out")
    d_tmin_t = today_sum["hora_min"] if today_sum else cur.get("station_time")
    if cur.get("temp_out") is not None:
        if d_tmax is None or cur["temp_out"] > d_tmax:
            d_tmax, d_tmax_t = cur["temp_out"], cur["station_time"]
        if d_tmin is None or cur["temp_out"] < d_tmin:
            d_tmin, d_tmin_t = cur["temp_out"], cur["station_time"]

    # Mensuales / anuales de temperatura
    m_tmax = max((d["temp_max"] for d in month_days if d.get("temp_max") is not None), default=d_tmax)
    m_tmin = min((d["temp_min"] for d in month_days if d.get("temp_min") is not None), default=d_tmin)
    y_tmax = max((d["temp_max"] for d in year_days if d.get("temp_max") is not None), default=m_tmax)
    y_tmin = min((d["temp_min"] for d in year_days if d.get("temp_min") is not None), default=m_tmin)

    # Humedad diaria / mensual / anual
    d_hmax = today_sum.get("hum_max") if today_sum else cur.get("hum_out")
    d_hmin = today_sum.get("hum_min") if today_sum else cur.get("hum_out")
    d_hmax_t = "--"
    d_hmin_t = "--"
    if today_recs:
        hi_r = max((r for r in today_recs if r.get("hum_hi", r.get("hum_out")) is not None),
                   key=lambda r: r.get("hum_hi", r.get("hum_out")), default=None)
        lo_r = min((r for r in today_recs if r.get("hum_lo", r.get("hum_out")) is not None),
                   key=lambda r: r.get("hum_lo", r.get("hum_out")), default=None)
        if hi_r:
            d_hmax = round(float(hi_r.get("hum_hi", hi_r.get("hum_out"))), 0)
            d_hmax_t = hi_r["time_str"]
        if lo_r:
            d_hmin = round(float(lo_r.get("hum_lo", lo_r.get("hum_out"))), 0)
            d_hmin_t = lo_r["time_str"]

    m_hmax = max((d["hum_max"] for d in month_days if d.get("hum_max") is not None), default=d_hmax)
    m_hmin = min((d["hum_min"] for d in month_days if d.get("hum_min") is not None), default=d_hmin)
    y_hmax = max((d["hum_max"] for d in year_days if d.get("hum_max") is not None), default=m_hmax)
    y_hmin = min((d["hum_min"] for d in year_days if d.get("hum_min") is not None), default=m_hmin)

    # Presión diaria / mensual
    d_bmax, d_bmin, d_bmax_t, d_bmin_t = cur.get("bar"), cur.get("bar"), "--", "--"
    if today_recs:
        brs = [r for r in today_recs if r.get("bar") is not None]
        if brs:
            bhi = max(brs, key=lambda r: r["bar"])
            blo = min(brs, key=lambda r: r["bar"])
            d_bmax, d_bmax_t = round(bhi["bar"], 1), bhi["time_str"]
            d_bmin, d_bmin_t = round(blo["bar"], 1), blo["time_str"]
    m_bars = [d["presion_med"] for d in month_days if d.get("presion_med") is not None]
    m_bmax = round(max(m_bars + ([d_bmax] if d_bmax is not None else [])), 1) if (m_bars or d_bmax) else None
    m_bmin = round(min(m_bars + ([d_bmin] if d_bmin is not None else [])), 1) if (m_bars or d_bmin) else None

    # Viento máximo diario / mensual / anual
    d_wmax = today_sum.get("rafaga_max") if today_sum else cur.get("wind_gust_10m")
    if cur.get("wind_gust_10m") is not None and (d_wmax is None or cur["wind_gust_10m"] > d_wmax):
        d_wmax = cur["wind_gust_10m"]
    m_wmax = max((d["rafaga_max"] for d in month_days if d.get("rafaga_max") is not None), default=d_wmax)
    y_wmax = max((d["rafaga_max"] for d in year_days if d.get("rafaga_max") is not None), default=m_wmax)

    # ET y Lluvia
    et_day = cur.get("et_day") if cur.get("et_day") is not None else (today_sum.get("et_mm") if today_sum else 0.0)
    et_month = cur.get("et_month") if cur.get("et_month") is not None else round(
        sum((d.get("et_mm") or 0.0) for d in month_days), 1
    )
    rain_month = cur.get("rain_month")
    if not rain_month and month_days:
        rain_month = round(sum((d.get("lluvia_mm") or 0.0) for d in month_days), 1)
    rain_year = cur.get("rain_year")
    if not rain_year and year_days:
        rain_year = round(sum((d.get("lluvia_mm") or 0.0) for d in year_days), 1)

    sunrise, sunset = calc_sunrise_sunset(cfg["latitude"], cfg["longitude"], now_local.date(), -3.0)

    return {
        **cur,
        "sunrise": sunrise,
        "sunset": sunset,
        "low_outside_temp": d_tmin,
        "low_outside_temp_time": d_tmin_t,
        "hi_outside_temp": d_tmax,
        "hi_outside_temp_time": d_tmax_t,
        "low_monthly_outside_temp": round(m_tmin, 1) if m_tmin is not None else None,
        "hi_monthly_outside_temp": round(m_tmax, 1) if m_tmax is not None else None,
        "low_yearly_outside_temp": round(y_tmin, 1) if y_tmin is not None else None,
        "hi_yearly_outside_temp": round(y_tmax, 1) if y_tmax is not None else None,
        "low_humidity": d_hmin,
        "low_hum_time": d_hmin_t,
        "hi_humidity": d_hmax,
        "hi_hum_time": d_hmax_t,
        "low_monthly_humidity": round(m_hmin, 0) if m_hmin is not None else None,
        "hi_monthly_humidity": round(m_hmax, 0) if m_hmax is not None else None,
        "low_yearly_humidity": round(y_hmin, 0) if y_hmin is not None else None,
        "hi_yearly_humidity": round(y_hmax, 0) if y_hmax is not None else None,
        "low_barometer": d_bmin,
        "low_barometer_time": d_bmin_t,
        "hi_barometer": d_bmax,
        "hi_barometer_time": d_bmax_t,
        "low_monthly_barometer": m_bmin,
        "hi_monthly_barometer": m_bmax,
        "hi_wind_speed": round(d_wmax, 1) if d_wmax is not None else 0.0,
        "hi_monthly_wind_speed": round(m_wmax, 1) if m_wmax is not None else 0.0,
        "hi_yearly_wind_speed": round(y_wmax, 1) if y_wmax is not None else 0.0,
        "rain_month": round(rain_month or 0.0, 1),
        "rain_year": round(rain_year or 0.0, 1),
        "et_day": round(et_day or 0.0, 2),
        "et_month": round(et_month or 0.0, 1),
        "generated_at": now_local.strftime("%Y-%m-%d %H:%M:%S"),
    }


def generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=False):
    """Genera los PDFs mensuales para meses cerrados presentes en datos_diarios.json."""
    cur_ym = (now_local.year, now_local.month)
    by_ym = {}
    for d in daily_map.values():
        y, m, _ = map(int, d["fecha"].split("-"))
        by_ym.setdefault((y, m), []).append(d)

    json_path = BASE_DIR / "informes.json"
    existing = set()
    if json_path.exists():
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                for it in json.load(f):
                    existing.add((int(it["anio"]), int(it["mes"])))
        except Exception:
            pass

    for (y, m), days_list in sorted(by_ym.items()):
        if not include_current and (y, m) >= cur_ym:
            continue
        pdf_name = f"{y}_{m:02d}.pdf"
        pdf_path = BASE_DIR / pdf_name
        if (y, m) in existing and pdf_path.exists():
            continue
        noaa_txt = build_noaamo_text(y, m, days_list, cfg)
        tmp_txt = BASE_DIR / f"_tmp_noaamo_{y}_{m:02d}.txt"
        with open(tmp_txt, "w", encoding="latin-1", errors="replace") as f:
            f.write(noaa_txt)
        try:
            parsed = parse_noaa_txt(str(tmp_txt), cfg=cfg)
            generar_pdf(parsed, str(pdf_path), cfg=cfg)
            actualizar_historial_json(str(json_path), parsed, pdf_name)
        finally:
            if tmp_txt.exists():
                tmp_txt.unlink()


def run_update(days_fetch=2, include_current_pdf=False):
    load_env_file()
    cfg = load_config()
    api_key = os.environ.get("WEATHERLINK_API_KEY", "").strip()
    api_secret = os.environ.get("WEATHERLINK_API_SECRET", "").strip()
    if not api_key or not api_secret:
        raise RuntimeError(
            "Faltan las variables WEATHERLINK_API_KEY y WEATHERLINK_API_SECRET. "
            "Configuralas en Settings -> Secrets and variables -> Actions."
        )

    tz = timezone(timedelta(hours=-3))
    now_local = datetime.now(tz)
    sid = cfg["station_id"]

    print(f"[{cfg['name']}] Consultando WeatherLink v2 (station_id={sid})...")

    # 1. Cargar datos_diarios.json y archive_cache.json existentes
    daily_map = {}
    daily_path = BASE_DIR / "datos_diarios.json"
    if daily_path.exists():
        try:
            with open(daily_path, "r", encoding="utf-8") as f:
                for d in json.load(f):
                    daily_map[d["fecha"]] = d
        except Exception:
            daily_map = {}

    archive_by_ts = {}
    cache_path = BASE_DIR / "archive_cache.json"
    if cache_path.exists():
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                for r in json.load(f):
                    archive_by_ts[int(r["ts"])] = r
        except Exception:
            archive_by_ts = {}

    # 2. Consultar /v2/current/{sid}
    cur_payload = api_get(f"https://api.weatherlink.com/v2/current/{sid}?api-key={api_key}", api_secret)
    cur = parse_current_payload(cur_payload, tz)

    # 3. Consultar /v2/historic/{sid} para cubrir últimos `days_fetch` días + cualquier día faltante de los últimos 8 días
    end_dt = now_local
    dates_to_fetch = set()
    for i in range(days_fetch):
        dates_to_fetch.add((end_dt - timedelta(days=i)).date())

    # Asegurar que si archive_cache está vacío o le faltan días de los últimos 8 días, los pida
    for i in range(8):
        d_chk = (end_dt - timedelta(days=i)).date()
        d_iso = d_chk.strftime("%Y-%m-%d")
        if d_iso not in daily_map or not any(r["dt_iso"].startswith(d_iso) for r in archive_by_ts.values()):
            dates_to_fetch.add(d_chk)

    got_today_historic = False
    today_iso = now_local.strftime("%Y-%m-%d")

    for d_obj in sorted(dates_to_fetch):
        start_dt = datetime(d_obj.year, d_obj.month, d_obj.day, 0, 0, 0, tzinfo=tz)
        end_win = start_dt + timedelta(days=1)
        if end_win > now_local + timedelta(minutes=5):
            end_win = now_local
        t0 = int(start_dt.timestamp())
        t1 = int(end_win.timestamp())
        if t1 <= t0:
            continue
        try:
            hist_payload = api_get(
                f"https://api.weatherlink.com/v2/historic/{sid}?api-key={api_key}&start-timestamp={t0}&end-timestamp={t1}",
                api_secret,
            )
            recs = parse_historic_records(hist_payload, tz)
            if recs:
                for r in recs:
                    archive_by_ts[int(r["ts"])] = r
                if d_obj.strftime("%Y-%m-%d") == today_iso:
                    got_today_historic = True
            time.sleep(0.12)
        except Exception as e:
            print(f"  [WARN] Error historic {d_obj}: {e}")

    # Si no hay historic para hoy (ej. WeatherLinkIP sin archive upload activo como Sara), guardar snapshot de current
    if not got_today_historic and cur.get("temp_out") is not None:
        prev_rec = None
        if archive_by_ts:
            prev_rec = archive_by_ts[max(archive_by_ts.keys())]
        # Evitar duplicados si el timestamp es igual o menor al último ya guardado
        if prev_rec is None or cur["ts"] > prev_rec["ts"]:
            snap = current_to_archive_record(cur, prev_rec, tz)
            archive_by_ts[int(snap["ts"])] = snap

    # 4. Actualizar resumen diario para los días presentes en archive_by_ts
    recs_by_day = {}
    for r in archive_by_ts.values():
        d_iso = r["dt_iso"][:10]
        recs_by_day.setdefault(d_iso, []).append(r)

    for d_iso, day_recs in recs_by_day.items():
        # Solo recalcular si no existe o si tenemos registros completos / actuales
        summary = summarize_day(d_iso, day_recs, tz)
        if summary:
            existing = daily_map.get(d_iso)
            # No pisar un día pasado completo con pocos snapshots si ya tenía más registros
            if existing and d_iso != today_iso and existing.get("registros", 0) > summary["registros"]:
                continue
            daily_map[d_iso] = summary

    # Mantener sólo los últimos 10 días en archive_cache.json
    cutoff_10d = int((now_local - timedelta(days=10)).timestamp())
    recent_records = sorted(
        [r for r in archive_by_ts.values() if r["ts"] >= cutoff_10d],
        key=lambda x: x["ts"]
    )
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(recent_records, f, ensure_ascii=False)

    # 5. Guardar datos_diarios.json y datos_diarios.csv
    all_days = save_daily_files(daily_map)

    # 6. Exportar downld02 (48h) y downld08 (8 días)
    cutoff_2d = int((now_local - timedelta(hours=48)).timestamp())
    cutoff_8d = int((now_local - timedelta(days=8)).timestamp())
    recs_2d = [r for r in recent_records if r["ts"] >= cutoff_2d]
    recs_8d = [r for r in recent_records if r["ts"] >= cutoff_8d]

    export_downld(
        recs_2d,
        BASE_DIR / "downld02.txt",
        BASE_DIR / "downld02.csv",
        BASE_DIR / "downld02.xlsx",
        cfg["name"],
        "2 DÍAS (48 HS)",
    )
    export_downld(
        recs_8d,
        BASE_DIR / "downld08.txt",
        BASE_DIR / "downld08.csv",
        BASE_DIR / "downld08.xlsx",
        cfg["name"],
        "8 DÍAS",
    )

    # 7. Generar NOAAMO.TXT (mes actual) y NOAAYR.TXT (año actual)
    cur_ym_prefix = now_local.strftime("%Y-%m")
    cur_month_days = [d for d in all_days if d["fecha"].startswith(cur_ym_prefix)]
    noaamo_text = build_noaamo_text(now_local.year, now_local.month, cur_month_days, cfg)
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(noaamo_text)

    noaayr_text = build_noaayr_text(now_local.year, all_days, cfg)
    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(noaayr_text)

    # 8. Generar PDFs mensuales cerrados que aún no existan
    generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=include_current_pdf)

    # 9. Guardar current.json
    current_data = build_current_json(cur, daily_map, recent_records, cfg, now_local)
    with open(BASE_DIR / "current.json", "w", encoding="utf-8") as f:
        json.dump(current_data, f, indent=2, ensure_ascii=False)

    print(
        f"[OK] {cfg['name']}: Temp={current_data['temp_out']}°C | "
        f"2d={len(recs_2d)} reg | 8d={len(recs_8d)} reg | Días acumulados={len(all_days)}"
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Actualizar datos WeatherLink v2")
    parser.add_argument("--days", type=int, default=2, help="Días recientes a refrescar desde historic")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también PDF del mes en curso")
    args = parser.parse_args()
    run_update(days_fetch=args.days, include_current_pdf=args.include_current_pdf)
