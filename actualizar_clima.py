#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_clima.py
Sincroniza datos desde el portal SIGA del INTA (https://siga.inta.gob.ar/)
para una estación automática Nimbus THP y genera:
  - current.json (condiciones actuales + extremos diarios/mensuales/anuales + suelo + horas frío + sol)
  - archive_cache.json (caché móvil de registros cada 10 min de los últimos 10 días)
  - datos_diarios.json y datos_diarios.csv (acumulado histórico diario persistente)
  - downld02.txt / .csv / .xlsx (últimas 48 horas)
  - downld08.txt / .csv / .xlsx (últimos 8 días)
  - NOAAMO.TXT (resumen diario del mes en curso, formato NOAA)
  - NOAAYR.TXT (resumen mensual del año en curso, formato NOAA)
  - YYYY_MM.pdf e informes.json (informes PDF mensuales cerrados)
"""

import re
import json
import math
import time
import argparse
import urllib.request
import urllib.error
import urllib.parse
from pathlib import Path
from datetime import datetime, timedelta, timezone

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from generar_pdf_noaa import (
    parse_noaa_txt, generar_pdf, actualizar_historial_json
)

BASE_DIR = Path(__file__).resolve().parent
SIGA_BASE_URL = "https://siga.inta.gob.ar/"
_SIGA_ENDPOINT_CACHE = None

COMPASS_DEG = {
    "N": 0.0, "NNE": 22.5, "NE": 45.0, "ENE": 67.5,
    "E": 90.0, "ESE": 112.5, "SE": 135.0, "SSE": 157.5,
    "S": 180.0, "SSW": 202.5, "SSO": 202.5,
    "SW": 225.0, "SO": 225.0, "WSW": 247.5, "OSO": 247.5,
    "W": 270.0, "O": 270.0, "WNW": 292.5, "ONO": 292.5,
    "NW": 315.0, "NO": 315.0, "NNW": 337.5, "NNO": 337.5,
}

MONTH_ABBR_EN = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
]

COL_NAMES_SIGA = [
    "Fecha", "Hora", "Temp Aire (°C)", "Temp Máx (°C)", "Temp Mín (°C)",
    "Humedad (%)", "Punto Rocío (°C)", "Temp Suelo 10cm (°C)",
    "Lluvia (mm)", "Lluvia Máx 30m (mm)",
    "Vel Viento (km/h)", "Dir Viento", "Ráfaga Máx (km/h)",
    "Sensación Térmica (°C)", "Índice Calor (°C)",
    "Grados Día Calor", "Grados Día Frío", "Batería (V)"
]


def load_config():
    cfg_path = BASE_DIR / "station_config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


def discover_siga_endpoint(force=False):
    """Descubre dinámicamente el endpoint .php vigente en js/main.js de SIGA."""
    global _SIGA_ENDPOINT_CACHE
    if _SIGA_ENDPOINT_CACHE and not force:
        return _SIGA_ENDPOINT_CACHE
    main_js_url = f"{SIGA_BASE_URL}js/main.js?t={int(time.time())}"
    req = urllib.request.Request(
        main_js_url,
        headers={
            "User-Agent": "Mozilla/5.0 (compatible; INTA-SIGA-Sync/1.0)",
            "Cache-Control": "no-cache",
        },
    )
    with urllib.request.urlopen(req, timeout=20) as resp:
        js_txt = resp.read().decode("utf-8", "replace")
    m = re.search(r"""['"]([A-Za-z0-9_/\-]+\.php)['"]""", js_txt)
    if not m:
        raise RuntimeError("No se encontró endpoint .php en js/main.js de SIGA.")
    _SIGA_ENDPOINT_CACHE = SIGA_BASE_URL + m.group(1).lstrip("/")
    return _SIGA_ENDPOINT_CACHE


def siga_get(param_type, param_value="", retries=3):
    """Consulta el endpoint JSON de SIGA con descubrimiento automático y reintentos."""
    global _SIGA_ENDPOINT_CACHE
    pt_q = urllib.parse.quote(str(param_type), safe="")
    pv_q = urllib.parse.quote(str(param_value), safe="/:-")
    headers = {
        "User-Agent": "Mozilla/5.0 (compatible; INTA-SIGA-Sync/1.0)",
        "Accept": "application/json, text/plain, */*",
        "Referer": SIGA_BASE_URL,
    }
    for attempt in range(retries):
        endpoint = discover_siga_endpoint(force=(attempt > 0 and _SIGA_ENDPOINT_CACHE is None))
        url = f"{endpoint}?param_type={pt_q}&param_value={pv_q}"
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=30) as resp:
                raw = resp.read().decode("utf-8")
                return json.loads(raw)
        except urllib.error.HTTPError as e:
            if e.code == 404 and attempt < retries - 1:
                _SIGA_ENDPOINT_CACHE = None
                time.sleep(0.5)
                continue
            if e.code in (429, 500, 502, 503, 504) and attempt < retries - 1:
                time.sleep(2.0 * (attempt + 1))
                continue
            raise
        except Exception:
            if attempt < retries - 1:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise


def parse_siga_dt(dt_str, tz):
    """
    SIGA devuelve timestamps en hora local argentina con el sufijo 'Z[UTC]'
    (ej: '2026-12-13T18:00:00Z[UTC]'). Se parsea la fecha/hora tal cual en ART (UTC-3).
    """
    if not dt_str:
        return None
    clean = str(dt_str).split("Z")[0].split("[")[0].strip()
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(clean, fmt)
            return dt.replace(tzinfo=tz)
        except ValueError:
            continue
    return None


def fmt_siga_date(d_obj):
    """Formato d-m-yyyy sin ceros a la izquierda requerido por SIGA."""
    return f"{d_obj.day}-{d_obj.month}-{d_obj.year}"


def normalize_wind_dir(dir_str):
    if not dir_str:
        return "---"
    d = str(dir_str).strip().upper()
    if d in ("", "C", "CALMA", "---", "NULL", "NONE"):
        return "---"
    return d


def dir_to_deg(dir_str):
    d = normalize_wind_dir(dir_str)
    if d == "---":
        return None
    return COMPASS_DEG.get(d)


def dominant_direction(dirs_and_speed):
    """Calcula dirección dominante ponderada por velocidad."""
    valid = []
    for d_str, spd in dirs_and_speed:
        deg = dir_to_deg(d_str)
        if deg is not None:
            valid.append((deg, spd))
    if not valid:
        return "---"
    sx, sy = 0.0, 0.0
    for deg, spd in valid:
        w = max(float(spd or 1.0), 0.5)
        rad = math.radians(deg)
        sx += w * math.sin(rad)
        sy += w * math.cos(rad)
    if abs(sx) < 1e-9 and abs(sy) < 1e-9:
        return "---"
    ang = math.degrees(math.atan2(sx, sy)) % 360.0
    compass_16 = [
        "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
        "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"
    ]
    idx = int((ang + 11.25) // 22.5) % 16
    return compass_16[idx]


def calc_dew_point(temp_c, hum_pct):
    """Calcula punto de rocío (°C) mediante Magnus-Tetens."""
    if temp_c is None or hum_pct is None or hum_pct <= 0:
        return None
    try:
        t = float(temp_c)
        rh = max(1.0, min(100.0, float(hum_pct)))
        a, b = 17.27, 237.7
        gamma = (a * t) / (b + t) + math.log(rh / 100.0)
        return round((b * gamma) / (a - gamma), 1)
    except (TypeError, ValueError):
        return None


def calc_vapor_pressure(temp_c, hum_pct):
    """Calcula tensión de vapor real (hPa) a partir de T y HR."""
    if temp_c is None or hum_pct is None:
        return None
    try:
        t = float(temp_c)
        rh = max(0.0, min(100.0, float(hum_pct)))
        es = 6.112 * math.exp((17.67 * t) / (t + 243.5))
        return round(es * (rh / 100.0), 2)
    except (TypeError, ValueError):
        return None


def calc_heat_index(temp_c, hum_pct):
    """Índice de calor (Heat Index) en °C."""
    if temp_c is None or hum_pct is None:
        return None
    t = float(temp_c)
    rh = float(hum_pct)
    if t < 26.7 or rh < 40.0:
        return round(t, 1)
    tf = t * 9.0 / 5.0 + 32.0
    hi_f = (
        -42.379 + 2.04901523 * tf + 10.14333127 * rh
        - 0.22475541 * tf * rh - 0.00683783 * tf * tf
        - 0.05481717 * rh * rh + 0.00122874 * tf * tf * rh
        + 0.00085282 * tf * rh * rh - 0.00000199 * tf * tf * rh * rh
    )
    return round((hi_f - 32.0) * 5.0 / 9.0, 1)


def calc_wind_chill(temp_c, wind_kmh):
    """Sensación térmica por viento (Wind Chill) en °C."""
    if temp_c is None:
        return None
    t = float(temp_c)
    w = float(wind_kmh) if wind_kmh is not None else 0.0
    if t > 10.0 or w <= 4.8:
        return round(t, 1)
    wc = 13.12 + 0.6215 * t - 11.37 * (w ** 0.16) + 0.3965 * t * (w ** 0.16)
    return round(wc, 1)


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


def parse_10min_records(raw_list, tz, has_wind=False):
    """Normaliza los registros cada 10 minutos de param_type=datosestaciones."""
    by_ts = {}
    for r in raw_list or []:
        dt = parse_siga_dt(r.get("fechaHora"), tz)
        if dt is None:
            continue
        ts = int(dt.timestamp())
        t_out = r.get("tempAbrigo150")
        t_hi = r.get("tempAbrigo150Max")
        t_lo = r.get("tempAbrigo150Min")
        hum = r.get("humedad") if r.get("humedad") is not None else r.get("HMedia")
        soil = r.get("tempSuelo10Media")
        rain = r.get("precDiaCrono")
        rain_m30 = r.get("precMax30")
        bat = r.get("bateria")

        w_spd = r.get("velViento200Media") if has_wind else None
        w_hi = r.get("velVientoMax") if has_wind else None
        w_dir = normalize_wind_dir(r.get("dirViento200")) if has_wind else "---"

        dew = calc_dew_point(t_out, hum)
        hi_idx = calc_heat_index(t_out, hum)
        wc_idx = calc_wind_chill(t_out, w_spd)

        by_ts[ts] = {
            "ts": ts,
            "siga_id": r.get("id"),
            "dt_iso": dt.strftime("%Y-%m-%d %H:%M"),
            "date_str": dt.strftime("%d/%m/%y"),
            "time_str": dt.strftime("%H:%M"),
            "arch_int": 10,
            "temp_out": round(float(t_out), 1) if t_out is not None else None,
            "temp_hi": round(float(t_hi), 1) if t_hi is not None else (round(float(t_out), 1) if t_out is not None else None),
            "temp_lo": round(float(t_lo), 1) if t_lo is not None else (round(float(t_out), 1) if t_out is not None else None),
            "hum_out": round(float(hum), 0) if hum is not None else None,
            "dew_point": dew,
            "temp_soil_10": round(float(soil), 1) if soil is not None else None,
            "rain_mm": round(float(rain), 2) if rain is not None else 0.0,
            "rain_max30": round(float(rain_m30), 2) if rain_m30 is not None else 0.0,
            "wind_speed": round(float(w_spd), 1) if w_spd is not None else None,
            "wind_hi": round(float(w_hi), 1) if w_hi is not None else None,
            "wind_dir": w_dir,
            "wind_dir_deg": dir_to_deg(w_dir),
            "heat_index": hi_idx,
            "wind_chill": wc_idx,
            "battery_v": round(float(bat), 2) if bat is not None else None,
        }

    recs = sorted(by_ts.values(), key=lambda x: x["ts"])
    return recs


def summarize_day_from_10min(date_str_iso, recs, has_wind=False):
    """Resume registros de 10 minutos de un día calendario."""
    if not recs:
        return None
    recs = sorted(recs, key=lambda r: r["ts"])
    temps = [r["temp_out"] for r in recs if r.get("temp_out") is not None]
    if not temps:
        return None

    max_t, max_t_time = -999.0, "--"
    min_t, min_t_time = 999.0, "--"
    heat_dd, cool_dd = 0.0, 0.0
    chill_hrs = 0.0

    for r in recs:
        dt_frac = (r.get("arch_int") or 10) / 1440.0
        hr_frac = (r.get("arch_int") or 10) / 60.0
        tm = r.get("temp_out")
        th = r.get("temp_hi") if r.get("temp_hi") is not None else tm
        tl = r.get("temp_lo") if r.get("temp_lo") is not None else tm
        if th is not None and th > max_t:
            max_t, max_t_time = th, r["time_str"]
        if tl is not None and tl < min_t:
            min_t, min_t_time = tl, r["time_str"]
        if tm is not None:
            if tm < 18.3:
                heat_dd += (18.3 - tm) * dt_frac
            elif tm > 18.3:
                cool_dd += (tm - 18.3) * dt_frac
            if tm <= 7.0:
                chill_hrs += hr_frac

    hums = [r["hum_out"] for r in recs if r.get("hum_out") is not None]
    soils = [r["temp_soil_10"] for r in recs if r.get("temp_soil_10") is not None]
    dews = [r["dew_point"] for r in recs if r.get("dew_point") is not None]
    rain_total = sum((r.get("rain_mm") or 0.0) for r in recs)
    rain_m30 = max(((r.get("rain_max30") or 0.0) for r in recs), default=0.0)

    t_mean = round(sum(temps) / len(temps), 1)
    h_mean = round(sum(hums) / len(hums), 1) if hums else None

    if has_wind:
        winds = [r["wind_speed"] for r in recs if r.get("wind_speed") is not None]
        gust_max, gust_time = -1.0, "--"
        for r in recs:
            g = r.get("wind_hi") if r.get("wind_hi") is not None else r.get("wind_speed")
            if g is not None and g > gust_max:
                gust_max, gust_time = g, r["time_str"]
        w_med = round(sum(winds) / len(winds), 1) if winds else None
        w_raf = round(gust_max, 1) if gust_max >= 0 else None
        dom_dir = dominant_direction([(r.get("wind_dir"), r.get("wind_speed")) for r in recs])
    else:
        w_med, w_raf, gust_time, dom_dir = None, None, "--", "---"

    return {
        "fecha": date_str_iso,
        "temp_media": t_mean,
        "temp_max": round(max_t, 1) if max_t > -900 else None,
        "hora_max": max_t_time,
        "temp_min": round(min_t, 1) if min_t < 900 else None,
        "hora_min": min_t_time,
        "hum_media": h_mean,
        "hum_max": round(max(hums), 1) if hums else None,
        "hum_min": round(min(hums), 1) if hums else None,
        "temp_suelo_10": round(sum(soils) / len(soils), 1) if soils else None,
        "temp_suelo_10_max": round(max(soils), 1) if soils else None,
        "temp_suelo_10_min": round(min(soils), 1) if soils else None,
        "rocio_medio": round(sum(dews) / len(dews), 1) if dews else calc_dew_point(t_mean, h_mean),
        "tension_vapor": calc_vapor_pressure(t_mean, h_mean),
        "horas_frio": round(chill_hrs, 1),
        "unidades_frio": None,
        "lluvia_mm": round(rain_total, 2),
        "prec_max30": round(rain_m30, 2),
        "viento_med": w_med,
        "rafaga_max": w_raf,
        "hora_rafaga": gust_time,
        "dir_dom": dom_dir,
        "grados_calor": round(heat_dd, 1),
        "grados_frio": round(cool_dd, 1),
        "registros": len(recs),
        "fuente": "10min",
    }


def parse_siga_daily_entry(entry, tz, recs_10min=None, has_wind=False):
    """Convierte un objeto de param_type=diario al esquema unificado datos_diarios."""
    dt = parse_siga_dt(entry.get("fechaHora"), tz)
    if dt is None:
        return None
    fecha_iso = dt.strftime("%Y-%m-%d")

    t_med = entry.get("tempAbrigo150")
    t_max = entry.get("tempAbrigo150Max")
    t_min = entry.get("tempAbrigo150Min")
    if t_med is None and t_max is None and t_min is None:
        return None
    if t_med is None and t_max is not None and t_min is not None:
        t_med = (float(t_max) + float(t_min)) / 2.0

    sub = summarize_day_from_10min(fecha_iso, recs_10min, has_wind=has_wind) if recs_10min else None

    rain_val = entry.get("precDiaCrono")
    if rain_val is None:
        rain_val = entry.get("precDiaPlub")
    rain_val = round(float(rain_val or 0.0), 2)

    hum_med = entry.get("HMedia")
    soil_10 = entry.get("tempSuelo10Media")
    rocio = entry.get("rocioMedio")
    tvap = entry.get("tesionVaporMedia")
    hf = entry.get("horasFrio")
    uf = entry.get("unidadesFrio")
    pm30 = entry.get("precMax30")

    t_med_f = round(float(t_med), 1) if t_med is not None else None
    heat_dd = round(max(0.0, 18.3 - t_med_f), 1) if t_med_f is not None else 0.0
    cool_dd = round(max(0.0, t_med_f - 18.3), 1) if t_med_f is not None else 0.0

    if has_wind:
        w_med = entry.get("velViento200Media")
        if w_med is None:
            w_med = entry.get("velViento1000Media")
        w_raf = entry.get("velVientoMax")
        w_dir = normalize_wind_dir(entry.get("dirViento200"))
        if w_dir == "---":
            w_dir = normalize_wind_dir(entry.get("dirViento1000"))
        w_med = round(float(w_med), 1) if w_med is not None else (sub["viento_med"] if sub else None)
        w_raf = round(float(w_raf), 1) if w_raf is not None else (sub["rafaga_max"] if sub else None)
        if w_dir == "---" and sub:
            w_dir = sub["dir_dom"]
    else:
        w_med, w_raf, w_dir = None, None, "---"

    return {
        "fecha": fecha_iso,
        "temp_media": t_med_f,
        "temp_max": round(float(t_max), 1) if t_max is not None else (sub["temp_max"] if sub else t_med_f),
        "hora_max": sub["hora_max"] if sub else "--",
        "temp_min": round(float(t_min), 1) if t_min is not None else (sub["temp_min"] if sub else t_med_f),
        "hora_min": sub["hora_min"] if sub else "--",
        "hum_media": round(float(hum_med), 1) if hum_med is not None else (sub["hum_media"] if sub else None),
        "hum_max": sub["hum_max"] if sub else None,
        "hum_min": sub["hum_min"] if sub else None,
        "temp_suelo_10": round(float(soil_10), 1) if soil_10 is not None else (sub["temp_suelo_10"] if sub else None),
        "temp_suelo_10_max": sub["temp_suelo_10_max"] if sub else None,
        "temp_suelo_10_min": sub["temp_suelo_10_min"] if sub else None,
        "rocio_medio": round(float(rocio), 1) if rocio is not None else calc_dew_point(t_med_f, hum_med),
        "tension_vapor": round(float(tvap), 2) if tvap is not None else calc_vapor_pressure(t_med_f, hum_med),
        "horas_frio": round(float(hf), 1) if hf is not None else (sub["horas_frio"] if sub else None),
        "unidades_frio": round(float(uf), 1) if uf is not None else None,
        "lluvia_mm": rain_val,
        "prec_max30": round(float(pm30), 2) if pm30 is not None else (sub["prec_max30"] if sub else 0.0),
        "viento_med": w_med,
        "rafaga_max": w_raf,
        "hora_rafaga": sub["hora_rafaga"] if (sub and has_wind) else "--",
        "dir_dom": w_dir,
        "grados_calor": sub["grados_calor"] if sub else heat_dd,
        "grados_frio": sub["grados_frio"] if sub else cool_dd,
        "registros": sub["registros"] if sub else 144,
        "fuente": "diario",
    }


def fmt_num(val, fmt_spec, default="---"):
    if val is None:
        return default
    try:
        return format(float(val), fmt_spec)
    except (TypeError, ValueError):
        return default


def export_downld(records, txt_path, csv_path, xlsx_path, station_title, report_label):
    """Genera downldXX.txt, downldXX.csv y downldXX.xlsx para SIGA."""
    hdr1 = "  Fecha    Hora    Temp  T.Máx  T.Mín  Hum.  Rocío  Suelo10  Lluvia  Max30   Viento  Dir.   Ráfaga  Sens.  Calor   G.D.C   G.D.F   Bat(V)"
    hdr2 = "  dd/mm/aa hh:mm    °C     °C     °C    %     °C      °C      mm     mm     km/h          km/h    °C     °C     18.3    18.3     V"
    sep = "-" * 145

    txt_lines = [hdr1, hdr2, sep]
    rows_table = []

    for r in records:
        t_out = fmt_num(r.get("temp_out"), ".1f")
        t_hi = fmt_num(r.get("temp_hi"), ".1f")
        t_lo = fmt_num(r.get("temp_lo"), ".1f")
        hum = fmt_num(r.get("hum_out"), ".0f")
        dew = fmt_num(r.get("dew_point"), ".1f")
        soil = fmt_num(r.get("temp_soil_10"), ".1f")
        rain = fmt_num(r.get("rain_mm") or 0.0, ".2f")
        rm30 = fmt_num(r.get("rain_max30") or 0.0, ".2f")
        wspd = fmt_num(r.get("wind_speed"), ".1f")
        wdir = r.get("wind_dir") or "---"
        whi = fmt_num(r.get("wind_hi"), ".1f")
        wchill = fmt_num(r.get("wind_chill"), ".1f")
        heat = fmt_num(r.get("heat_index"), ".1f")
        tm = r.get("temp_out")
        dt_frac = (r.get("arch_int") or 10) / 1440.0
        hdd = fmt_num((18.3 - tm) * dt_frac if (tm is not None and tm < 18.3) else 0.0, ".3f")
        cdd = fmt_num((tm - 18.3) * dt_frac if (tm is not None and tm > 18.3) else 0.0, ".3f")
        bat = fmt_num(r.get("battery_v"), ".2f")

        line = (
            f"{r['date_str']:<8s} {r['time_str']:>6s}  "
            f"{t_out:>5s}  {t_hi:>5s}  {t_lo:>5s}  {hum:>4s}  {dew:>5s}  {soil:>7s}  "
            f"{rain:>6s}  {rm30:>5s}  {wspd:>6s}  {wdir:>4s}  {whi:>6s}  "
            f"{wchill:>5s}  {heat:>5s}  {hdd:>6s}  {cdd:>6s}  {bat:>6s}"
        )
        txt_lines.append(line)

        rows_table.append([
            r["date_str"], r["time_str"], t_out, t_hi, t_lo, hum, dew, soil,
            rain, rm30, wspd, wdir, whi, wchill, heat, hdd, cdd, bat
        ])

    with open(txt_path, "w", encoding="latin-1", errors="replace") as f:
        f.write("\n".join(txt_lines) + "\n")

    df = pd.DataFrame(rows_table, columns=COL_NAMES_SIGA)
    df.to_csv(csv_path, index=False, na_rep="", encoding="utf-8-sig")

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
    ws.title = "Datos SIGA"
    last_col_letter = get_column_letter(len(df.columns))
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = f"Estación INTA SIGA {station_title} - Reporte {report_label}"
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
        ws.column_dimensions[get_column_letter(col[0].column)].width = 14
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
    """Genera NOAAMO.TXT compatible con resumen.html y generar_pdf_noaa.py."""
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
        if d.get("temp_media") is None:
            continue
        day_num = int(d["fecha"].split("-")[2])
        tm = d["temp_media"]
        th = d["temp_max"] if d.get("temp_max") is not None else tm
        tl = d["temp_min"] if d.get("temp_min") is not None else tm
        th_t = d.get("hora_max") or "--"
        tl_t = d.get("hora_min") or "--"
        hdd = d.get("grados_calor") or 0.0
        cdd = d.get("grados_frio") or 0.0
        rn = d.get("lluvia_mm") or 0.0
        wa = d.get("viento_med") if d.get("viento_med") is not None else 0.0
        wh = d.get("rafaga_max") if d.get("rafaga_max") is not None else 0.0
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
    """Genera NOAAYR.TXT compatible con resumen.html e index.html."""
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
        if int(parts[0]) == year and d.get("temp_media") is not None:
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

        tmax_list = [d["temp_max"] if d.get("temp_max") is not None else d["temp_media"] for d in ds]
        tmin_list = [d["temp_min"] if d.get("temp_min") is not None else d["temp_media"] for d in ds]
        m_max = sum(tmax_list) / len(tmax_list)
        m_min = sum(tmin_list) / len(tmin_list)
        m_mean = sum(d["temp_media"] for d in ds) / len(ds)
        m_hdd = sum(d.get("grados_calor") or 0.0 for d in ds)
        m_cdd = sum(d.get("grados_frio") or 0.0 for d in ds)

        hi_d = max(ds, key=lambda d: d["temp_max"] if d.get("temp_max") is not None else d["temp_media"])
        lo_d = min(ds, key=lambda d: d["temp_min"] if d.get("temp_min") is not None else d["temp_media"])
        hi_val = hi_d["temp_max"] if hi_d.get("temp_max") is not None else hi_d["temp_media"]
        lo_val = lo_d["temp_min"] if lo_d.get("temp_min") is not None else lo_d["temp_media"]
        hi_day = int(hi_d["fecha"].split("-")[2])
        lo_day = int(lo_d["fecha"].split("-")[2])

        c32 = sum(1 for d in ds if (d.get("temp_max") if d.get("temp_max") is not None else -99) >= 32.0)
        c0max = sum(1 for d in ds if (d.get("temp_max") if d.get("temp_max") is not None else 99) <= 0.0)
        c0min = sum(1 for d in ds if (d.get("temp_min") if d.get("temp_min") is not None else 99) <= 0.0)
        cm18 = sum(1 for d in ds if (d.get("temp_min") if d.get("temp_min") is not None else 99) <= -18.0)

        temp_lines.append(
            f" {yr2:02d} {m:2d}  {m_max:4.1f}  {m_min:4.1f}  {m_mean:4.1f}   0.0  "
            f"{round(m_hdd):4d}  {round(m_cdd):4d}  {hi_val:4.1f}  {hi_day:2d}  "
            f"{lo_val:4.1f}  {lo_day:2d}  {c32:3d}  {c0max:3d}  {c0min:3d}  {cm18:3d}"
        )

        all_m_max.append(m_max)
        all_m_min.append(m_min)
        all_m_mean.append(m_mean)
        tot_hdd += m_hdd
        tot_cdd += m_cdd
        if hi_val > yr_hi:
            yr_hi, yr_hi_mo = hi_val, MONTH_ABBR_EN[m]
        if lo_val < yr_lo:
            yr_lo, yr_lo_mo = lo_val, MONTH_ABBR_EN[m]
        yr_c32 += c32
        yr_c0max += c0max
        yr_c0min += c0min
        yr_cm18 += cm18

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

        w_avg = sum((d.get("viento_med") or 0.0) for d in ds) / len(ds)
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
        "hum_media", "hum_max", "hum_min",
        "temp_suelo_10", "temp_suelo_10_max", "temp_suelo_10_min",
        "rocio_medio", "tension_vapor", "horas_frio", "unidades_frio",
        "lluvia_mm", "prec_max30",
        "viento_med", "rafaga_max", "hora_rafaga", "dir_dom",
        "grados_calor", "grados_frio", "registros"
    ]
    df = pd.DataFrame(days_sorted, columns=cols)
    df.to_csv(BASE_DIR / "datos_diarios.csv", index=False, encoding="utf-8-sig")
    return days_sorted


def build_current_json(est_row, daily_map, archive_records, cfg, now_local):
    today_iso = now_local.strftime("%Y-%m-%d")
    cur_ym = now_local.strftime("%Y-%m")
    cur_yr = now_local.strftime("%Y")
    has_wind = bool(cfg.get("has_wind", False))

    today_recs = [r for r in archive_records if r["dt_iso"].startswith(today_iso)]
    last_rec = archive_records[-1] if archive_records else None

    # Determinar valores actuales combinando último registro 10-min y resumen de estacion
    if last_rec:
        last_dt_parts = last_rec["dt_iso"].split(" ")
        st_date = datetime.strptime(last_dt_parts[0], "%Y-%m-%d").strftime("%d/%m/%Y")
        st_time = last_dt_parts[1]
        ts = last_rec["ts"]
    else:
        dt_est = parse_siga_dt((est_row or {}).get("ultimoRegistro"), now_local.tzinfo) or now_local
        st_date = dt_est.strftime("%d/%m/%Y")
        st_time = dt_est.strftime("%H:%M")
        ts = int(dt_est.timestamp())

    temp_out = (last_rec or {}).get("temp_out")
    if temp_out is None and est_row:
        temp_out = est_row.get("temperaturaActual")
    hum_out = (last_rec or {}).get("hum_out")
    if hum_out is None and est_row:
        hum_out = est_row.get("humedad")
    soil_10 = (last_rec or {}).get("temp_soil_10")
    battery_v = (last_rec or {}).get("battery_v")

    wind_spd = (last_rec or {}).get("wind_speed") if has_wind else None
    wind_dir = (last_rec or {}).get("wind_dir", "---") if has_wind else "---"
    wind_deg = (last_rec or {}).get("wind_dir_deg") if has_wind else None
    wind_hi = (last_rec or {}).get("wind_hi") if has_wind else None

    dew_point = (last_rec or {}).get("dew_point") or calc_dew_point(temp_out, hum_out)
    heat_index = (last_rec or {}).get("heat_index") or calc_heat_index(temp_out, hum_out)
    wind_chill = (last_rec or {}).get("wind_chill") or calc_wind_chill(temp_out, wind_spd)
    vapor_hpa = calc_vapor_pressure(temp_out, hum_out)

    days_list = list(daily_map.values())
    today_sum = daily_map.get(today_iso)
    month_days = [d for d in days_list if d["fecha"].startswith(cur_ym)]
    year_days = [d for d in days_list if d["fecha"].startswith(cur_yr)]

    # Extremos térmicos aire
    d_tmax = today_sum["temp_max"] if today_sum else temp_out
    d_tmax_t = today_sum["hora_max"] if today_sum else st_time
    d_tmin = today_sum["temp_min"] if today_sum else temp_out
    d_tmin_t = today_sum["hora_min"] if today_sum else st_time
    if est_row:
        if est_row.get("temperaturaMaxima") is not None and (d_tmax is None or est_row["temperaturaMaxima"] > d_tmax):
            d_tmax = round(float(est_row["temperaturaMaxima"]), 1)
        if est_row.get("temperaturaMinima") is not None and (d_tmin is None or est_row["temperaturaMinima"] < d_tmin):
            d_tmin = round(float(est_row["temperaturaMinima"]), 1)

    m_tmax = max((d["temp_max"] for d in month_days if d.get("temp_max") is not None), default=d_tmax)
    m_tmin = min((d["temp_min"] for d in month_days if d.get("temp_min") is not None), default=d_tmin)
    y_tmax = max((d["temp_max"] for d in year_days if d.get("temp_max") is not None), default=m_tmax)
    y_tmin = min((d["temp_min"] for d in year_days if d.get("temp_min") is not None), default=m_tmin)

    # Humedad diaria / mensual / anual
    d_hmax = today_sum.get("hum_max") if today_sum else hum_out
    d_hmin = today_sum.get("hum_min") if today_sum else hum_out
    d_hmax_t, d_hmin_t = "--", "--"
    if today_recs:
        hi_r = max((r for r in today_recs if r.get("hum_out") is not None), key=lambda r: r["hum_out"], default=None)
        lo_r = min((r for r in today_recs if r.get("hum_out") is not None), key=lambda r: r["hum_out"], default=None)
        if hi_r:
            d_hmax, d_hmax_t = round(hi_r["hum_out"], 0), hi_r["time_str"]
        if lo_r:
            d_hmin, d_hmin_t = round(lo_r["hum_out"], 0), lo_r["time_str"]
    m_hmax = max((d["hum_max"] for d in month_days if d.get("hum_max") is not None), default=d_hmax)
    m_hmin = min((d["hum_min"] for d in month_days if d.get("hum_min") is not None), default=d_hmin)
    y_hmax = max((d["hum_max"] for d in year_days if d.get("hum_max") is not None), default=m_hmax)
    y_hmin = min((d["hum_min"] for d in year_days if d.get("hum_min") is not None), default=m_hmin)

    # Suelo 10 cm diario / mensual / anual
    d_smax = today_sum.get("temp_suelo_10_max") if today_sum else soil_10
    d_smin = today_sum.get("temp_suelo_10_min") if today_sum else soil_10
    d_smean = today_sum.get("temp_suelo_10") if today_sum else soil_10
    d_smax_t, d_smin_t = "--", "--"
    if today_recs:
        s_hi = max((r for r in today_recs if r.get("temp_soil_10") is not None), key=lambda r: r["temp_soil_10"], default=None)
        s_lo = min((r for r in today_recs if r.get("temp_soil_10") is not None), key=lambda r: r["temp_soil_10"], default=None)
        if s_hi:
            d_smax, d_smax_t = s_hi["temp_soil_10"], s_hi["time_str"]
        if s_lo:
            d_smin, d_smin_t = s_lo["temp_soil_10"], s_lo["time_str"]
    m_soil_vals = [d["temp_suelo_10"] for d in month_days if d.get("temp_suelo_10") is not None]
    y_soil_vals = [d["temp_suelo_10"] for d in year_days if d.get("temp_suelo_10") is not None]
    m_smean = round(sum(m_soil_vals) / len(m_soil_vals), 1) if m_soil_vals else d_smean
    m_smax = round(max(m_soil_vals), 1) if m_soil_vals else d_smax
    m_smin = round(min(m_soil_vals), 1) if m_soil_vals else d_smin
    y_smean = round(sum(y_soil_vals) / len(y_soil_vals), 1) if y_soil_vals else m_smean
    y_smax = round(max(y_soil_vals), 1) if y_soil_vals else m_smax
    y_smin = round(min(y_soil_vals), 1) if y_soil_vals else m_smin

    # Horas y Unidades de Frío
    closed_days_sorted = sorted(
        [d for d in days_list if d.get("fuente") == "diario" and d.get("horas_frio") is not None],
        key=lambda x: x["fecha"]
    )
    last_closed = closed_days_sorted[-1] if closed_days_sorted else None
    hf_today = today_sum.get("horas_frio") if today_sum else 0.0
    hf_month = round(sum((d.get("horas_frio") or 0.0) for d in month_days), 1)
    hf_year = round(sum((d.get("horas_frio") or 0.0) for d in year_days), 1)
    uf_month = round(sum((d.get("unidades_frio") or 0.0) for d in month_days if d.get("unidades_frio") is not None), 1)
    uf_year = round(sum((d.get("unidades_frio") or 0.0) for d in year_days if d.get("unidades_frio") is not None), 1)

    # Lluvia
    rain_day_10m = today_sum.get("lluvia_mm") if today_sum else 0.0
    rain_day_est = float(est_row.get("precipitacion") or 0.0) if est_row else 0.0
    rain_day = round(max(rain_day_10m, rain_day_est), 1)
    rain_4d = round(float(est_row.get("precipitacionAcumulada4dias") or 0.0), 1) if est_row else 0.0
    rain_max30 = today_sum.get("prec_max30") if today_sum else 0.0
    rain_month = round(sum((d.get("lluvia_mm") or 0.0) for d in month_days), 1)
    rain_year = round(sum((d.get("lluvia_mm") or 0.0) for d in year_days), 1)

    # Viento
    if has_wind:
        d_wmax = today_sum.get("rafaga_max") if today_sum else wind_hi
        if wind_hi is not None and (d_wmax is None or wind_hi > d_wmax):
            d_wmax = wind_hi
        m_wmax = max((d["rafaga_max"] for d in month_days if d.get("rafaga_max") is not None), default=d_wmax)
        y_wmax = max((d["rafaga_max"] for d in year_days if d.get("rafaga_max") is not None), default=m_wmax)
    else:
        d_wmax, m_wmax, y_wmax = None, None, None

    sunrise, sunset = calc_sunrise_sunset(cfg["latitude"], cfg["longitude"], now_local.date(), -3.0)

    return {
        "ts": ts,
        "station_date": st_date,
        "station_time": st_time,
        "siga_id": cfg["siga_id"],
        "siga_internal_id": cfg["siga_internal_id"],
        "has_wind": has_wind,
        "temp_out": round(float(temp_out), 1) if temp_out is not None else None,
        "hum_out": round(float(hum_out), 0) if hum_out is not None else None,
        "dew_point": dew_point,
        "heat_index": heat_index,
        "wind_chill": wind_chill,
        "tension_vapor": vapor_hpa,
        "temp_soil_10": round(float(soil_10), 1) if soil_10 is not None else None,
        "battery_v": battery_v,
        "wind_speed": wind_spd,
        "wind_gust_10m": wind_hi,
        "wind_deg": wind_deg,
        "wind_dir": wind_dir,
        "rain_day": rain_day,
        "rain_max30": round(float(rain_max30 or 0.0), 2),
        "rain_4d": rain_4d,
        "rain_month": rain_month,
        "rain_year": rain_year,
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
        "mean_soil_10": d_smean,
        "low_soil_10": d_smin,
        "low_soil_10_time": d_smin_t,
        "hi_soil_10": d_smax,
        "hi_soil_10_time": d_smax_t,
        "mean_monthly_soil_10": m_smean,
        "low_monthly_soil_10": m_smin,
        "hi_monthly_soil_10": m_smax,
        "mean_yearly_soil_10": y_smean,
        "low_yearly_soil_10": y_smin,
        "hi_yearly_soil_10": y_smax,
        "horas_frio_hoy": hf_today,
        "horas_frio_ayer": last_closed.get("horas_frio") if last_closed else None,
        "horas_frio_ayer_fecha": last_closed.get("fecha") if last_closed else None,
        "unidades_frio_ayer": last_closed.get("unidades_frio") if last_closed else None,
        "horas_frio_month": hf_month,
        "horas_frio_year": hf_year,
        "unidades_frio_month": uf_month,
        "unidades_frio_year": uf_year,
        "hi_wind_speed": round(d_wmax, 1) if d_wmax is not None else None,
        "hi_monthly_wind_speed": round(m_wmax, 1) if m_wmax is not None else None,
        "hi_yearly_wind_speed": round(y_wmax, 1) if y_wmax is not None else None,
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
    cfg = load_config()
    siga_id = cfg["siga_id"]
    has_wind = bool(cfg.get("has_wind", False))
    tz = timezone(timedelta(hours=-3))
    now_local = datetime.now(tz)
    today_iso = now_local.strftime("%Y-%m-%d")

    print(f"[{cfg['name']}] Consultando SIGA INTA (id={siga_id}, internal={cfg['siga_internal_id']})...")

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

    # 2. Consultar estado actual de estaciones
    est_row = None
    try:
        est_list = siga_get("estacion", "")
        for e in est_list:
            if int(e.get("id", -1)) == int(siga_id):
                est_row = e
                break
    except Exception as e:
        print(f"  [WARN] No se pudo consultar param_type=estacion: {e}")

    # 3. Consultar datos cada 10 minutos (últimos `days_fetch` días + faltantes de los últimos 8 días)
    dates_to_fetch = set()
    for i in range(days_fetch):
        dates_to_fetch.add((now_local - timedelta(days=i)).date())
    for i in range(8):
        d_chk = (now_local - timedelta(days=i)).date()
        d_iso = d_chk.strftime("%Y-%m-%d")
        if d_iso not in daily_map or not any(r["dt_iso"].startswith(d_iso) for r in archive_by_ts.values()):
            dates_to_fetch.add(d_chk)

    for d_obj in sorted(dates_to_fetch):
        d_str = fmt_siga_date(d_obj)
        param_val = f"{siga_id}/{d_str} 00:00:00/{d_str} 23:59:59"
        try:
            raw_10m = siga_get("datosestaciones", param_val)
            recs = parse_10min_records(raw_10m, tz, has_wind=has_wind)
            for r in recs:
                archive_by_ts[int(r["ts"])] = r
            time.sleep(0.15)
        except Exception as e:
            print(f"  [WARN] Error datosestaciones {d_obj}: {e}")

    # Agrupar registros 10-min por día calendario
    recs_by_day = {}
    for r in archive_by_ts.values():
        d_iso = r["dt_iso"][:10]
        recs_by_day.setdefault(d_iso, []).append(r)

    # 4. Consultar resumen diario oficial SIGA de los últimos 15 días (cierra horas frío, unidades frío, suelo, etc.)
    d_start = (now_local - timedelta(days=15)).date()
    d_end = now_local.date()
    try:
        raw_daily = siga_get("diario", f"{siga_id}/{fmt_siga_date(d_start)}/{fmt_siga_date(d_end)}")
        for entry in raw_daily or []:
            dt = parse_siga_dt(entry.get("fechaHora"), tz)
            if dt is None:
                continue
            d_iso = dt.strftime("%Y-%m-%d")
            parsed_d = parse_siga_daily_entry(
                entry, tz, recs_10min=recs_by_day.get(d_iso), has_wind=has_wind
            )
            if parsed_d:
                daily_map[d_iso] = parsed_d
    except Exception as e:
        print(f"  [WARN] Error diario SIGA: {e}")

    # Actualizar días en 10-min que aún no estén en diario oficial (ej. hoy)
    for d_iso, day_recs in recs_by_day.items():
        if d_iso not in daily_map or d_iso == today_iso:
            summary = summarize_day_from_10min(d_iso, day_recs, has_wind=has_wind)
            if summary:
                existing = daily_map.get(d_iso)
                if existing and d_iso != today_iso and existing.get("fuente") == "diario":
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
    current_data = build_current_json(est_row, daily_map, recent_records, cfg, now_local)
    with open(BASE_DIR / "current.json", "w", encoding="utf-8") as f:
        json.dump(current_data, f, indent=2, ensure_ascii=False)

    print(
        f"[OK] {cfg['name']}: Temp={current_data['temp_out']}°C | Suelo10={current_data['temp_soil_10']}°C | "
        f"2d={len(recs_2d)} reg | 8d={len(recs_8d)} reg | Días acumulados={len(all_days)}"
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Actualizar datos SIGA INTA")
    parser.add_argument("--days", type=int, default=2, help="Días recientes a refrescar de datosestaciones")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también PDF del mes en curso")
    args = parser.parse_args()
    run_update(days_fetch=args.days, include_current_pdf=args.include_current_pdf)
