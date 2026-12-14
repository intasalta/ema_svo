#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_pdf_noaa.py - Estaciones Meteorológicas Automáticas SIGA (INTA)
Genera el informe climatológico mensual en PDF (1 página A4 Landscape)
combinando el resumen NOAA mensual (NOAAMO.TXT) y las variables
agrometeorológicas diarias de SIGA (temperatura de suelo 10 cm, horas de frío,
humedad y viento si la estación dispone de anemómetro).
También actualiza 'informes.json'.
"""

import os
import re
import sys
import json
from datetime import datetime
from pathlib import Path

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm

MESES_ES = {
    'JAN': ('01', 'Enero'),
    'FEB': ('02', 'Febrero'),
    'MAR': ('03', 'Marzo'),
    'APR': ('04', 'Abril'),
    'MAY': ('05', 'Mayo'),
    'JUN': ('06', 'Junio'),
    'JUL': ('07', 'Julio'),
    'AUG': ('08', 'Agosto'),
    'SEP': ('09', 'Septiembre'),
    'OCT': ('10', 'Octubre'),
    'NOV': ('11', 'Noviembre'),
    'DEC': ('12', 'Diciembre'),
    'ENE': ('01', 'Enero'),
    'ABR': ('04', 'Abril'),
    'AGO': ('08', 'Agosto'),
    'DIC': ('12', 'Diciembre'),
}


def load_station_cfg(base_dir=None):
    if base_dir is None:
        base_dir = Path(__file__).resolve().parent
    cfg_path = Path(base_dir) / "station_config.json"
    if cfg_path.exists():
        with open(cfg_path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "name": "Estación SIGA INTA",
        "location_label": "NOA, Argentina",
        "elevation_m": 0,
        "model": "Nimbus THP (SIGA INTA)",
        "has_wind": False,
        "siga_id": 0,
        "siga_internal_id": "",
    }


def _load_daily_month_map(base_dir, year_str, month_num):
    """Carga mapa por día (1..31) desde datos_diarios.json para enriquecer con suelo/frío."""
    daily_path = Path(base_dir) / "datos_diarios.json"
    by_day = {}
    if not daily_path.exists():
        return by_day
    prefix = f"{year_str}-{month_num}-"
    try:
        with open(daily_path, "r", encoding="utf-8") as f:
            for item in json.load(f):
                fecha = item.get("fecha", "")
                if fecha.startswith(prefix):
                    day_int = int(fecha.split("-")[2])
                    by_day[day_int] = item
    except Exception:
        pass
    return by_day


def parse_noaa_txt(file_path, cfg=None):
    """Parsea NOAAMO.TXT y lo enriquece con variables agrometeorológicas de datos_diarios.json."""
    base_dir = os.path.dirname(os.path.abspath(file_path))
    if cfg is None:
        cfg = load_station_cfg(base_dir)

    with open(file_path, 'r', encoding='latin-1', errors='replace') as f:
        lines = [line.rstrip('\r\n') for line in f]

    if not lines:
        raise ValueError("El archivo está vacío.")

    month_code = 'ENE'
    year_str = str(datetime.now().year)
    city_name = cfg.get('city', '')
    state_name = cfg.get('province', '')
    elev_str = f"{int(round(cfg.get('elevation_m', 0)))} m"

    for line in lines[:10]:
        m = re.search(r'SUMMARY\s+for\s+([A-Za-z]+)\.?\s+(\d{4})', line, re.IGNORECASE)
        if m:
            month_code = m.group(1).upper()
            year_str = m.group(2)

        m_elev = re.search(r'ELEV:\s*(\d+\s*m)', line)
        if m_elev:
            elev_str = m_elev.group(1).strip()

    station_name = cfg.get('name', 'Estación SIGA INTA')
    month_num, month_name_es = MESES_ES.get(month_code, ('00', month_code))
    daily_map = _load_daily_month_map(base_dir, year_str, month_num)

    sep_indices = [i for i, line in enumerate(lines) if set(line.strip()) == {'-'}]

    table_rows = []
    summary_row = None
    extra_stats = []

    if len(sep_indices) >= 2:
        start_data = sep_indices[0] + 1
        end_data = sep_indices[1]

        for i in range(start_data, end_data):
            line = lines[i]
            if not line.strip():
                continue
            parts = line.split()
            if len(parts) >= 10:
                table_rows.append([
                    parts[0], parts[1], parts[2], parts[3], parts[4], parts[5],
                    parts[6], parts[7], parts[8], parts[9],
                    parts[10] if len(parts) > 10 else '-',
                    parts[11] if len(parts) > 11 else '-',
                    parts[12] if len(parts) > 12 else '-',
                ])

        if len(lines) > end_data + 1:
            line_sum = lines[end_data + 1]
            parts_sum = line_sum.split()
            if len(parts_sum) >= 10:
                summary_row = parts_sum

            for line in lines[end_data + 2:]:
                if line.strip():
                    extra_stats.append(line.strip())

    return {
        'year': year_str,
        'month_num': month_num,
        'month_name': month_name_es,
        'station_name': station_name,
        'city': city_name,
        'state': state_name,
        'elev': elev_str,
        'rows': table_rows,
        'summary': summary_row,
        'extra_stats': extra_stats,
        'daily_map': daily_map,
        'raw_lines': lines
    }


def _fmt_opt(val, dec=1):
    if val is None:
        return "-"
    try:
        return f"{float(val):.{dec}f}"
    except (TypeError, ValueError):
        return "-"


def generar_pdf(data, output_pdf_path, cfg=None):
    """Genera el informe PDF institucional en 1 página A4 Landscape."""
    if cfg is None:
        cfg = load_station_cfg(os.path.dirname(os.path.abspath(output_pdf_path)))

    station_name = cfg.get('name', data['station_name'])
    location_label = cfg.get('location_label', f"{data['city']}, {data['state']}")
    model_name = cfg.get('model', 'Nimbus THP (SIGA INTA)')
    has_wind = bool(cfg.get('has_wind', False))
    siga_id = cfg.get('siga_id', '')
    siga_internal = cfg.get('siga_internal_id', '')
    daily_map = data.get('daily_map') or {}

    doc = SimpleDocTemplate(
        output_pdf_path,
        pagesize=landscape(A4),
        leftMargin=9 * mm,
        rightMargin=9 * mm,
        topMargin=5 * mm,
        bottomMargin=4 * mm
    )

    styles = getSampleStyleSheet()

    C_NAVY = colors.HexColor('#0f2d59')
    C_BLUE = colors.HexColor('#0284c7')
    C_ZEBRA = colors.HexColor('#f8fafc')
    C_BORDER = colors.HexColor('#cbd5e1')
    C_DARK = colors.HexColor('#1e293b')

    story = []

    header_data = [
        [
            Paragraph(
                f"<font size='13' color='#0f2d59'><b>ESTACIÓN METEOROLÓGICA AUTOMÁTICA — INTA SIGA</b></font><br/>"
                f"<font size='10' color='#0284c7'><b>{station_name} ({model_name})</b></font><br/>"
                f"<font size='7.5' color='#64748b'>{location_label} • Altitud: {data['elev']} • ID SIGA: {siga_id} ({siga_internal})</font>",
                styles['Normal']
            ),
            Paragraph(
                f"<div align='right'>"
                f"<font size='12' color='#0f2d59'><b>INFORME CLIMATOLÓGICO MENSUAL</b></font><br/>"
                f"<font size='11' color='#d97706'><b>{data['month_name'].upper()} {data['year']}</b></font><br/>"
                f"<font size='7' color='#64748b'>Fuente oficial: siga.inta.gob.ar</font>"
                f"</div>",
                styles['Normal']
            )
        ]
    ]
    t_header = Table(header_data, colWidths=[172 * mm, 105 * mm])
    t_header.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(t_header)
    story.append(HRFlowable(width="100%", thickness=1, color=C_BLUE, spaceBefore=2, spaceAfter=3))

    s = data['summary'] or []
    mean_temp = f"{s[0]} °C" if len(s) > 0 else "--"
    max_temp = f"{s[1]} °C (Día {s[2]})" if len(s) > 2 else "--"
    min_temp = f"{s[3]} °C (Día {s[4]})" if len(s) > 4 else "--"
    rain_tot = f"{s[7]} mm" if len(s) > 7 else "--"

    # Métricas agrometeorológicas del mes desde daily_map
    soil_vals = [d['temp_suelo_10'] for d in daily_map.values() if d.get('temp_suelo_10') is not None]
    hf_vals = [d['horas_frio'] for d in daily_map.values() if d.get('horas_frio') is not None]
    uf_vals = [d['unidades_frio'] for d in daily_map.values() if d.get('unidades_frio') is not None]
    hum_vals = [d['hum_media'] for d in daily_map.values() if d.get('hum_media') is not None]
    roc_vals = [d['rocio_medio'] for d in daily_map.values() if d.get('rocio_medio') is not None]

    mean_soil = f"{sum(soil_vals) / len(soil_vals):.1f} °C" if soil_vals else "--"
    tot_hf = f"{sum(hf_vals):.1f} hs" if hf_vals else "--"
    tot_uf = f"{sum(uf_vals):.1f}" if uf_vals else "--"
    mean_hum = f"{sum(hum_vals) / len(hum_vals):.0f} %" if hum_vals else "--"
    mean_roc = f"{sum(roc_vals) / len(roc_vals):.1f} °C" if roc_vals else "--"

    kpi_card_style = ParagraphStyle(
        'KPICard',
        parent=styles['Normal'],
        fontSize=7,
        leading=8.5,
        alignment=1,
        textColor=C_DARK
    )

    if has_wind:
        wind_max = f"{s[9]} km/h ({s[11]})" if len(s) > 11 else "--"
        fifth_card = Paragraph(
            f"<font color='#059669' size='6.5'><b>RÁFAGA MÁX / H. FRÍO</b></font><br/>"
            f"<font size='8.5' color='#059669'><b>{wind_max} | {tot_hf}</b></font>",
            kpi_card_style
        )
    else:
        fifth_card = Paragraph(
            f"<font color='#7c3aed' size='6.5'><b>HORAS FRÍO / SUELO 10cm</b></font><br/>"
            f"<font size='8.5' color='#7c3aed'><b>{tot_hf} | {mean_soil}</b></font>",
            kpi_card_style
        )

    kpi_table_data = [[
        Paragraph(f"<font color='#64748b' size='6.5'><b>TEMP. MEDIA</b></font><br/><font size='9.5' color='#0f2d59'><b>{mean_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#dc2626' size='6.5'><b>MÁXIMA ABSOLUTA</b></font><br/><font size='9' color='#dc2626'><b>{max_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#2563eb' size='6.5'><b>MÍNIMA ABSOLUTA</b></font><br/><font size='9' color='#2563eb'><b>{min_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#0284c7' size='6.5'><b>LLUVIA TOTAL</b></font><br/><font size='9.5' color='#0284c7'><b>{rain_tot}</b></font>", kpi_card_style),
        fifth_card,
    ]]
    t_kpi = Table(kpi_table_data, colWidths=[55.4 * mm] * 5)
    t_kpi.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#f1f5f9')),
        ('BOX', (0, 0), (-1, -1), 0.5, C_BORDER),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.white),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    story.append(t_kpi)
    story.append(Spacer(1, 2 * mm))

    if has_wind:
        headers = [[
            'DÍA', 'T. MED\n(°C)', 'T. MÁX\n(°C)', 'HORA\nMÁX', 'T. MÍN\n(°C)', 'HORA\nMÍN',
            'HUM.\n(%)', 'SUELO 10\n(°C)', 'HORAS\nFRÍO', 'LLUVIA\n(mm)',
            'VIENTO\n(km/h)', 'RÁFAGA\n(km/h)', 'DIR.\nDOM.'
        ]]
        col_widths = [
            12 * mm, 22 * mm, 22 * mm, 18 * mm, 22 * mm, 18 * mm,
            18 * mm, 25 * mm, 22 * mm, 22 * mm, 26 * mm, 26 * mm, 20 * mm
        ]
        rain_col_idx = 9
    else:
        headers = [[
            'DÍA', 'T. MED\n(°C)', 'T. MÁX\n(°C)', 'HORA\nMÁX', 'T. MÍN\n(°C)', 'HORA\nMÍN',
            'HUM.\n(%)', 'ROCÍO\n(°C)', 'SUELO 10\n(°C)', 'HORAS\nFRÍO', 'UNID.\nFRÍO', 'LLUVIA\n(mm)'
        ]]
        col_widths = [
            13 * mm, 24 * mm, 24 * mm, 20 * mm, 24 * mm, 20 * mm,
            21 * mm, 23 * mm, 27 * mm, 25 * mm, 25 * mm, 25 * mm
        ]
        rain_col_idx = 11

    table_data = [headers[0]]
    for r in data['rows']:
        day_int = int(r[0]) if r[0].isdigit() else 0
        d_extra = daily_map.get(day_int, {})
        hum_str = _fmt_opt(d_extra.get('hum_media'), 0)
        soil_str = _fmt_opt(d_extra.get('temp_suelo_10'), 1)
        hf_str = _fmt_opt(d_extra.get('horas_frio'), 1)
        uf_str = _fmt_opt(d_extra.get('unidades_frio'), 1)
        roc_str = _fmt_opt(d_extra.get('rocio_medio'), 1)
        if has_wind:
            table_data.append([
                r[0], r[1], r[2], r[3], r[4], r[5],
                hum_str, soil_str, hf_str, r[8],
                r[9], r[10], r[12]
            ])
        else:
            table_data.append([
                r[0], r[1], r[2], r[3], r[4], r[5],
                hum_str, roc_str, soil_str, hf_str, uf_str, r[8]
            ])

    if data['summary']:
        sum_vals = data['summary']
        if has_wind:
            if len(sum_vals) >= 12:
                row_sum = [
                    'RESUMEN',
                    sum_vals[0], sum_vals[1], f"Día {sum_vals[2]}",
                    sum_vals[3], f"Día {sum_vals[4]}",
                    mean_hum.replace(' %', ''), mean_soil.replace(' °C', ''), tot_hf.replace(' hs', ''),
                    sum_vals[7], sum_vals[8], sum_vals[9], sum_vals[11]
                ]
            else:
                row_sum = ['RESUMEN'] + sum_vals
                while len(row_sum) < 13:
                    row_sum.append('-')
        else:
            if len(sum_vals) >= 8:
                row_sum = [
                    'RESUMEN',
                    sum_vals[0], sum_vals[1], f"Día {sum_vals[2]}",
                    sum_vals[3], f"Día {sum_vals[4]}",
                    mean_hum.replace(' %', ''), mean_roc.replace(' °C', ''),
                    mean_soil.replace(' °C', ''), tot_hf.replace(' hs', ''), tot_uf,
                    sum_vals[7]
                ]
            else:
                row_sum = ['RESUMEN'] + sum_vals
                while len(row_sum) < 12:
                    row_sum.append('-')
        table_data.append(row_sum)

    t_style = [
        ('BACKGROUND', (0, 0), (-1, 0), C_NAVY),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 6.5),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 1.5),
        ('TOPPADDING', (0, 0), (-1, 0), 1.5),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 6.3),
        ('ALIGN', (0, 1), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 1), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 0.6),
        ('TOPPADDING', (0, 1), (-1, -1), 0.6),
        ('GRID', (0, 0), (-1, -1), 0.3, C_BORDER),
    ]

    for row_idx in range(1, len(data['rows']) + 1):
        if row_idx % 2 == 0:
            t_style.append(('BACKGROUND', (0, row_idx), (-1, row_idx), C_ZEBRA))
        try:
            rain_val = float(table_data[row_idx][rain_col_idx])
            if rain_val > 0:
                t_style.append(('BACKGROUND', (rain_col_idx, row_idx), (rain_col_idx, row_idx), colors.HexColor('#e0f2fe')))
                t_style.append(('FONTNAME', (rain_col_idx, row_idx), (rain_col_idx, row_idx), 'Helvetica-Bold'))
                t_style.append(('TEXTCOLOR', (rain_col_idx, row_idx), (rain_col_idx, row_idx), colors.HexColor('#0369a1')))
        except (ValueError, IndexError):
            pass

    if data['summary']:
        last_idx = len(table_data) - 1
        t_style.extend([
            ('BACKGROUND', (0, last_idx), (-1, last_idx), colors.HexColor('#0284c7')),
            ('TEXTCOLOR', (0, last_idx), (-1, last_idx), colors.white),
            ('FONTNAME', (0, last_idx), (-1, last_idx), 'Helvetica-Bold'),
            ('FONTSIZE', (0, last_idx), (-1, last_idx), 6.6),
            ('TOPPADDING', (0, last_idx), (-1, last_idx), 1.2),
            ('BOTTOMPADDING', (0, last_idx), (-1, last_idx), 1.2),
        ])

    table_clima = Table(table_data, colWidths=col_widths)
    table_clima.setStyle(TableStyle(t_style))
    story.append(table_clima)
    story.append(Spacer(1, 1.5 * mm))

    stats_text = " • ".join(data['extra_stats']) if data['extra_stats'] else ""
    stats_text = stats_text.replace("ON", "el día").replace("Days of Rain:", "Días con lluvia:").replace("Method: Integration", "")
    if tot_hf != "--":
        stats_text = f"{stats_text} • Horas Frío acum.: {tot_hf} • Suelo 10cm medio: {mean_soil}"

    footer_data = [[
        Paragraph(
            f"<font size='6.2' color='#475569'><b>Estadísticas bioclimáticas:</b> {stats_text}</font>",
            styles['Normal']
        ),
        Paragraph(
            f"<div align='right'><font size='6.2' color='#64748b'>{model_name} • SIGA INTA • {station_name}</font></div>",
            styles['Normal']
        )
    ]]
    t_footer = Table(footer_data, colWidths=[198 * mm, 75 * mm])
    t_footer.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(t_footer)

    doc.build(story)
    print(f"[OK] PDF generado con éxito en: {output_pdf_path}")


def _to_float_or_none(val):
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def actualizar_historial_json(json_path, data, pdf_filename):
    """Actualiza o crea el archivo historial 'informes.json'."""
    informes = []
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                informes = json.load(f)
        except Exception:
            informes = []

    s = data['summary'] or []
    daily_map = data.get('daily_map') or {}
    soil_vals = [d['temp_suelo_10'] for d in daily_map.values() if d.get('temp_suelo_10') is not None]
    hf_vals = [d['horas_frio'] for d in daily_map.values() if d.get('horas_frio') is not None]

    item_nuevo = {
        'anio': int(data['year']),
        'mes': int(data['month_num']),
        'mes_nombre': data['month_name'],
        'archivo': pdf_filename,
        'temp_media': _to_float_or_none(s[0]) if len(s) > 0 else None,
        'temp_max': _to_float_or_none(s[1]) if len(s) > 1 else None,
        'temp_min': _to_float_or_none(s[3]) if len(s) > 3 else None,
        'lluvia_total': _to_float_or_none(s[7]) if len(s) > 7 else None,
        'rafaga_max': _to_float_or_none(s[9]) if len(s) > 9 else None,
        'temp_suelo_media': round(sum(soil_vals) / len(soil_vals), 1) if soil_vals else None,
        'horas_frio': round(sum(hf_vals), 1) if hf_vals else None,
        'fecha_generacion': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }

    existe = False
    for i, it in enumerate(informes):
        if it.get('anio') == item_nuevo['anio'] and it.get('mes') == item_nuevo['mes']:
            informes[i] = item_nuevo
            existe = True
            break
    if not existe:
        informes.append(item_nuevo)

    informes.sort(key=lambda x: (x.get('anio', 0), x.get('mes', 0)), reverse=True)

    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(informes, f, indent=2, ensure_ascii=False)
    print(f"[OK] Historial actualizado en: {json_path} ({len(informes)} registros)")


def find_input_file(base_dir):
    candidates = ['NOAAPRMO.TXT', 'NOAAPRMO.txt', 'NOAAMO.TXT', 'NOAAMO.txt']
    for folder in [base_dir, os.getcwd()]:
        for c in candidates:
            p = os.path.join(folder, c)
            if os.path.exists(p):
                return p
    return None


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    input_file = sys.argv[1] if len(sys.argv) > 1 else find_input_file(base_dir)

    if not input_file or not os.path.exists(input_file):
        print(f"[ERROR] No se encontró archivo NOAA mensual en {base_dir}")
        sys.exit(1)

    cfg = load_station_cfg(base_dir)
    data = parse_noaa_txt(input_file, cfg=cfg)
    pdf_filename = f"{data['year']}_{data['month_num']}.pdf"
    output_pdf = os.path.join(base_dir, pdf_filename)
    generar_pdf(data, output_pdf, cfg=cfg)
    actualizar_historial_json(os.path.join(base_dir, 'informes.json'), data, pdf_filename)


if __name__ == '__main__':
    main()
