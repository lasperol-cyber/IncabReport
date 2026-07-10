# -*- coding: utf-8 -*-
"""Экспорт отчёта в оформленный Excel (xlsxwriter)."""
import json
import datetime as dt

import numpy as np
import pandas as pd
import xlsxwriter

INK = '#17191F'
ACCENT = '#D81F26'
LINE = '#D9DDE3'


def _fmt_len(v, ctype):
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NaT:
        return 1
    if isinstance(v, pd.Timestamp):
        return 10
    if isinstance(v, (int, float, np.integer, np.floating)):
        return len(f'{float(v):,.2f}')
    return len(str(v))


def write_report(path, title, rep, cfg=None, src_label='', warnings=None):
    """rep: результат engine.compute_report (out_df, out_types, totals, ...)."""
    df = rep['out_df']
    types = rep['out_types']
    cols = list(df.columns)
    wb = xlsxwriter.Workbook(path, {'nan_inf_to_errors': True,
                                    'default_date_format': 'DD.MM.YYYY'})
    ws = wb.add_worksheet('Отчёт')

    f_title = wb.add_format({'bold': True, 'font_size': 14, 'font_color': INK})
    f_meta = wb.add_format({'font_size': 9, 'font_color': '#5B6472'})
    f_head = wb.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': INK,
                            'border': 1, 'border_color': INK, 'valign': 'vcenter',
                            'text_wrap': True})
    f_text = wb.add_format({'border': 1, 'border_color': LINE})
    f_num = wb.add_format({'border': 1, 'border_color': LINE, 'num_format': '#,##0.00'})
    f_int = wb.add_format({'border': 1, 'border_color': LINE, 'num_format': '#,##0'})
    f_date = wb.add_format({'border': 1, 'border_color': LINE, 'num_format': 'DD.MM.YYYY'})
    f_tot_l = wb.add_format({'bold': True, 'top': 2, 'top_color': ACCENT, 'border': 1,
                             'border_color': LINE, 'bg_color': '#F5F6F8'})
    f_tot_n = wb.add_format({'bold': True, 'top': 2, 'top_color': ACCENT, 'border': 1,
                             'border_color': LINE, 'bg_color': '#F5F6F8',
                             'num_format': '#,##0.00'})
    f_tot_d = wb.add_format({'bold': True, 'top': 2, 'top_color': ACCENT, 'border': 1,
                             'border_color': LINE, 'bg_color': '#F5F6F8',
                             'num_format': 'DD.MM.YYYY'})

    # какие числовые колонки целые — им формат без дробной части
    col_fmt = {}
    for c in cols:
        t = types.get(c, 'text')
        if t == 'date':
            col_fmt[c] = f_date
        elif t == 'number':
            s = pd.to_numeric(df[c], errors='coerce').dropna()
            col_fmt[c] = f_int if len(s) and bool((s % 1 == 0).all()) else f_num
        else:
            col_fmt[c] = f_text

    ws.write(0, 0, title or 'Отчёт', f_title)
    flt = cfg.get('filters') if cfg else None
    meta = 'Источник: ' + (src_label or '—') + '   ·   сформирован ' + \
           dt.datetime.now().strftime('%d.%m.%Y %H:%M')
    if flt:
        meta += f'   ·   фильтров: {len(flt)}'
    ws.write(1, 0, meta, f_meta)

    HR = 3  # строка шапки таблицы
    for j, c in enumerate(cols):
        ws.write(HR, j, c, f_head)
    r = HR + 1
    for row in df.itertuples(index=False, name=None):
        for j, v in enumerate(row):
            fmt = col_fmt[cols[j]]
            if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
                ws.write_blank(r, j, None, fmt)
            elif isinstance(v, pd.Timestamp):
                ws.write_datetime(r, j, v.to_pydatetime(), fmt)
            elif isinstance(v, (int, float, np.integer, np.floating)):
                ws.write_number(r, j, float(v), fmt)
            else:
                ws.write_string(r, j, str(v), fmt)
        r += 1

    totals = rep.get('totals')
    if totals and rep.get('mode') == 'grouped' and any(c in totals for c in cols):
        first = True
        for j, c in enumerate(cols):
            if c in totals:
                v = totals[c]
                if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
                    ws.write_blank(r, j, None, f_tot_l)
                elif isinstance(v, pd.Timestamp):
                    ws.write_datetime(r, j, v.to_pydatetime(), f_tot_d)
                else:
                    ws.write_number(r, j, float(v), f_tot_n)
            else:
                ws.write(r, j, 'Итого' if first else '', f_tot_l)
                first = False
        r += 1

    # ширины по содержимому (по первым 500 строкам)
    for j, c in enumerate(cols):
        w = len(str(c)) + 2
        for v in df[c].head(500):
            w = max(w, _fmt_len(v, types.get(c)) + 2)
        ws.set_column(j, j, min(max(w, 9), 45))
    if len(df):
        ws.autofilter(HR, 0, HR + len(df), len(cols) - 1)
    ws.freeze_panes(HR + 1, 0)

    if warnings:
        ws.write(r + 1, 0, 'Примечания: ' + '; '.join(warnings), f_meta)

    if cfg is not None:
        p = wb.add_worksheet('Параметры')
        p.set_column(0, 0, 110)
        p.write(0, 0, 'Конфигурация отчёта (для воспроизведения в «Студии отчётов»):', f_meta)
        txt = json.dumps(cfg, ensure_ascii=False, indent=2)
        for i, line in enumerate(txt.splitlines()):
            p.write(i + 1, 0, line, f_meta)

    wb.close()
    return path
