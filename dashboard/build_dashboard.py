#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор дашборда «Адресная программа / АХ» для магазина 075 Владивосток (Регион 8).

Источники:
  1) Ежедневный файл АХ («Вся страна АХ DD.MM.YYYY.xlsx») — данные текущего дня.
  2) «Вчера» = САМЫЙ СВЕЖИЙ файл в корне с датой СТРОГО раньше текущей
     (так пропущенные дни — выходные — обрабатываются сами: динамика всегда к
     последнему запросу). Если такого файла нет — запасной вариант: последний
     сырой блок из «1 адреска. основной дашборд.xlsx».
     Лимиты НТ берутся из последнего блока «1 адреска. основной дашборд.xlsx».

Использование:
  python3 dashboard/build_dashboard.py                          # файл дня и «вчера» найдутся сами
  python3 dashboard/build_dashboard.py "Вся страна АХ 10.12.2026.xlsx"
  python3 dashboard/build_dashboard.py --prev "вся страна АХ 09.12.2026.xlsx"   # указать «вчера» явно

Результат: dashboard/слайд.html + датированная копия dashboard/слайд-DD.MM.YYYY.html
"""
import argparse, json, math, os, re, sys
from datetime import datetime, date, timedelta
import openpyxl

MAIN_XLSX = '1 адреска. основной дашборд.xlsx'
# Лимиты НТ по отделам (ЛМ) — запасной вариант, если нет блока истории.
# Источник скриншота «Предельно допустимое значение НТ, шт»; совпадают с историей после round().
LM_LIMITS = {1: 2068, 2: 1158, 3: 1334, 4: 3155, 5: 1021, 6: 292, 7: 313, 8: 2047,
             9: 6093, 10: 4013, 11: 2265, 12: 1313, 13: 841, 14: 342, 15: 424}

# ---------- цветовая раскраска по правилам (ячейки таблицы по отделам) ----------
def cls_bez_ad(v):
    v = v or 0
    return 'cell-good' if v < 20 else ('cell-warn' if v <= 30 else 'cell-crit')

def cls_anom(v):
    v = v or 0
    return 'cell-good' if v == 0 else ('cell-warn' if v <= 5 else 'cell-crit')

def cls_neuc(v, lim):
    if lim is None:
        return ''
    return 'cell-good' if (v or 0) <= lim else 'cell-crit'

def cls_kpi(v):
    if v is None:
        return ''
    return 'cell-good' if v >= 5 else ('cell-warn' if v >= 3 else 'cell-crit')

def lm_limit(limits, otdel):
    lim = None
    if limits:
        lim = (limits.get(otdel) or {}).get('limit')
    if lim is not None:
        try:
            return float(lim)
        except Exception:
            pass
    return float(LM_LIMITS[otdel]) if otdel in LM_LIMITS else None

# ---------- пары колонок по именам заголовков (устойчиво к порядку колонок) ----------
COLS = {
    'отдел':      ['Отдел'],
    'zapas':      ['Артикулов в запасе'],
    'dolzhny':    ['Должны иметь адрес'],
    'kaddr':      ['"Меры"[Артикулов с К-адресом]', 'Артикулов с К-адресом'],
    'imeut':      ['"Меры"[Имеют К-адрес]', 'Имеют К-адрес'],
    'bez_ad':     ['Артикулов без К-адресов'],
    'zaddr':      ['Из них имеют Z-адрес'],
    'nedost':     ['Артикулов с недостаточной вместимостью'],
    'nedost_pct': ['Артикулов с недостаточной вместимостью, %'],
    'anom':       ['Аномалии Z'],
    'anom_share': ['Доля аномалий Z'],
    'virt':       ['Кол-во виртуальных адресов'],
    'neuc':       ['Не учт-й товар, шт.', 'Количество Не учтенный товар'],
    'neuc_share': ['Доля неучт. товаров'],
    'kpi':        ['Выполнено KPI из 5'],
}

def _norm(s):
    return re.sub(r'\s+', ' ', str(s).strip()).lower() if s is not None else ''

def find_header(ws, max_scan=4000):
    """Найти строки-заголовки левого блока (колонка A == 'Регион')."""
    heads = []
    for i, row in enumerate(ws.iter_rows(max_row=min(ws.max_row, max_scan), values_only=True), 1):
        if row and _norm(row[0]) == 'регион':
            heads.append(i)
    return heads

def read_block(ws, header_row):
    """Прочитать сырой блок: строки после заголовка до пустой колонки A. Вернуть (rows, header_values)."""
    hdr = [c.value for c in ws[header_row]]
    # карта имя->индекс по заголовку
    col_idx = {}
    for j, h in enumerate(hdr):
        n = _norm(h)
        if n:
            col_idx.setdefault(n, j)
    def cidx(names):
        for n in names:
            j = col_idx.get(_norm(n))
            if j is not None:
                return j
        return None
    idx = {k: cidx(v) for k, v in COLS.items()}
    rows = []
    r = header_row + 1
    while r <= ws.max_row:
        a = ws.cell(row=r, column=1).value
        if a is None or _norm(a) in ('',):
            break
        row = {}
        for k, j in idx.items():
            row[k] = ws.cell(row=r, column=j + 1).value if j is not None else None
        try:
            row['отдел'] = int(row['отдел'])
        except Exception:
            break  # строка итогов / мусор — блок закончился
        rows.append(row)
        r += 1
    return rows, hdr

def read_limits(ws, header_row):
    """Прочитать правую часть сравнительного блока: лимиты НТ по отделам."""
    hdr = [c.value for c in ws[header_row]]
    col_idx = {}
    for j, h in enumerate(hdr):
        n = _norm(h)
        if n:
            col_idx.setdefault(n, j)
    j_ot = col_idx.get(_norm('Отдел'))
    j_lm = col_idx.get(_norm('Не учтенный товар ЛМ'))
    j_lim = col_idx.get(_norm('Предельно допустимое значение НТ, шт'))
    lim = {}
    r = header_row + 1
    while r <= ws.max_row:
        v = ws.cell(row=r, column=(j_ot + 1) if j_ot is not None else 1).value
        try:
            o = int(v)
        except Exception:
            break
        lim[o] = {
            'lm': ws.cell(row=r, column=j_lm + 1).value if j_lm is not None else None,
            'limit': ws.cell(row=r, column=j_lim + 1).value if j_lim is not None else None,
        }
        r += 1
    return lim

def prev_label_from_header(hdr):
    """Из заголовка правой части вытащить дату сравнения, напр. 'без К-адресов 08.12' -> '08.12'."""
    dates = []
    for h in hdr:
        if h is None:
            continue
        m = re.findall(r'(\d{2})\.(\d{2})(?:\.(\d{2,4}))?', str(h))
        dates += m
    if dates:
        return dates[-1]  # (dd, mm[, yy])
    return None

def parse_name_date(path):
    """Достать дату из имени файла: ДД.ММ.ГГГГ / ДД.ММ.ГГ / ДД.ММ (год — текущий). None если нет."""
    m = re.search(r'(\d{1,2})[.\-/](\d{1,2})(?:[.\-/](\d{2,4}))?', str(path))
    if not m:
        return None
    d, mm = int(m.group(1)), int(m.group(2))
    yy = m.group(3)
    y = datetime.now().year if not yy else (int(yy) + 2000 if len(yy) <= 2 else int(yy))
    try:
        return date(y, mm, d)
    except ValueError:
        return None

def parse_daily_date(path):
    d = parse_name_date(path)
    if d is None:
        sys.exit(f'Не удалось распознать дату в имени файла: {path} (нужно ДД.ММ[.ГГ[ГГ]], напр. 10.12.2026)')
    return d

def num(v):
    return float(v) if v is not None else 0.0

def aggregate(rows):
    s = lambda k: sum(num(r[k]) for r in rows)
    dol = s('dolzhny') or 1.0
    tod = {
        'zapas': s('zapas'), 'dolzhny': s('dolzhny'), 'kaddr': s('kaddr'),
        'bez_ad': s('bez_ad'), 'zaddr': s('zaddr'), 'nedost': s('nedost'),
        'anom': s('anom'), 'neuc': s('neuc'), 'kpi_sum': s('kpi'), 'n': len(rows),
    }
    tod['imeut'] = tod['kaddr'] / dol
    tod['kpi_avg'] = tod['kpi_sum'] / max(1, tod['n'])
    base = sum(num(r['neuc']) / r['neuc_share'] for r in rows
               if r['neuc'] is not None and r['neuc_share'])
    tod['neuc_share'] = tod['neuc'] / base if base else None
    return tod

# ---------- форматирование (ru) ----------
def fmt_int(v):
    if v is None: return '—'
    return f"{v:,.0f}".replace(',', '\u00a0')

def fmt_num1(v):
    if v is None: return '—'
    return f"{v:,.1f}".replace(',', '\u00a0').replace('.', ',')

def fmt_pct(v, d=2):
    if v is None: return '—'
    return f"{v*100:.{d}f}".replace('.', ',') + ' %'

def fmt_pp(v, d=2):
    if v is None: return '—'
    s = f"{abs(v)*100:.{d}f}".replace('.', ',')
    if abs(v) < 0.000005: return '0,00 п.п.'
    return ('+' if v > 0 else '−') + s + ' п.п.'

def fmt_delta(v, unit='', d=0):
    if v is None: return '—'
    if abs(v) < (0.5 if d == 0 else 0.05): return '0' + (' ' + unit if unit else '')
    body = f"{abs(v):,.{d}f}".replace(',', '\u00a0').replace('.', ',')
    return ('+' if v > 0 else '−') + body + ((' ' + unit) if unit else '')

def sign_cls(v, higher_better=True):
    """css-класс цвета для дельты."""
    if v is None or abs(v) < 1e-12: return 'flat'
    good = (v > 0) == higher_better
    return 'good' if good else 'bad'

def arrow(v, higher_better=True):
    if v is None or abs(v) < 1e-12: return '→'
    return '▲' if v > 0 else '▼'

# ---------- дельты метрик ----------
def deltas(cur, prev):
    return {
        'zapas':  cur['zapas']  - prev['zapas'],
        'dolzhny':cur['dolzhny']- prev['dolzhny'],
        'kaddr':  cur['kaddr']  - prev['kaddr'],
        'imeut':  cur['imeut']  - prev['imeut'],
        'bez_ad': cur['bez_ad'] - prev['bez_ad'],
        'zaddr':  cur['zaddr']  - prev['zaddr'],
        'nedost': cur['nedost'] - prev['nedost'],
        'anom':   cur['anom']   - prev['anom'],
        'neuc':   cur['neuc']   - prev['neuc'],
        'neuc_share': (cur['neuc_share'] or 0) - (prev['neuc_share'] or 0),
        'kpi_sum':cur['kpi_sum']- prev['kpi_sum'],
        'kpi_avg':cur['kpi_avg']- prev['kpi_avg'],
    }

def dept_rows(cur_rows, prev_rows):
    prev = {r['отдел']: r for r in prev_rows}
    out = []
    for c in sorted(cur_rows, key=lambda r: r['отдел']):
        p = prev.get(c['отдел'], {})
        def g(r, k): return num(r.get(k)) if r else 0.0
        dol_c, dol_p = g(c, 'dolzhny'), g(p, 'dolzhny')
        row = {
            'отдел': c['отдел'],
            'zapas': g(c, 'zapas'), 'd_zapas': g(c, 'zapas') - g(p, 'zapas'),
            'dolzhny': dol_c, 'd_dolzhny': dol_c - dol_p,
            'kaddr': g(c, 'kaddr'), 'd_kaddr': g(c, 'kaddr') - g(p, 'kaddr'),
            'imeut': g(c, 'imeut'),
            'imeut_prev': (g(p, 'kaddr') / dol_p) if dol_p else None,
            'd_imeut': (g(c, 'imeut') - (g(p, 'kaddr') / dol_p if dol_p else 0)),
            'bez_ad': g(c, 'bez_ad'), 'd_bez_ad': g(c, 'bez_ad') - g(p, 'bez_ad'),
            'zaddr': g(c, 'zaddr'), 'd_zaddr': g(c, 'zaddr') - g(p, 'zaddr'),
            'nedost': g(c, 'nedost'), 'd_nedost': g(c, 'nedost') - g(p, 'nedost'),
            'anom': g(c, 'anom'), 'd_anom': g(c, 'anom') - g(p, 'anom'),
            'neuc': g(c, 'neuc'), 'd_neuc': g(c, 'neuc') - g(p, 'neuc'),
            'neuc_share': c.get('neuc_share'), 'neuc_share_prev': p.get('neuc_share'),
            'kpi': c.get('kpi'), 'kpi_prev': p.get('kpi'),
        }
        # статус отдела
        if row['imeut'] < 0.90 or (row['kpi'] or 5) <= 2:
            row['status'] = 'crit'
        elif row['imeut'] < 0.97 or (row['kpi'] or 5) == 3 or row['d_bez_ad'] >= 5:
            row['status'] = 'warn'
        else:
            row['status'] = 'ok'
        out.append(row)
    return out

# ---------- SVG-графики ----------
def svg_diverging(rows, key_delta, label_key, title_w=46, width=560, row_h=26):
    """Горизонтальная дивергентная диаграмма дельт (красное вправо / зелёное влево)."""
    data = [(r[label_key], r[key_delta]) for r in rows]
    max_abs = max((abs(v) for _, v in data), default=1) or 1
    h = row_h * len(data) + 8
    mid = title_w + (width - title_w - 40) // 2
    half = (width - title_w - 40) // 2
    parts = [f'<svg class="chart" viewBox="0 0 {width} {h}" role="img">']
    parts.append(f'<line x1="{mid}" y1="0" x2="{mid}" y2="{h}" stroke="currentColor" stroke-opacity=".25"/>')
    for i, (lab, v) in enumerate(data):
        y = i * row_h + 4
        bw = (abs(v) / max_abs) * (half - 10)
        x = mid if v >= 0 else mid - bw
        cls = 'bar-bad' if v > 0 else ('bar-good' if v < 0 else 'bar-flat')
        parts.append(f'<text x="{title_w-8}" y="{y+row_h/2+1}" class="lbl" text-anchor="end" dominant-baseline="middle">{lab}</text>')
        parts.append(f'<rect x="{x:.1f}" y="{y}" width="{bw:.1f}" height="{row_h-9}" rx="3" class="{cls}"/>')
        tx = x + bw + 6 if v >= 0 else x - 6
        anchor = 'start' if v >= 0 else 'end'
        val = f'+{v:.0f}' if v > 0 else f'{v:.0f}'
        parts.append(f'<text x="{tx:.1f}" y="{y+row_h/2+1}" class="val" text-anchor="{anchor}" dominant-baseline="middle">{val}</text>')
    parts.append('</svg>')
    return ''.join(parts)

def svg_coverage(rows, width=560, row_h=26, title_w=46):
    """Горизонтальные бары «Имеют К-адрес, %» с линией-референсом 95%."""
    h = row_h * len(rows) + 22
    bar_w = width - title_w - 66
    ref = title_w + bar_w * 0.95
    parts = [f'<svg class="chart" viewBox="0 0 {width} {h}" role="img">']
    for i, r in enumerate(rows):
        y = i * row_h + 4
        v = r['imeut']
        bw = bar_w * max(0.0, min(1.0, v))
        cls = 'cov-crit' if v < 0.90 else ('cov-warn' if v < 0.97 else 'cov-ok')
        parts.append(f'<text x="{title_w-8}" y="{y+row_h/2+1}" class="lbl" text-anchor="end" dominant-baseline="middle">{r["отдел"]}</text>')
        parts.append(f'<rect x="{title_w}" y="{y}" width="{bar_w}" height="{row_h-9}" rx="3" class="track"/>')
        parts.append(f'<rect x="{title_w}" y="{y}" width="{bw:.1f}" height="{row_h-9}" rx="3" class="{cls}"/>')
        parts.append(f'<text x="{title_w+bar_w+8}" y="{y+row_h/2+1}" class="val" dominant-baseline="middle">{v*100:.1f}</text>'.replace('.', ','))
    parts.append(f'<line x1="{ref:.1f}" y1="0" x2="{ref:.1f}" y2="{h-16}" class="refline" stroke-dasharray="5 4"/>')
    parts.append(f'<text x="{ref:.1f}" y="{h-4}" class="reftext" text-anchor="middle">цель 95%</text>')
    parts.append('</svg>')
    return ''.join(parts)

def svg_grouped_neuc(rows, width=560, row_h=30, title_w=46):
    """Сгруппированные бары: неучтённый товар шт, вчера (серый) vs сегодня (акцент)."""
    data = [(r['отдел'], r['neuc'] - r['d_neuc'], r['neuc']) for r in rows]
    vmax = max((max(a, b) for _, a, b in data), default=1) or 1
    h = row_h * len(data) + 26
    bar_w = width - title_w - 76
    bh = (row_h - 10) / 2
    parts = [f'<svg class="chart" viewBox="0 0 {width} {h}" role="img">']
    for i, (lab, prev, cur) in enumerate(data):
        y = i * row_h + 5
        pw, cw = bar_w * prev / vmax, bar_w * cur / vmax
        parts.append(f'<text x="{title_w-8}" y="{y+row_h/2-1}" class="lbl" text-anchor="end" dominant-baseline="middle">{lab}</text>')
        parts.append(f'<rect x="{title_w}" y="{y}" width="{pw:.1f}" height="{bh:.1f}" rx="2" class="bar-prev"/>')
        parts.append(f'<rect x="{title_w}" y="{y+bh+2:.1f}" width="{cw:.1f}" height="{bh:.1f}" rx="2" class="bar-cur"/>')
        parts.append(f'<text x="{title_w+cw+6:.1f}" y="{y+bh+2+bh/2:.1f}" class="val" dominant-baseline="middle">{fmt_int(cur)}</text>')
    parts.append(f'<rect x="{title_w}" y="{h-14}" width="12" height="8" class="bar-prev"/><text x="{title_w+18}" y="{h-6}" class="val">вчера</text>')
    parts.append(f'<rect x="{title_w+80}" y="{h-14}" width="12" height="8" class="bar-cur"/><text x="{title_w+98}" y="{h-6}" class="val">сегодня</text>')
    parts.append('</svg>')
    return ''.join(parts)

# ---------- авто-инсайты ----------
def build_insights(dr, cur, prev, dl, limits, prev_lab, cur_lab):
    ins = []  # (уровень, текст) уровень: crit|warn|ok
    # суммарные
    if dl['bez_ad'] > 0:
        ins.append(('bad', f"Без К-адресов по магазину: {fmt_int(prev['bez_ad'])} → {fmt_int(cur['bez_ad'])} ({fmt_delta(dl['bez_ad'])})."
                           f" Худшая динамика — отдел {max(dr, key=lambda r: r['d_bez_ad'])['отдел']} ({fmt_delta(max(r['d_bez_ad'] for r in dr))})."))
    else:
        ins.append(('ok', f"Без К-адресов снизилось: {fmt_int(prev['bez_ad'])} → {fmt_int(cur['bez_ad'])} ({fmt_delta(dl['bez_ad'])})."))

    if dl['anom'] < 0:
        ins.append(('ok', f"Аномалии Z: {fmt_int(prev['anom'])} → {fmt_int(cur['anom'])} ({fmt_delta(dl['anom'])}) — улучшение."))
    elif dl['anom'] > 0:
        ins.append(('bad', f"Аномалии Z выросли: {fmt_int(prev['anom'])} → {fmt_int(cur['anom'])} ({fmt_delta(dl['anom'])})."))

    neuc_pct = dl['neuc'] / prev['neuc'] * 100 if prev['neuc'] else 0
    pct_s = ('+' if neuc_pct >= 0 else '−') + f"{abs(neuc_pct):.1f}".replace('.', ',') + '%'
    if dl['neuc'] > 0:
        ins.append(('bad', f"Неучтённый товар: {fmt_int(prev['neuc'])} → {fmt_int(cur['neuc'])} шт ({fmt_delta(dl['neuc'])}, {pct_s})."))
    else:
        ins.append(('ok', f"Неучтённый товар снизился на {fmt_int(-dl['neuc'])} шт."))

    if limits:
        over = [r for r in dr if (limits.get(r['отдел'], {}).get('limit') or 0) and r['neuc'] > limits[r['отдел']]['limit']]
        lim_sum = sum((limits[r['отдел']]['limit'] or 0) for r in dr)
        if over:
            ins.append(('bad', f"Лимит НТ превышен в {len(over)} из {len(dr)} отделов "
                               f"({fmt_int(cur['neuc'])} шт против лимита {fmt_int(lim_sum)} шт, ×{cur['neuc']/lim_sum:.2f})." if lim_sum else ''))

    # по отделам — критичные
    for r in dr:
        if r['imeut'] < 0.90:
            ins.append(('crit', f"Отдел {r['отдел']}: К-адрес только у {fmt_pct(r['imeut'], 1)} артикулов "
                                f"({fmt_int(r['kaddr'])} из {fmt_int(r['dolzhny'])}). "
                                f"Вчера было {fmt_pct(r['imeut_prev'], 1) if r['imeut_prev'] else '—'} — ситуация критичная."))
    for r in dr:
        kd, kp = r['kpi'], r['kpi_prev']
        if kp is not None and kd is not None and kd < kp:
            ins.append(('bad', f"Отдел {r['отдел']}: KPI снизился {kp:.0f} → {kd:.0f} из 5."))
        elif kp is not None and kd is not None and kd > kp:
            ins.append(('ok', f"Отдел {r['отдел']}: KPI вырос {kp:.0f} → {kd:.0f} из 5."))

    # лучшие
    best = sorted(dr, key=lambda r: r['d_bez_ad'])[:2]
    for r in best:
        if r['d_bez_ad'] < 0:
            ins.append(('ok', f"Отдел {r['отдел']}: без К-адресов {fmt_delta(r['d_bez_ad'])} ({fmt_int(r['bez_ad'] - r['d_bez_ad'])} → {fmt_int(r['bez_ad'])})."))

    order = {'crit': 0, 'bad': 1, 'warn': 2, 'ok': 3}
    ins.sort(key=lambda x: order.get(x[0], 4))
    return ins

# ---------- общие куски HTML ----------
def kpi_card(value, delta_html, label, hint='', tone='neutral', extra=''):
    return f'''<div class="kpi-card tone-{tone}">
  <div class="kpi-label">{label}</div>
  <div class="kpi-value">{value}</div>
  <div class="kpi-delta">{delta_html}{f'<span class="kpi-hint">{hint}</span>' if hint else ''}</div>
  {f'<div class="kpi-extra">{extra}</div>' if extra else ''}
</div>'''

def delta_chip(v, higher_better=True, unit='', d=0, suffix=''):
    cls = sign_cls(v, higher_better)
    arr = arrow(v, higher_better)
    return f'<span class="delta {cls}">{arr} {fmt_delta(v, unit, d)}{suffix}</span>'

def status_pill(s):
    m = {'ok': ('pill-ok', 'норма'), 'warn': ('pill-warn', 'внимание'), 'crit': ('pill-crit', 'критично')}
    cls, txt = m[s]
    return f'<span class="pill {cls}">{txt}</span>'

def table_rows_html(dr, limits=None):
    out = []
    for r in dr:
        d_i = r['d_imeut']
        i_cls = sign_cls(d_i, True)
        kpi_cell = (f'<span class="kpi-badge">{r["kpi_prev"]:.0f}</span><span class="kpi-arrow">→</span>'
                    f'<span class="kpi-badge cur">{r["kpi"]:.0f}</span>') if r['kpi'] is not None else '—'
        neuc_cls = 'bad' if r['d_neuc'] > 0 else ('good' if r['d_neuc'] < 0 else 'flat')
        lim = (limits or {}).get(r['отдел'], {}).get('limit')
        lim_html = f'<div class="lim">лимит {fmt_int(lim)}</div>' if lim else ''
        out.append(f'''<tr class="st-{r['status']}">
  <td class="c-otdel">{r['отдел']}</td>
  <td>{fmt_int(r['zapas'])}</td>
  <td>{fmt_int(r['kaddr'])}</td>
  <td>{fmt_pct(r['imeut'], 1)}<div class="sub {i_cls}">{fmt_pp(d_i)}</div></td>
  <td>{fmt_int(r['bez_ad'])}<div class="sub {sign_cls(r['d_bez_ad'], False)}">{fmt_delta(r['d_bez_ad'])}</div></td>
  <td>{fmt_int(r['anom'])}<div class="sub {sign_cls(r['d_anom'], False)}">{fmt_delta(r['d_anom'])}</div></td>
  <td>{fmt_int(r['neuc'])}<div class="sub {neuc_cls}">{fmt_delta(r['neuc'])}</div>{lim_html}</td>
  <td>{fmt_pct(r['neuc_share'], 1)}</td>
  <td class="c-kpi">{kpi_cell}</td>
  <td>{status_pill(r['status'])}</td>
</tr>''')
    return '\n'.join(out)

def totals_row_html(cur, prev, dl):
    return f'''<tr class="totals">
  <td>ИТОГО</td>
  <td>{fmt_int(cur['zapas'])}<div class="sub flat">{fmt_delta(dl['zapas'])}</div></td>
  <td>{fmt_int(cur['kaddr'])}<div class="sub flat">{fmt_delta(dl['kaddr'])}</div></td>
  <td>{fmt_pct(cur['imeut'], 1)}<div class="sub {sign_cls(dl['imeut'], True)}">{fmt_pp(dl['imeut'])}</div></td>
  <td>{fmt_int(cur['bez_ad'])}<div class="sub {sign_cls(dl['bez_ad'], False)}">{fmt_delta(dl['bez_ad'])}</div></td>
  <td>{fmt_int(cur['anom'])}<div class="sub {sign_cls(dl['anom'], False)}">{fmt_delta(dl['anom'])}</div></td>
  <td>{fmt_int(cur['neuc'])}<div class="sub {sign_cls(dl['neuc'], False)}">{fmt_delta(dl['neuc'])}</div></td>
  <td>{fmt_pct(cur['neuc_share'], 1)}<div class="sub {sign_cls(dl['neuc_share'], False)}">{fmt_pp(dl['neuc_share'])}</div></td>
  <td class="c-kpi"><span class="kpi-badge">{prev['kpi_sum']:.0f}</span><span class="kpi-arrow">→</span><span class="kpi-badge cur">{cur['kpi_sum']:.0f}</span></td>
  <td></td>
</tr>'''

TABLE_HEAD = '''<thead><tr>
  <th>Отдел</th><th>Арт.<br>в запасе</th><th>Арт.<br>с К-адресом</th><th>Имеют<br>К-адрес</th>
  <th>Без<br>К-адресов</th><th>Аномалии<br>Z</th><th>Неучт.<br>товар, шт</th><th>Доля<br>неучт.</th>
  <th>KPI<br>вчера → сего.</th><th>Статус</th>
</tr></thead>'''

CSS = r'''
*{box-sizing:border-box;margin:0;padding:0}
:root{--good:#1e7e34;--bad:#c0392b;--warn:#b45309;--flat:#64748b}
body{font-family:"Segoe UI",Arial,sans-serif;background:#eee;color:#222;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.wrap-pad{max-width:1280px;margin:0 auto;padding:18px}
h1,h2,h3{line-height:1.2}
.small{font-size:11px;color:var(--muted)}
/* ============ общие элементы ============ */
.delta{font-weight:700;white-space:nowrap}
.delta.good{color:var(--good)}.delta.bad{color:var(--bad)}.delta.flat{color:var(--flat);font-weight:600}
.sub{font-size:10.5px;color:var(--muted);font-weight:600}
.sub.good{color:var(--good)}.sub.bad{color:var(--bad)}.sub.flat{color:var(--flat)}
.lim{font-size:9px;color:var(--muted)}
.pill{display:inline-block;padding:2px 10px;border-radius:999px;font-size:10.5px;font-weight:800;letter-spacing:.04em;text-transform:uppercase}
.pill-ok{background:#e3f5e8;color:#1e7e34}.pill-warn{background:#fdeecd;color:#b45309}.pill-crit{background:#fdd9d9;color:#b91c1c}
.kpi-badge{display:inline-flex;align-items:center;justify-content:center;min-width:26px;height:24px;padding:0 6px;border-radius:6px;background:#e2e8f0;color:#334155;font-weight:800;font-size:12px}
.kpi-badge.cur{background:var(--accent,#0f766e);color:#fff}
.kpi-arrow{margin:0 6px;color:var(--muted);font-weight:700}
.c-otdel{font-weight:800;text-align:center}
.c-kpi{text-align:center;white-space:nowrap}
table.dash{width:100%;border-collapse:collapse;font-size:12px}
table.dash th{padding:8px 8px;text-align:left;font-size:10px;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);border-bottom:2px solid var(--line)}
table.dash td{padding:6px 8px;border-bottom:1px solid var(--line);vertical-align:middle}
table.dash tbody tr:nth-child(even){background:var(--zebra)}
tr.totals td{font-weight:800;background:var(--totalbg)!important;border-top:2px solid var(--accent)}
tr.st-crit td:first-child{box-shadow:inset 4px 0 0 var(--bad)}
tr.st-warn td:first-child{box-shadow:inset 4px 0 0 var(--warn)}
tr.st-ok td:first-child{box-shadow:inset 4px 0 0 var(--good)}
.chart{width:100%;height:auto}
.lbl{font-size:11px;fill:var(--muted);font-weight:700}
.val{font-size:10.5px;fill:var(--ink);font-weight:600}
.bar-bad{fill:#e05252}.bar-good{fill:#37a35c}.bar-flat{fill:#b9c4cf}
.track{fill:var(--track)}
.cov-ok{fill:#2f9e57}.cov-warn{fill:#e0a63a}.cov-crit{fill:#e05252}
.bar-prev{fill:#b6c2cf}.bar-cur{fill:var(--accent)}
.refline{stroke:var(--muted);stroke-width:1.5;opacity:.8}
.reftext{font-size:9.5px;fill:var(--muted);font-weight:700}
.ins-list{list-style:none}
.ins-list li{display:flex;gap:10px;align-items:flex-start;padding:7px 10px;border-radius:10px;margin-bottom:6px;background:var(--chip);border-left:4px solid transparent;font-size:12px;line-height:1.45}
.ins-list li.crit,.ins-list li.bad{border-left-color:var(--bad)}
.ins-list li.warn{border-left-color:var(--warn)}
.ins-list li.ok{border-left-color:var(--good)}
.ins-ico{flex:0 0 auto;font-weight:900;width:18px;text-align:center}
.ins-list li.crit .ins-ico,.ins-list li.bad .ins-ico{color:var(--bad)}
.ins-list li.warn .ins-ico{color:var(--warn)}
.ins-list li.ok .ins-ico{color:var(--good)}
.foot{margin-top:14px;padding-top:10px;border-top:1px dashed var(--line);font-size:10.5px;color:var(--muted);display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}
'''

THEME_A = r'''
body.theme-a{background:#e8e8e4}
.theme-a .page{max-width:1240px;margin:14px auto;background:#fff;box-shadow:0 2px 18px rgba(0,0,0,.18);padding:0 0 18px}
.theme-a .report-head{background:linear-gradient(135deg,#3f8f2f,#5aa843);color:#fff;padding:18px 26px;display:flex;justify-content:space-between;align-items:center;gap:18px}
.theme-a .rep-title{font-size:21px;font-weight:800;letter-spacing:.01em}
.theme-a .rep-sub{font-size:12px;opacity:.95;margin-top:3px}
.theme-a .rep-date{text-align:right}
.theme-a .rep-date .d{font-size:27px;font-weight:800}
.theme-a .rep-date .c{font-size:10.5px;text-transform:uppercase;letter-spacing:.08em;opacity:.95}
.theme-a h2.sec{font-size:13px;letter-spacing:.1em;text-transform:uppercase;color:#2f5b22;border-bottom:3px solid #92d050;padding:16px 26px 8px}
.theme-a .sheet{padding:0 26px}
.theme-a table.kv{width:100%;border-collapse:collapse;margin-top:10px;font-size:12px}
.theme-a table.kv th{background:#eaf5e2;border:1px solid #cfe3b8;padding:6px 8px;font-size:10.5px;text-transform:uppercase;color:#3a5a28;letter-spacing:.05em}
.theme-a table.kv td{border:1px solid #dfe9d0;padding:6px 8px}
.theme-a table.kv tr:nth-child(even) td{background:#fbfdf7}
.theme-a table.kv td:first-child{font-weight:600}
.theme-a table.kv td.num{text-align:right;font-variant-numeric:tabular-nums}
.theme-a{--line:#d8e4c8;--zebra:#fbfdf6;--totalbg:#eaf5e2;--accent:#3f8f2f;--muted:#5c6b52;--ink:#22331c;--track:#edf3e4;--chip:#f4f9ec}
.theme-a .notes{padding:0 26px}
.theme-a footer.report{display:flex;justify-content:space-between;gap:30px;margin:20px 26px 0;padding-top:14px;border-top:2px solid #d8e4c8;font-size:11px;color:#5c6b52}
.theme-a .sign{margin-top:26px}
@page{size:A4 landscape;margin:9mm}
@media print{
  body.theme-a{background:#fff}
  .theme-a .page{box-shadow:none;margin:0;max-width:none}
  .ins-list li{break-inside:avoid}
  table.dash{font-size:9px}
  table.dash td,table.dash th{padding:3px 5px}
  .report-head{background:#3f8f2f!important}
}
'''

THEME_B = r'''
body.theme-b{background:#e9edf3;--ink:#182233;--muted:#5b6b84;--line:#e2e7ef;--zebra:#f7f9fc;--totalbg:#eef4ff;--accent:#0f766e;--track:#e6ebf2;--chip:#f2f6fb}
.theme-b .topbar{background:#101d33;color:#fff}
.theme-b .topbar-in{max-width:1280px;margin:0 auto;padding:14px 22px;display:flex;justify-content:space-between;align-items:center;gap:18px}
.theme-b .brand{display:flex;align-items:center;gap:14px}
.theme-b .logo{width:46px;height:46px;border-radius:12px;background:linear-gradient(135deg,#14b8a6,#0f766e);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:20px;color:#04211d}
.theme-b .brand .t1{font-size:15px;font-weight:800;letter-spacing:.02em}
.theme-b .brand .t2{font-size:11px;color:#9fb2d0}
.theme-b .datebox{text-align:right}
.theme-b .datebox .d{font-size:23px;font-weight:800;color:#7df0dd}
.theme-b .datebox .c{font-size:10px;text-transform:uppercase;letter-spacing:.09em;color:#9fb2d0}
.theme-b .wrap{max-width:1280px;margin:0 auto;padding:18px 22px}
.theme-b .kpi-grid{display:grid;grid-template-columns:repeat(6,1fr);gap:12px}
@media(max-width:1100px){.theme-b .kpi-grid{grid-template-columns:repeat(3,1fr)}}
@media(max-width:640px){.theme-b .kpi-grid{grid-template-columns:repeat(2,1fr)}}
.kpi-card{background:#fff;border:1px solid var(--line);border-radius:14px;padding:12px 14px;box-shadow:0 1px 3px rgba(16,29,51,.06)}
.kpi-label{font-size:9.5px;text-transform:uppercase;letter-spacing:.07em;color:var(--muted);font-weight:800;min-height:28px}
.kpi-value{font-size:25px;font-weight:800;margin:6px 0 2px;font-variant-numeric:tabular-nums;color:var(--ink)}
.kpi-delta{font-size:11px;display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.kpi-hint{color:var(--muted);font-size:9.5px}
.tone-bad .kpi-value{color:var(--bad)}.tone-good .kpi-value{color:var(--good)}.tone-warn .kpi-value{color:#d97706}
.theme-b .alert-strip{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0}
.chip{display:inline-flex;align-items:center;gap:8px;background:#fff;border:1px solid var(--line);border-left:4px solid var(--bad);border-radius:10px;padding:7px 12px;font-size:11px;font-weight:700;color:#273449}
.chip.warn{border-left-color:#d97706}.chip.ok{border-left-color:#16a34a}
.chip .dot{width:9px;height:9px;border-radius:50%;background:var(--bad)}
.chip.warn .dot{background:#d97706}.chip.ok .dot{background:#16a34a}
.theme-b .grid-2{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:14px}
@media(max-width:1000px){.theme-b .grid-2{grid-template-columns:1fr}}
.theme-b .grid-main{display:grid;grid-template-columns:1.65fr 1fr;gap:14px}
@media(max-width:1000px){.theme-b .grid-main{grid-template-columns:1fr}}
.panel{background:#fff;border:1px solid var(--line);border-radius:14px;padding:16px;box-shadow:0 1px 3px rgba(16,29,51,.06)}
.panel h3{font-size:12px;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin-bottom:10px;border-bottom:2px solid var(--line);padding-bottom:8px}
.theme-b table.dash th{background:#f1f5fa}
'''

THEME_C = r'''
body.theme-c{background:#070d1a;color:#e8eefc;--ink:#e8eefc;--muted:#8ba0c6;--line:#1f2c48;--zebra:#101a33;--totalbg:#132448;--accent:#22d3ee;--track:#16233f;--chip:#101a33;--good:#34d399;--bad:#fb7185;--warn:#fbbf24;--flat:#7c8db5}
.theme-c .c-head{border-bottom:1px solid #1f2c48;background:linear-gradient(180deg,#0c1428,#070d1a)}
.theme-c .c-head-in{max-width:1500px;margin:0 auto;padding:14px 26px;display:flex;justify-content:space-between;align-items:center;gap:20px}
.live{display:flex;align-items:center;gap:10px;font-size:11px;letter-spacing:.18em;text-transform:uppercase;color:#7df0dd;font-weight:800}
.live-dot{width:11px;height:11px;border-radius:50%;background:#34d399;box-shadow:0 0 12px #34d399;animation:pulse 1.6s infinite}
@keyframes pulse{0%,100%{opacity:1;transform:scale(1)}50%{opacity:.5;transform:scale(.82)}}
.theme-c .c-title{font-size:17px;font-weight:800;letter-spacing:.05em;color:#fff}
.theme-c .c-sub{font-size:11px;color:#8ba0c6}
.theme-c .c-dates{text-align:right;font-variant-numeric:tabular-nums}
.theme-c .c-dates .now{font-size:30px;font-weight:900;color:#22d3ee;text-shadow:0 0 22px rgba(34,211,238,.45)}
.theme-c .c-dates .cmp{font-size:11px;color:#8ba0c6}
.theme-c .c-wrap{max-width:1500px;margin:0 auto;padding:16px 22px 20px}
.theme-c .c-tiles{display:grid;grid-template-columns:repeat(6,1fr);gap:12px}
@media(max-width:1200px){.theme-c .c-tiles{grid-template-columns:repeat(3,1fr)}}
@media(max-width:640px){.theme-c .c-tiles{grid-template-columns:repeat(2,1fr)}}
.theme-c .kpi-card{background:linear-gradient(160deg,#0e1730,#0b1226);border:1px solid #1f2c48;border-radius:16px;box-shadow:0 0 0 1px rgba(34,211,238,.04),0 6px 22px rgba(0,0,0,.45)}
.theme-c .kpi-value{color:#fff;font-size:26px;text-shadow:0 0 18px rgba(125,240,221,.25)}
.theme-c .kpi-label{color:#8ba0c6}
.theme-c .c-mid{display:grid;grid-template-columns:1.5fr 1fr;gap:14px;margin:14px 0}
@media(max-width:1050px){.theme-c .c-mid{grid-template-columns:1fr}}
.c-panel{background:#0e1730;border:1px solid #1f2c48;border-radius:16px;padding:16px}
.c-panel h3{font-size:12px;letter-spacing:.14em;text-transform:uppercase;color:#7df0dd;margin-bottom:10px;padding-bottom:10px;border-bottom:1px solid #1f2c48}
.theme-c .ins-list li{background:#101a33;color:#cdd8f0;font-size:12.5px}
.theme-c table.dash{font-size:11px;color:#cdd8f0}
.theme-c table.dash th{color:#8ba0c6;border-bottom-color:#1f2c48;background:#0c1428}
.theme-c table.dash td{border-bottom-color:#16223e}
.theme-c table.dash tbody tr:nth-child(even){background:#0f1830}
.theme-c .pill-ok{background:#0f2b1e;color:#34d399}.theme-c .pill-warn{background:#2b2210;color:#fbbf24}.theme-c .pill-crit{background:#2e1220;color:#fb7185}
.theme-c .kpi-badge{background:#1c2a48;color:#cdd8f0}.theme-c .kpi-badge.cur{background:#22d3ee;color:#032830}
.theme-c .bar-bad{fill:#fb7185}.theme-c .bar-good{fill:#34d399}.theme-c .bar-flat{fill:#3a4a70}
.theme-c .track{fill:#16233f}.theme-c .cov-ok{fill:#22c55e}.theme-c .cov-warn{fill:#fbbf24}.theme-c .cov-crit{fill:#fb7185}
.theme-c .bar-prev{fill:#31405f}.theme-c .bar-cur{fill:#22d3ee}
.theme-c .val{fill:#dbe6ff}.theme-c .lbl{fill:#8ba0c6}.theme-c .refline{stroke:#8ba0c6}.theme-c .reftext{fill:#8ba0c6}
.theme-c tr.st-crit td:first-child{box-shadow:inset 4px 0 0 #fb7185}
.theme-c tr.st-warn td:first-child{box-shadow:inset 4px 0 0 #fbbf24}
.theme-c tr.st-ok td:first-child{box-shadow:inset 4px 0 0 #34d399}
.theme-c tr.totals td{background:#132448!important;border-top-color:#22d3ee;color:#fff}
'''

def insights_html(ins, icons=('✖','▼','!','▲')):
    icon = {'crit':'✖','bad':'▼','warn':'!','ok':'▲'}
    items = []
    for lvl, text in ins:
        items.append(f'<li class="{lvl}"><span class="ins-ico">{icon.get(lvl, "•")}</span><span>{text}</span></li>')
    return '<ul class="ins-list">' + '\n'.join(items) + '</ul>'

def summary_rows(cur, prev, dl):
    def row(name, p, c, dhtml, dcls, neutral=False):
        cls = 'flat' if neutral else dcls
        return f'<tr><td>{name}</td><td class="num">{p}</td><td class="num"><b>{c}</b></td><td class="num"><span class="delta {cls}">{dhtml}</span></td></tr>'
    rows = [
        row('Артикулов в запасе', fmt_int(prev['zapas']), fmt_int(cur['zapas']), fmt_delta(dl['zapas']), 'flat', neutral=True),
        row('— из них должны иметь адрес', fmt_int(prev['dolzhny']), fmt_int(cur['dolzhny']), fmt_delta(dl['dolzhny']), 'flat', neutral=True),
        row('Артикулов с К-адресом', fmt_int(prev['kaddr']), fmt_int(cur['kaddr']), fmt_delta(dl['kaddr']), 'flat', neutral=True),
        row('Имеют К-адрес, %', fmt_pct(prev['imeut']), fmt_pct(cur['imeut']), fmt_pp(dl['imeut']), sign_cls(dl['imeut'], True)),
        row('Артикулов без К-адресов', fmt_int(prev['bez_ad']), fmt_int(cur['bez_ad']), fmt_delta(dl['bez_ad']), sign_cls(dl['bez_ad'], False)),
        row('— из них имеют Z-адрес', fmt_int(prev['zaddr']), fmt_int(cur['zaddr']), fmt_delta(dl['zaddr']), 'flat', neutral=True),
        row('Артикулов с недостаточ. вместимостью', fmt_int(prev['nedost']), fmt_int(cur['nedost']), fmt_delta(dl['nedost']), sign_cls(dl['nedost'], False)),
        row('Аномалии Z', fmt_int(prev['anom']), fmt_int(cur['anom']), fmt_delta(dl['anom']), sign_cls(dl['anom'], False)),
        row('Неучтённый товар, шт', fmt_int(prev['neuc']), fmt_int(cur['neuc']), fmt_delta(dl['neuc']) + f" ({dl['neuc']/prev['neuc']*100:+.1f}%)".replace('.', ','), sign_cls(dl['neuc'], False)),
        row('Доля неучтённых товаров', fmt_pct(prev['neuc_share']), fmt_pct(cur['neuc_share']), fmt_pp(dl['neuc_share']), sign_cls(dl['neuc_share'], False)),
        row('Выполнено KPI, баллов (из 75)', fmt_int(prev['kpi_sum']), fmt_int(cur['kpi_sum']), fmt_delta(dl['kpi_sum']), sign_cls(dl['kpi_sum'], True)),
        row('KPI средний (из 5)', f"{prev['kpi_avg']:.2f}".replace('.', ','), f"{cur['kpi_avg']:.2f}".replace('.', ','), fmt_delta(dl['kpi_avg'], '', 2), sign_cls(dl['kpi_avg'], True)),
    ]
    return '\n'.join(rows)

TABLE_HEAD_FULL = TABLE_HEAD  # alias

def html_page(title, css_extra, body):
    return f'''<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>{CSS}\n{css_extra}</style>
</head>
<body>
{body}
</body>
</html>'''

def sources_line(daily_name, gen_ts, prev_src=None):
    prev_txt = f'«{prev_src}» (динамика)' if prev_src else '«1 адреска. основной дашборд.xlsx» (история)'
    return (f'Источник: «{daily_name}» (текущий день) + {prev_txt} · '
            f'Магазин 075 Владивосток · Регион 8 · сформировано {gen_ts}')

def render_a(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=None):
    body = f'''<div class="page">
  <header class="report-head">
    <div>
      <div class="rep-sub" style="text-transform:uppercase;letter-spacing:.14em;font-size:10.5px;opacity:.9">АХ · Адресный контроль</div>
      <div class="rep-title">Адресная программа — магазин 075 Владивосток</div>
      <div class="rep-sub">Регион 8 · отделы 1–15 · ежедневный контроль адресного хранения</div>
    </div>
    <div class="rep-date">
      <div class="c">Данные на</div>
      <div class="d">{cur_lab}</div>
      <div class="c">динамика к {prev_lab}</div>
    </div>
  </header>

  <h2 class="sec">1 · Сводка по магазину (итоги по 15 отделам)</h2>
  <div class="sheet"><table class="kv">
    <thead><tr><th>Показатель</th><th>{prev_lab}</th><th>{cur_lab}</th><th>Δ</th></tr></thead>
    <tbody>
{summary_rows(cur, prev, dl)}
    </tbody>
  </table></div>

  <h2 class="sec">2 · По отделам — {cur_lab} с динамикой к {prev_lab}</h2>
  <div class="sheet"><table class="dash">{TABLE_HEAD_FULL}
    <tbody>
{table_rows_html(dr, limits)}
    </tbody>
    <tfoot>
{totals_row_html(cur, prev, dl)}
    </tfoot>
  </table></div>

  <h2 class="sec">3 · Динамика «без К-адресов» по отделам (Δ {cur_lab[:5]} − {prev_lab[:5]})</h2>
  <div class="sheet">
    {svg_diverging(dr, 'd_bez_ad', 'отдел', width=1150, row_h=24)}
    <div class="small" style="margin:6px 0 0">Правее нуля (красные столбики) — ухудшение: артикулы без К-адреса прибавились. Левее нуля (зелёные) — сокращение.</div>
  </div>

  <h2 class="sec">4 · Зоны внимания</h2>
  <div class="notes">
    {insights_html(ins)}
  </div>

  <footer class="report">
    <div>{sources_line(daily_name, gen_ts, prev_src)}<br>Печать: формат A4, альбомная · версия A «Отчёт»</div>
    <div class="sign">Составил: ________________<br><br>Согласовал: ________________</div>
  </footer>
</div>'''
    return html_page(f'АХ · Отчёт 08.12.2026'.replace('08.12.2026', cur_lab), THEME_A, body)

def kpi_cards(cur, prev, dl):
    cards = [
        kpi_card(fmt_int(cur['zapas']), delta_chip(dl['zapas'], True) + f'<span class="kpi-hint">было {fmt_int(prev["zapas"])}</span>',
                 'Артикулов в запасе', '', tone='neutral'),
        kpi_card(fmt_pct(cur['imeut']), f'<span class="delta {sign_cls(dl["imeut"], True)}">{arrow(dl["imeut"], True)} {fmt_pp(dl["imeut"])}</span><span class="kpi-hint">было {fmt_pct(prev["imeut"])}</span>',
                 'Имеют К-адрес', '', tone='neutral'),
        kpi_card(fmt_int(cur['bez_ad']), delta_chip(dl['bez_ad'], False) + f'<span class="kpi-hint">было {fmt_int(prev["bez_ad"])}</span>',
                 'Артикулов без К-адресов', '', tone='bad' if dl['bez_ad'] > 0 else 'good'),
        kpi_card(fmt_int(cur['anom']), delta_chip(dl['anom'], False) + f'<span class="kpi-hint">было {fmt_int(prev["anom"])}</span>',
                 'Аномалии Z', '', tone='good' if dl['anom'] <= 0 else 'bad'),
        kpi_card(fmt_int(cur['neuc']), delta_chip(dl['neuc'], False) + f'<span class="kpi-hint">было {fmt_int(prev["neuc"])} · {dl["neuc"]/prev["neuc"]*100:+.1f}%</span>'.replace('.', ','),
                 'Неучтённый товар, шт', '', tone='bad' if dl['neuc'] > 0 else 'good'),
        kpi_card(f"{cur['kpi_sum']:.0f}<span style='font-size:15px;color:var(--muted)'> / 75</span>", f'<span class="delta {sign_cls(dl["kpi_sum"], True)}">{arrow(dl["kpi_sum"], True)} {fmt_delta(dl["kpi_sum"])}</span><span class="kpi-hint">средний {cur["kpi_avg"]:.2f} из 5</span>'.replace('.', ','),
                 'Выполнено KPI', '', tone='good' if dl['kpi_sum'] >= 0 else 'bad'),
    ]
    return '\n'.join(cards)

def alert_chips(dr, cur, limits):
    chips = []
    for r in dr:
        if r['status'] == 'crit':
            chips.append(('crit', f"Отдел {r['отдел']} · К-адрес {fmt_pct(r['imeut'], 1)} · KPI {r['kpi']:.0f} из 5"))
    over = 0
    if limits:
        over = sum(1 for r in dr if (limits.get(r['отдел'], {}).get('limit') or 0) and r['neuc'] > limits[r['отдел']]['limit'])
    if over:
        chips.append(('warn', f'{over} отделов сверх лимита НТ (пред. допустимое)'))
    worst = max(dr, key=lambda r: r['d_bez_ad'])
    if worst['d_bez_ad'] > 0:
        chips.append(('warn', f"Отдел {worst['отдел']} · без К-адресов {fmt_delta(worst['d_bez_ad'])}"))
    goods = [r for r in dr if (r['kpi_prev'] is not None and r['kpi'] is not None and r['kpi'] > r['kpi_prev'])]
    if goods:
        chips.append(('ok', 'KPI вырос: ' + ', '.join(f"отд {r['отдел']} ({r['kpi_prev']:.0f}→{r['kpi']:.0f})" for r in goods)))
    out = []
    for cls, text in chips:
        c = 'chip' if cls == 'crit' else f'chip {cls}'
        out.append(f'<span class="{c}"><span class="dot"></span>{text}</span>')
    return '\n'.join(out)

def render_b(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=None):
    body = f'''<header class="topbar"><div class="topbar-in">
  <div class="brand">
    <div class="logo">АХ</div>
    <div><div class="t1">Адресная программа · магазин 075 Владивосток</div>
    <div class="t2">Регион 8 · отделы 1–15 · контроль адресного хранения</div></div>
  </div>
  <div class="datebox"><div class="d">{cur_lab}</div><div class="c">динамика к {prev_lab}</div></div>
</div></header>
<main class="wrap">
  <div class="kpi-grid">
{kpi_cards(cur, prev, dl)}
  </div>
  <div class="alert-strip">
{alert_chips(dr, cur, limits)}
  </div>
  <div class="grid-2">
    <section class="panel"><h3>Покрытие К-адресами по отделам, %</h3>
      {svg_coverage(dr, width=560)}
      <div class="small">Пунктир — целевой уровень 95%. Красные столбики — критично (&lt;90%), жёлтые — внимание (&lt;97%).</div>
    </section>
    <section class="panel"><h3>Неучтённый товар, шт — {prev_lab[:5]} vs {cur_lab[:5]}</h3>
      {svg_grouped_neuc(dr, width=560)}
      <div class="small">Итого: {fmt_int(prev['neuc'])} → {fmt_int(cur['neuc'])} шт ({fmt_delta(dl['neuc'])}). Доля неучт.: {fmt_pct(prev['neuc_share'])} → {fmt_pct(cur['neuc_share'])}.</div>
    </section>
  </div>
  <div class="grid-main">
    <section class="panel"><h3>Детализация по отделам — {cur_lab}</h3>
      <div style="overflow-x:auto"><table class="dash">{TABLE_HEAD_FULL}
        <tbody>
{table_rows_html(dr, limits)}
        </tbody>
        <tfoot>
{totals_row_html(cur, prev, dl)}
        </tfoot>
      </table></div>
    </section>
    <aside class="panel"><h3>Зоны внимания</h3>
      {insights_html(ins)}
    </aside>
  </div>
  <footer class="foot"><span>{sources_line(daily_name, gen_ts, prev_src)}</span><span>Версия B · Executive</span></footer>
</main>'''
    return html_page(f'АХ · 075 Владивосток · {cur_lab}', THEME_B, body)

def render_c(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=None):
    crit_ins = [i for i in ins if i[0] in ('crit', 'bad')]
    ok_ins = [i for i in ins if i[0] == 'ok']
    body = f'''<header class="c-head"><div class="c-head-in">
  <div class="live"><span class="live-dot"></span>АХ · Операционная панель</div>
  <div style="text-align:center"><div class="c-title">МАГАЗИН 075 · ВЛАДИВОСТОК</div><div class="c-sub">Регион 8 · отделы 1–15 · адресное хранение</div></div>
  <div class="c-dates"><div class="now">{cur_lab}</div><div class="cmp">динамика к {prev_lab}</div></div>
</div></header>
<main class="c-wrap">
  <div class="c-tiles">
{kpi_cards(cur, prev, dl)}
  </div>
  <div class="c-mid">
    <section class="c-panel"><h3>Покрытие К-адресами · %</h3>
      {svg_coverage(dr, width=640, row_h=24)}
      <div class="small" style="color:#8ba0c6;margin-top:6px">Цель 95% · красное &lt; 90% · жёлтое &lt; 97% · зелёное ≥ 97%</div>
    </section>
    <aside class="c-panel"><h3>Топ проблем</h3>
      {insights_html(crit_ins if crit_ins else ok_ins)}
      <h3 style="margin-top:14px">Что улучшилось</h3>
      {insights_html(ok_ins if ok_ins else [('ok', 'Без изменений')])}
    </aside>
  </div>
  <section class="c-panel"><h3>Все отделы · {cur_lab} к {prev_lab}</h3>
    <div style="overflow-x:auto"><table class="dash">{TABLE_HEAD_FULL}
      <tbody>
{table_rows_html(dr, limits)}
      </tbody>
      <tfoot>
{totals_row_html(cur, prev, dl)}
      </tfoot>
    </table></div>
  </section>
  <footer class="foot" style="border-color:#1f2c48"><span>{sources_line(daily_name, gen_ts, prev_src)}</span><span>Версия C · ТВ / тёмная тема</span></footer>
</main>'''
    return html_page(f'АХ · ТВ-панель · {cur_lab}', THEME_C, body)

INDEX_CSS = r'''
body{font-family:"Segoe UI",Arial,sans-serif;background:#eef1f6;color:#1c2733}
.hub{max-width:1100px;margin:0 auto;padding:34px 20px}
.hub .eyebrow{font-size:11px;letter-spacing:.16em;text-transform:uppercase;color:#0f766e;font-weight:800}
.hub h1{font-size:28px;margin:6px 0 4px}
.hub p.lead{color:#5b6b84;font-size:14px;max-width:760px}
.cards{display:grid;grid-template-columns:repeat(5,1fr);gap:14px;margin-top:22px}
@media(max-width:1300px){.cards{grid-template-columns:repeat(3,1fr)}}@media(max-width:900px){.cards{grid-template-columns:repeat(2,1fr)}}@media(max-width:640px){.cards{grid-template-columns:1fr}}
.card{background:#fff;border:1px solid #e2e7ef;border-radius:16px;overflow:hidden;text-decoration:none;color:inherit;box-shadow:0 1px 4px rgba(16,29,51,.07);transition:transform .15s, box-shadow .15s;display:flex;flex-direction:column}
.card:hover{transform:translateY(-3px);box-shadow:0 10px 30px rgba(16,29,51,.16)}
.thumb{height:150px;display:flex;align-items:center;justify-content:center;font-size:44px;font-weight:900;letter-spacing:.03em}
.thumb-a{background:linear-gradient(135deg,#3f8f2f,#92d050);color:#fff}
.thumb-b{background:linear-gradient(135deg,#101d33,#0f766e);color:#7df0dd}
.thumb-c{background:#070d1a;color:#22d3ee;border-bottom:2px solid #22d3ee}
.thumb-d{background:linear-gradient(135deg,#2c7a22,#57b23a);color:#fff}
.thumb-e{background:linear-gradient(135deg,#155e75,#0e7490);color:#a5f3fc}
.card .body{padding:16px 18px}
.card h2{font-size:17px;margin-bottom:6px}
.card p{font-size:12px;color:#5b6b84;line-height:1.5;min-height:54px}
.tagrow{display:flex;gap:6px;flex-wrap:wrap;margin-top:10px}
.tag{font-size:10px;font-weight:800;text-transform:uppercase;letter-spacing:.05em;background:#eef2f7;color:#41556f;border-radius:6px;padding:3px 8px}
.howto{margin-top:26px;background:#101d33;color:#cdd8f0;border-radius:14px;padding:16px 20px;font-size:12.5px;line-height:1.6}
.howto code{background:#1f2c48;border-radius:6px;padding:1px 7px;color:#7df0dd;font-size:11.5px}
.howto .t{color:#7df0dd;font-weight:800;text-transform:uppercase;font-size:11px;letter-spacing:.12em;margin-bottom:6px}
'''

def render_index(cur_lab, prev_lab, gen_ts, daily_name):
    body = f'''<div class="hub">
  <div class="eyebrow">АХ · Адресная программа · магазин 075 Владивосток</div>
  <h1>Аш — дашборд за {cur_lab}: три варианта оформления</h1>
  <p class="lead">Все три варианта построены на одних и тех же данных: {cur_lab} в сравнении с {prev_lab} (динамика ко вчерашнему дню). Отличия — подача: печать/отчёт, управленческая панель или ТВ-экран. Откройте каждый, выберите лучший.</p>
  <div class="cards">
    <a class="card" href="slide.html">
      <div class="thumb thumb-d">D</div>
      <div class="body">
        <h2>D · Слайд на один экран <span class="tag" style="background:#d9ecb9;color:#2c5a1e;vertical-align:1px">новое</span></h2>
        <p>Всё в одном кадре 16:9: зелёная сводка «ИТОГО» слева, разукрашенная таблица по отделам справа, полоса ключевых сигналов снизу. Крупные цифры, цветные ячейки (лучше/хуже), как в вашем Excel — но чисто и на один слайд.</p>
        <div class="tagrow"><span class="tag">16:9 слайд</span><span class="tag">Как в Excel</span><span class="tag">Вся сводка + динамика</span></div>
      </div>
    </a>
    <a class="card" href="slide2.html">
      <div class="thumb thumb-e">E</div>
      <div class="body">
        <h2>E · Слайд «Метрика + РАНГ» <span class="tag" style="background:#d9e8fb;color:#155e75;vertical-align:1px">новое</span></h2>
        <p>Тот же слайд, но у каждой метрики рядом — свой узкий столбец «РАНГ» с местом магазина 075 в стране по этому отделу (1 = лучший): топ-10% зелёным, худшие 10% красным. Появятся при выгрузке со снятым фильтром.</p>
        <div class="tagrow"><span class="tag">16:9</span><span class="tag">РАНГ в отдельной колонке</span><span class="tag">По каждой метрике</span></div>
      </div>
    </a>
    <a class="card" href="variant-a.html">
      <div class="thumb thumb-a">A</div>
      <div class="body">
        <h2>A · Отчёт АХ (печатный)</h2>
        <p>Классический отчёт в стиле вашего Excel: сводка итогов, таблица по отделам с Δ к 07.12, график «без К-адресов», блок «Зоны внимания». Формат A4, альбомная, можно печатать/сохранять в PDF.</p>
        <div class="tagrow"><span class="tag">Печать A4</span><span class="tag">Как в Excel</span><span class="tag">Моно-таблица</span></div>
      </div>
    </a>
    <a class="card" href="variant-b.html">
      <div class="thumb thumb-b">B</div>
      <div class="body">
        <h2>B · Executive Dashboard</h2>
        <p>Светлая управленческая панель: 6 KPI-карточек вверху, полоса критичных сигналов, графики «покрытие К-адресами %» и «неучтённый товар», полная таблица и колонка «Зоны внимания» справа.</p>
        <div class="tagrow"><span class="tag">Руководству</span><span class="tag">Карточки + графики</span><span class="tag">Светлая тема</span></div>
      </div>
    </a>
    <a class="card" href="variant-c.html">
      <div class="thumb thumb-c">C</div>
      <div class="body">
        <h2>C · ТВ-панель (тёмная)</h2>
        <p>Контрастная тёмная панель для экрана в операционной: крупные неоновые KPI, пульс «live», «Топ проблем» крупным текстом, таблица по отделам внизу. Читается с 3–5 метров.</p>
        <div class="tagrow"><span class="tag">ТВ / большой экран</span><span class="tag">Тёмная тема</span><span class="tag">Крупные цифры</span></div>
      </div>
    </a>
  </div>
  <div class="howto">
    <div class="t">Как обновлять завтра</div>
    1. Заливаете в репозиторий файл <code>Данные из АХ 09.12.2026 ….xlsx</code><br>
    2. Запускаете: <code>python3 dashboard/build_dashboard.py "Данные из АХ 09.12.2026 ….xlsx"</code><br>
    3. Прошлый день (08.12) подхватывается автоматически из «1 адреска. основной дашборд.xlsx» — динамика посчитается сама.<br>
    <span style="opacity:.75">Сформировано {gen_ts} · Источник данных: {daily_name}</span>
  </div>
</div>'''
    return f'''<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>АХ · Варианты дашборда · {cur_lab}</title>
<style>{INDEX_CSS}</style></head><body>{body}</body></html>'''

def parse_daily(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    # заголовок: первая строка, где есть ячейка 'Отдел'
    hr = None
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row and any(_norm(c) == 'отдел' for c in row):
            hr = i
            break
    if hr is None:
        sys.exit('В ежедневном файле не найден заголовок с колонкой «Отдел»')
    rows, hdr = read_block(ws, hr)
    return rows

def parse_previous(main_path, cur_date):
    """Выбрать блок с датой СТРОГО РАНЬШЕ текущей (текущий день лежит в нашей же ежедневной выгрузке)."""
    wb = openpyxl.load_workbook(main_path, data_only=True)
    ws = wb['Ежедневно'] if 'Ежедневно' in wb.sheetnames else wb[wb.sheetnames[0]]
    heads = find_header(ws)
    if not heads:
        sys.exit('В основном дашборде не найдено ни одного блока с данными')

    blocks = []
    for h in heads:
        rows, hdr = read_block(ws, h)
        if not rows:
            continue
        labs = []
        for cell in hdr:
            if cell is None:
                continue
            m = re.findall(r'(\d{2})\.(\d{2})(?:\.(\d{2,4}))?', str(cell))
            for dd, mm, yy in m:
                yyyy = int(yy) + 2000 if yy and int(yy) < 100 else (int(yy) if yy else cur_date.year)
                try:
                    d = date(yyyy, int(mm), int(dd))
                except ValueError:
                    continue
                if d > cur_date:  # перенос года, напр. 31.12 при текущей 02.01
                    try:
                        d = date(yyyy - 1, int(mm), int(dd))
                    except ValueError:
                        continue
                labs.append(d)
        block_date = max(labs) if labs else None
        blocks.append((block_date, h, rows, hdr))

    dated = [b for b in blocks if b[0] is not None]
    older = [b for b in dated if b[0] < cur_date]
    if older:
        older.sort(key=lambda b: b[0])
        block_date, h, rows, hdr = older[-1]
    else:
        # нет меток дат — берём предпоследний блок (последний, если только он и есть)
        blocks.sort(key=lambda b: b[1])
        pick = blocks[-2] if len(blocks) >= 2 else blocks[-1]
        block_date, h, rows, hdr = pick
        print(f'⚠ метки дат в блоках не распознаны — взят блок строки {h} как «прошлый день»')

    limits = read_limits(ws, h)
    prev_lab = block_date.strftime('%d.%m.%Y') if block_date else None
    print(f'Предыдущий день из дашборда: {prev_lab or "?"} (блок строка {h}, {len(rows)} отделов)')
    return rows, prev_lab, limits

def _iter_daily_files():
    """Все датированные файлы выгрузки в корне репозитория: [(date, имя)]."""
    import glob
    prefix = re.compile(r'^(вся\s+страна\s+ах|данные\s+из\s+ах)', re.IGNORECASE)
    out = []
    for f in glob.glob('*.xlsx'):
        if prefix.match(f):
            d = parse_name_date(f)
            if d:
                out.append((d, f))
    return out

def discover_daily():
    """Найти свежайший файл выгрузки в корне репозитория (по дате в имени)."""
    files = _iter_daily_files()
    if not files:
        return None
    files.sort(key=lambda t: t[0])
    return files[-1][1]

def discover_prev_daily(cur_date):
    """Самая свежая выгрузка со строго более ранней датой — база для динамики (или None)."""
    files = [(d, f) for d, f in _iter_daily_files() if d < cur_date]
    if not files:
        return None
    files.sort(key=lambda t: t[0])
    return files[-1][1]

def read_latest_limits(main_path):
    """Лимиты НТ из ПОСЛЕДНЕГО блока истории (нормативы — берём свежайшие доступные). None при ошибке."""
    try:
        wb = openpyxl.load_workbook(main_path, data_only=True)
        ws = wb['Ежедневно'] if 'Ежедневно' in wb.sheetnames else wb[wb.sheetnames[0]]
        heads = find_header(ws)
        if not heads:
            return None
        return read_limits(ws, heads[-1])
    except Exception as e:
        print(f'⚠ лимиты НТ не прочитаны ({e}) — слайд без лимитов')
        return None

def find_my_key(shops, my_digits='75'):
    for k in shops:
        if k.split('|')[-1] == my_digits:
            return k
    if len(shops) == 1:
        return next(iter(shops))
    return None

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('daily', nargs='?', default=None,
                    help='Файл АХ за текущий день (по умолчанию — свежий «Вся страна АХ *.xlsx» / «Данные из АХ *.xlsx» в корне)')
    ap.add_argument('--main', default=MAIN_XLSX, help='Основной дашборд (история, запасной источник «вчера» и лимитов НТ)')
    ap.add_argument('--prev', default=None, help='Явный файл-база для динамики (по умолчанию — самый свежий датированный файл до текущего дня)')
    ap.add_argument('--outdir', default='dashboard', help='Куда сохранять html')
    ap.add_argument('--variants', default='e', help='Финальный вариант (e). a,b,c,d — старые, для истории')
    ap.add_argument('--shop', default='75', help='Номер магазина для вывода (по умолчанию 75)')
    ap.add_argument('--date', default=None,
                    help='Дата данных файла дня, если её нет в имени файла, напр. 09.12.2026 (ДД.ММ[.ГГ[ГГ]])')
    a = ap.parse_args()

    daily = a.daily
    if daily is None:
        daily = discover_daily()
        if daily is None:
            sys.exit('Не найден файл выгрузки в корне репозитория («Вся страна АХ *.xlsx» или «Данные из АХ *.xlsx»)')
        print('Автовыбор файла дня:', daily)

    if a.date:
        cur_date = parse_name_date(a.date.strip())
        if cur_date is None:
            sys.exit(f'--date: не понял формат даты: {a.date!r} (нужно ДД.ММ.ГГГГ, напр. 10.12.2026)')
    else:
        cur_date = parse_daily_date(daily)
    cur_lab = cur_date.strftime('%d.%m.%Y')
    prev_lab = (cur_date - timedelta(days=1)).strftime('%d.%m.%Y')

    shops, filter_line = parse_all_shops(daily)
    my_key = find_my_key(shops, a.shop)
    if my_key is None:
        sys.exit(f'В файле «{daily}» не найден магазин {a.shop}')
    cur_rows = shops[my_key]
    n_stores = len(shops)
    ranks = compute_ranks(shops, my_key)
    print(f'Магазинов в файле: {n_stores} · отделов у вашего магазина: {len(cur_rows)}'
          + (' · ранги по стране посчитаны' if n_stores > 1 else ' · ранги н/д (только ваш магазин)'))
    if filter_line:
        print('Фильтры выгрузки:', filter_line)

    prev_rows = None
    prev_src = None
    limits = None
    if a.prev:
        pdate = parse_name_date(a.prev)
        if pdate is None:
            sys.exit(f'--prev: не удалось распознать дату в имени файла: {a.prev!r} (нужно ДД.ММ.ГГГГ)')
        shops_p, _ = parse_all_shops(a.prev)
        mk = find_my_key(shops_p, a.shop)
        if mk is None:
            sys.exit(f'В файле «{a.prev}» не найден магазин {a.shop}')
        prev_rows, prev_lab, prev_src = shops_p[mk], pdate.strftime('%d.%m.%Y'), os.path.basename(a.prev)
        limits = read_latest_limits(a.main)
        print(f'Предыдущий день из указанного файла: {prev_lab} ({a.prev})')
    else:
        prev_file = discover_prev_daily(cur_date)
        if prev_file:
            pdate = parse_name_date(prev_file)
            shops_p, _ = parse_all_shops(prev_file)
            mk = find_my_key(shops_p, a.shop)
            if mk is not None:
                prev_rows, prev_lab, prev_src = shops_p[mk], pdate.strftime('%d.%m.%Y'), os.path.basename(prev_file)
                limits = read_latest_limits(a.main)
                print(f'Предыдущий день из файла дня-1: {prev_lab} ({prev_file})')
            else:
                print(f'⚠ в «{prev_file}» нет магазина {a.shop} — беру историю')
    if prev_rows is None:
        prev_rows, lab, limits = parse_previous(a.main, cur_date)
        if lab:
            prev_lab = lab
        prev_src = None

    cur, prev = aggregate(cur_rows), aggregate(prev_rows)
    dl = deltas(cur, prev)
    dr = dept_rows(cur_rows, prev_rows)
    ins = build_insights(dr, cur, prev, dl, limits, prev_lab, cur_lab)

    gen_ts = datetime.now().strftime('%d.%m.%Y %H:%M')
    daily_name = daily.split('/')[-1]

    os.makedirs(a.outdir, exist_ok=True)
    variants = [v.strip().lower() for v in a.variants.split(',') if v.strip()]
    for v in variants:
        if v == 'd':
            html = render_d(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits,
                            ranks=ranks, n_stores=n_stores, filter_line=filter_line)
        elif v == 'a':
            html = render_a(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=prev_src)
        elif v == 'b':
            html = render_b(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=prev_src)
        elif v == 'c':
            html = render_c(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits, prev_src=prev_src)
        elif v == 'e':
            html = render_e(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits,
                            ranks=ranks, n_stores=n_stores, filter_line=filter_line)
        else:
            sys.exit(f'Неизвестный вариант: {v}')
        if v != 'e':
            with open(f'{a.outdir}/variant-{v}.html', 'w', encoding='utf-8') as f:
                f.write(html)
            print('✓', f'{a.outdir}/variant-{v}.html')
        if v == 'e':
            for extra in ('слайд.html', f'слайд-{cur_lab}.html'):
                with open(f'{a.outdir}/{extra}', 'w', encoding='utf-8') as f:
                    f.write(html)
                print('✓', f'{a.outdir}/{extra}')
        if v == 'd':
            for extra in ('slide.html', f'слайд-{cur_lab}.html'):
                with open(f'{a.outdir}/{extra}', 'w', encoding='utf-8') as f:
                    f.write(html)
                print('✓', f'{a.outdir}/{extra}')
    if 'a' in variants and 'b' in variants and 'c' in variants:
        with open(f'{a.outdir}/index.html', 'w', encoding='utf-8') as f:
            f.write(render_index(cur_lab, prev_lab, gen_ts, daily_name))
        print('✓', f'{a.outdir}/index.html')


# ============================================================
# Вариант D · «Слайд на один экран» — сводка + динамика как в Excel
# Фиксированный холст 1600×900, масштабируется под окно/печать A4 (альбомная)
# ============================================================

THEME_D = r'''
@page{size:A4 landscape;margin:6mm}
body.theme-d{background:#1a1e24;overflow:hidden}
.theme-d .fit{position:fixed;inset:0;display:flex;align-items:center;justify-content:center}
.slide{width:1600px;height:900px;background:#ffffff;color:#1d2a1a;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.5);transform-origin:center center;overflow:hidden}
.slide-head{background:linear-gradient(135deg,#2c7a22 0%,#3f9e2f 55%,#57b23a 100%);color:#fff;padding:10px 22px;display:flex;align-items:center;justify-content:space-between;gap:16px;flex:0 0 auto}
.slide-head .l{display:flex;align-items:center;gap:16px}
.slide-head .badge{width:52px;height:52px;border-radius:12px;background:rgba(255,255,255,.22);border:2px solid rgba(255,255,255,.55);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:19px;letter-spacing:.02em}
.slide-head .shop{font-size:22px;font-weight:800;line-height:1.1}
.slide-head .region{font-size:11px;opacity:.92;letter-spacing:.06em;text-transform:uppercase;margin-top:2px}
.slide-head .r{text-align:right}
.slide-head .today{font-size:44px;font-weight:900;line-height:.95;font-variant-numeric:tabular-nums;text-shadow:0 2px 8px rgba(0,0,0,.25)}
.slide-head .today span{font-size:13px;font-weight:700;display:block;letter-spacing:.12em;text-transform:uppercase;opacity:.95;margin-top:4px}
.slide-body{flex:1;display:grid;grid-template-columns:485px 1fr;gap:12px;padding:12px 16px 10px;min-height:0}
.panel-x{background:#fff;border:1.5px solid #cfe0b8;border-radius:12px;display:flex;flex-direction:column;min-height:0;overflow:hidden}
.panel-x h3{background:#eef6e4;color:#2c5a1e;font-size:12.5px;letter-spacing:.1em;text-transform:uppercase;padding:7px 14px;border-bottom:1.5px solid #cfe0b8;display:flex;justify-content:space-between;align-items:center;gap:10px;flex:0 0 auto}
.panel-x h3 .h3-note{font-size:10px;letter-spacing:.03em;color:#57704a;text-transform:none;font-weight:600}
table.sum{width:100%;border-collapse:collapse;font-size:14px;font-variant-numeric:tabular-nums;border:1.5px solid #b7c9a0}
table.sum th{background:#f7fbf0;color:#4a6134;font-size:10px;text-transform:uppercase;letter-spacing:.06em;padding:4px 8px;text-align:right;border-right:1px solid #d5dfc2}
table.sum th:first-child{text-align:left}
table.sum td{padding:4.5px 8px;border-right:1px solid #d5dfc2}
table.sum th:last-child,table.sum td:last-child{border-right:none}
table.sum tr:first-child th{border-top:none}
table.sum td.n{text-align:right;font-weight:700;font-size:14.5px}
table.sum td.d{text-align:right;font-weight:800;font-size:13px;white-space:nowrap}
table.sum tr:nth-child(even) td{background:#fcfef8}
table.sum tr.hi td{background:#eef7e2;font-size:15.5px}
table.sum tr.hi td.n{font-size:16.5px;color:#1d4a12}
.d-good{color:#128a3d}.d-bad{color:#c22e1f}.d-flat{color:#66756b;font-weight:600}
td.d.d-good{background:#e6f7ec!important}td.d.d-bad{background:#fde9e6!important}
table.dept{width:100%;border-collapse:collapse;font-size:15px;font-variant-numeric:tabular-nums;table-layout:fixed;border:1.5px solid #b7c9a0}
table.dept th{background:#2c5a1e;color:#fff;font-size:10px;letter-spacing:.05em;text-transform:uppercase;padding:6px 6px;text-align:center;line-height:1.25}
table.dept th.l{text-align:left}
table.dept td{padding:4px 6px;border-right:1px solid #c3cfb0;text-align:center;vertical-align:middle}
table.dept th,table.dept td{border-bottom:none}
table.dept th:last-child,table.dept td:last-child{border-right:none}
table.dept td.lft{text-align:left}
table.dept tr:nth-child(even) td{background:#fbfdf7}
table.dept .otd{font-weight:900;font-size:15px}
.c-big{font-weight:800;font-size:17px}
.c-sub{font-weight:700;font-size:12px;white-space:nowrap}
.cell-good{background:#e0f4e6!important;color:#127a37}
.cell-bad{background:#fbd9d4!important;color:#a92a1c}
.cell-warn{background:#fdf3c8!important;color:#8a5a00}
.cell-crit{background:#e8a79e!important;color:#7c1300;font-weight:900}
.cell-ok{background:#dcf2e1!important;color:#0e6a2c;font-weight:800}
tr.tot td{background:#d9ecb9!important;font-weight:900;border-top:2.5px solid #2c5a1e;font-size:14px}
.kpi-pair{display:inline-flex;align-items:center;gap:4px}
.kb{display:inline-flex;min-width:22px;height:21px;padding:0 5px;border-radius:5px;background:#e3ead9;color:#3c4b32;font-weight:800;font-size:12px;align-items:center;justify-content:center}
.kb.cur{background:#2c5a1e;color:#fff}
.kb-arrow{color:#66756b;font-weight:800}
.pill2{display:inline-block;padding:2px 9px;border-radius:20px;font-size:10px;font-weight:800;letter-spacing:.05em;text-transform:uppercase}
.p-ok{background:#d5f0dd;color:#0e6a2c}.p-warn{background:#fdf0c2;color:#8a5a00}.p-crit{background:#f6c6bd;color:#a91f0c}
tr.st-crit td:first-child{box-shadow:inset 5px 0 0 #b91c1c}
tr.st-warn td:first-child{box-shadow:inset 5px 0 0 #d97706}
tr.st-ok td:first-child{box-shadow:inset 5px 0 0 #16a34a}
.slide-foot{flex:0 0 auto;display:flex;align-items:center;justify-content:space-between;gap:12px;background:#1d3a12;color:#d9ecc3;padding:7px 18px;font-size:12px}
.chips{display:flex;gap:8px;flex-wrap:nowrap}
.schip{display:inline-flex;align-items:center;gap:6px;background:#284a1d;border:1px solid #41602f;border-radius:8px;padding:3px 10px;font-size:11.5px;font-weight:700;color:#eaf6da;white-space:nowrap}
.schip b{color:#ffd76e}
.schip.ok{color:#a8e6b0}.schip.bad{color:#ffc4b8}
.foot-meta{font-size:9.5px;color:#8fb478;white-space:nowrap}
@media print{body.theme-d{background:#fff;overflow:visible}.slide{box-shadow:none}}
@media (prefers-reduced-motion: reduce){*{transition:none!important}}
'''

def _delta_cell(delta, higher_better=False, fmt='int', suffix=''):
    """Возвращает HTML Δ-ячейки с классом цвета и знаком."""
    if delta is None:
        return '<span class="d-flat">—</span>'
    cls = sign_cls(delta, higher_better)
    cls = {'good': 'd-good', 'bad': 'd-bad', 'flat': 'd-flat'}[cls]
    if fmt == 'int':
        txt = fmt_delta(delta, '', 0)
    elif fmt == 'pp':
        txt = fmt_pp(delta).replace(' п.п.', '')
    elif fmt == 'pp2':
        txt = fmt_pp(delta, 2).replace(' п.п.', '')
    else:
        txt = str(delta)
    return f'<span class="{cls}">{txt}{suffix}</span>'


THEME_D_RANKS = r'''
.rank{display:block;font-size:9px;font-weight:800;letter-spacing:.04em;margin-top:1px}
.rank-top{color:#0e6a2c}.rank-bot{color:#c22e1f}.rank-mid{color:#5d6b55}.rank-na{color:#c3ccba}
table.dept{font-size:12.5px}
table.dept th{font-size:8.5px;padding:5px 4px}
table.dept td{padding:3px 4px}
.pct-cell{font-weight:800;font-size:14px;white-space:nowrap}
.h3-ranks{color:#3a5a28;font-weight:800}
'''

def sum_table_html(cur, prev, dl, cur_lab, prev_lab):
    def row(name, p, c, d_html, hi=False, tone=None):
        cls = ' class="hi"' if hi else ''
        td_cls = f'n {tone}' if tone else 'n'
        return f'<tr{cls}><td>{name}</td><td class="n">{p}</td><td class="{td_cls}">{c}</td><td class="d {d_html[1]}">{d_html[0]}</td></tr>'
    rows = [
        row('Артикулов в запасе', fmt_int(prev['zapas']), fmt_int(cur['zapas']), (fmt_delta(dl['zapas']), 'd-flat')),
        row('· должны иметь адрес', fmt_int(prev['dolzhny']), fmt_int(cur['dolzhny']), (fmt_delta(dl['dolzhny']), 'd-flat')),
        row('К-адрес, шт', fmt_int(prev['kaddr']), fmt_int(cur['kaddr']), (fmt_delta(dl['kaddr']), 'd-flat')),
        row('Имеют К-адрес, %', fmt_pct(prev['imeut']), fmt_pct(cur['imeut']), (fmt_pp(dl['imeut']).replace(' п.п.', ''), 'd-bad' if dl['imeut'] < -1e-9 else 'd-good' if dl['imeut'] > 1e-9 else 'd-flat'), hi=True),
        row('Без К-адресов', fmt_int(prev['bez_ad']), fmt_int(cur['bez_ad']), (fmt_delta(dl['bez_ad']), 'd-bad' if dl['bez_ad'] > 0 else 'd-good'), hi=True),
        row('· из них Z-адрес', fmt_int(prev['zaddr']), fmt_int(cur['zaddr']), (fmt_delta(dl['zaddr']), 'd-flat')),
        row('Недост. вместимость', fmt_int(prev['nedost']), fmt_int(cur['nedost']), (fmt_delta(dl['nedost']), 'd-good' if dl['nedost'] < 0 else ('d-bad' if dl['nedost'] > 0 else 'd-flat'))),
        row('Аномалии Z', fmt_int(prev['anom']), fmt_int(cur['anom']), (fmt_delta(dl['anom']), 'd-good' if dl['anom'] < 0 else ('d-bad' if dl['anom'] > 0 else 'd-flat'))),
        row('Неучтённый товар, шт', fmt_int(prev['neuc']), fmt_int(cur['neuc']), (fmt_delta(dl['neuc']), 'd-bad' if dl['neuc'] > 0 else 'd-good'), hi=True),
        row('Доля неучт. товаров', fmt_pct(prev['neuc_share']), fmt_pct(cur['neuc_share']), (fmt_pp(dl['neuc_share']).replace(' п.п.', ''), 'd-bad' if dl['neuc_share'] > 0 else 'd-good')),
        row('KPI всего, баллов (из 75)', fmt_int(prev['kpi_sum']), fmt_int(cur['kpi_sum']), (fmt_delta(dl['kpi_sum']), 'd-good' if dl['kpi_sum'] > 0 else 'd-flat'), hi=True),
        row('KPI средний (из 5)', f"{prev['kpi_avg']:.2f}".replace('.', ','), f"{cur['kpi_avg']:.2f}".replace('.', ','), (('+' if dl['kpi_avg'] >= 0 else '−') + f"{abs(dl['kpi_avg']):.2f}".replace('.', ','), 'd-good' if dl['kpi_avg'] > 0 else 'd-flat'), tone=cls_kpi(cur['kpi_avg'])),
    ]
    return f'''<table class="sum">
<thead><tr><th>Показатель (ИТОГО)</th><th>{prev_lab[:5]}</th><th>{cur_lab[:5]}</th><th>Δ</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table>'''

def dept_table_html(dr, cur, prev, dl, cur_lab, prev_lab, ranks=None, limits=None):
    R = ranks or {}
    def rk(dept, metric):
        info = R.get(dept, {}).get(metric)
        return rank_badge(info) if info is not None else '<span class="rank rank-na">н/д</span>'
    body = []
    for r in dr:
        da, dneuc, dbez = r['d_anom'], r['d_neuc'], r['d_bez_ad']
        kpi_p, kpi_c = r['kpi_prev'], r['kpi']
        otdel = r['отдел']
        kpi_html = f'<span class="kpi-pair"><span class="kb">{kpi_p:.0f}</span><span class="kb-arrow">→</span><span class="kb cur">{kpi_c:.0f}</span></span>' if kpi_p is not None and kpi_c is not None else '—'
        pill_cls = {'ok': 'p-ok', 'warn': 'p-warn', 'crit': 'p-crit'}[r['status']]
        pill_txt = {'ok': 'норма', 'warn': 'вним.', 'crit': 'крит.'}[r['status']]
        lim = lm_limit(limits, otdel)
        body.append(f'''<tr class="st-{r['status']}">
<td class="lft otd">{otdel}</td>
<td class="{cls_bez_ad(r['bez_ad'])}"><b>{fmt_int(r['bez_ad'])}</b>&nbsp;<span class="c-sub {'d-bad' if dbez > 0 else 'd-good' if dbez < 0 else 'd-flat'}">({fmt_delta(dbez)})</span>{rk(otdel, 'bez_ad')}</td>
<td class="{cls_anom(r['anom'])}"><b>{fmt_int(r['anom'])}</b>&nbsp;<span class="c-sub {'d-bad' if da > 0 else 'd-good' if da < 0 else 'd-flat'}">({fmt_delta(da)})</span>{rk(otdel, 'anom')}</td>
<td class="{cls_neuc(r['neuc'], lim)}" title="лимит НТ (ЛМ): {fmt_int(round(lim)) if lim else '—'} шт"><b>{fmt_int(r['neuc'])}</b>&nbsp;<span class="c-sub {'d-bad' if dneuc > 0 else 'd-good' if dneuc < 0 else 'd-flat'}">({fmt_delta(dneuc)})</span>{rk(otdel, 'neuc')}</td>
<td class="{cls_kpi(kpi_c)}">{kpi_html}{rk(otdel, 'kpi')}</td>
<td><span class="pill2 {pill_cls}">{pill_txt}</span></td>
</tr>''')
    tot = f'''<tr class="tot">
<td class="lft">ИТОГО</td>
<td>{fmt_int(cur['bez_ad'])} <span class="c-sub d-bad">({fmt_delta(dl['bez_ad'])})</span></td>
<td>{fmt_int(cur['anom'])} <span class="c-sub d-good">({fmt_delta(dl['anom'])})</span></td>
<td>{fmt_int(cur['neuc'])} <span class="c-sub d-bad">({fmt_delta(dl['neuc'])})</span></td>
<td class="c-sub">{prev['kpi_sum']:.0f} → {cur['kpi_sum']:.0f}</td>
<td></td>
</tr>'''
    return f'''<table class="dept">
<thead><tr>
<th class="l">Отд</th><th>Без К-адресов (Δ)</th><th>Аномалии Z (Δ)</th><th>Неучт. товар, шт (Δ)</th><th>KPI {prev_lab[:5]}→{cur_lab[:5]}</th><th>Статус</th>
</tr></thead>
<tbody>{''.join(body)}</tbody><tfoot>{tot}</tfoot></table>'''

def render_d(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits,
             ranks=None, n_stores=1, filter_line=None):
    rank_note = ('ранги: место/всего магазинов (1 — лучший, пусто = 0) · топ-10% зелёным, худшие 10% красным'
                 if n_stores and n_stores > 1 else
                 'в файле только магазин 075 — ранги по стране н/д')
    foot_extra = (' · ' + filter_line[:90]) if filter_line else ''
    crit = next((i for i in ins if i[0] == 'crit'), None)
    dep14 = next((r for r in dr if r['отдел'] == 14), None)
    ch = []
    ch.append(f'<span class="schip bad">▲ без К-адресов <b>{fmt_int(cur["bez_ad"])}</b> ({fmt_delta(dl["bez_ad"])})</span>')
    ch.append(f'<span class="schip bad">▲ неучтённый <b>{fmt_int(cur["neuc"])}</b> шт ({fmt_delta(dl["neuc"])}, +{(dl["neuc"]/prev["neuc"]*100):.1f}%)</span>'.replace('.', ','))
    ch.append(f'<span class="schip ok">▼ аномалии Z <b>{fmt_int(cur["anom"])}</b> ({fmt_delta(dl["anom"])})</span>')
    ch.append(f'<span class="schip">● отдел 14: К-адрес <b>{fmt_pct(dep14["imeut"], 1) if dep14 else "—"}</b> · крит.</span>')
    ch.append(f'<span class="schip">KPI <b>{cur["kpi_sum"]:.0f}/75</b> ({fmt_delta(dl["kpi_sum"])})</span>')
    body = f'''<div class="fit"><div class="slide" id="slide">
  <header class="slide-head">
    <div class="l">
      <div class="badge">075</div>
      <div><div class="shop">Владивосток · Адресное хранение (АХ)</div>
      <div class="region">Регион 8 · отделы 1–15 · магазин 075</div></div>
    </div>
    <div class="r"><div class="today">{cur_lab}<span>данные на сегодня · Δ к {prev_lab}</span></div></div>
  </header>
  <main class="slide-body">
    <section class="panel-x"><h3>Сводка по магазину <span class="h3-note">ИТОГО 15 отделов · {prev_lab[:5]} → {cur_lab[:5]}</span></h3>
      <div style="padding:8px 10px 10px;overflow:auto">{sum_table_html(cur, prev, dl, cur_lab, prev_lab)}</div>
    </section>
    <section class="panel-x"><h3>По отделам <span class="h3-note">Δ {prev_lab[:5]}→{cur_lab[:5]} · <span class="h3-ranks">{rank_note}</span></span></h3>
      <div style="padding:6px 8px 8px;overflow:auto">{dept_table_html(dr, cur, prev, dl, cur_lab, prev_lab, ranks, limits)}</div>
      <div style="flex:0 0 auto;border-top:1px solid #e3e9d8;background:#fbfdf7;padding:4px 10px;font-size:9.5px;line-height:1.5;color:#4a6134"><b>Цвета:</b> Без К-адресов — <span style="color:#127a37;font-weight:800">зелёный &lt; 20</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 20–30</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; 30</span> &nbsp;|&nbsp; Аномалии Z — <span style="color:#127a37;font-weight:800">зелёный 0</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 1–5</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; 5</span> &nbsp;|&nbsp; Неучт. товар — <span style="color:#127a37;font-weight:800">зелёный ≤ лимита ЛМ</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; лимита</span> (лимит в подсказке) &nbsp;|&nbsp; KPI — <span style="color:#127a37;font-weight:800">зелёный 5</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 3–4</span> · <span style="color:#a92a1c;font-weight:800">красный &lt; 3</span></div>
    </section>
  </main>
  <footer class="slide-foot">
    <div class="chips">{''.join(ch)}</div>
    <div class="foot-meta">{daily_name.split(',')[0]} · {gen_ts}{foot_extra} · 1/1</div>
  </footer>
</div></div>
<script>
(function(){{
  var slide=document.getElementById('slide');
  function fit(){{
    var s=Math.min(window.innerWidth/1600, window.innerHeight/900);
    slide.style.transform='scale('+s+')';
  }}
  window.addEventListener('resize', fit); fit();
}})();
</script>'''
    return html_page(f'АХ · Слайд {cur_lab}', THEME_D + THEME_D_RANKS, body)

# ============================================================
# Ранги по стране (магазин 075 среди всех магазинов из файла)
# ============================================================
import re as _re
from datetime import date as _date

RANK_METRICS = {
    # ключ: (функция направления, подпись)
    'bez_ad':     ('lower',  'Без К-адресов'),
    'anom':       ('lower',  'Аномалии Z'),
    'neuc':       ('lower',  'Неучт. товар, шт'),
    'kpi':        ('higher', 'KPI из 5'),
}

def shop_key(region, shop):
    digits = _re.sub(r'\D', '', str(shop))
    num = str(int(digits)) if digits else str(shop).strip()
    return f'{str(region).strip()}|{num}'

def parse_all_shops(path):
    """Прочитать выгрузку АХ ЦЕЛИКОМ: {shop_key: [ {отдел, imeut, ...}, ... ]}."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    hr = None
    filter_line = None
    for i, row in enumerate(ws.iter_rows(values_only=True, max_row=5), 1):
        for c in row:
            if c and 'Примененные фильтры' in str(c):
                filter_line = ' '.join(str(c).split())
        if row and any(_norm(c) == 'отдел' for c in row if c is not None):
            hr = i
            break
    if hr is None:
        return {}, None
    hdr = [c.value for c in ws[hr]]
    col_idx = {}
    for j, h in enumerate(hdr):
        n = _norm(h)
        if n:
            col_idx.setdefault(n, j)
    def cidx(names):
        for n in names:
            j = col_idx.get(_norm(n))
            if j is not None:
                return j
        return None
    idx = {k: cidx(v) for k, v in COLS.items()}
    idx['region'] = col_idx.get(_norm('Регион'))
    idx['shop'] = col_idx.get(_norm('Магазин'))
    shops = {}
    r = hr + 1
    while r <= ws.max_row:
        a = ws.cell(row=r, column=1).value
        if a is None or _norm(a) == '':
            break
        try:
            otdel = int(ws.cell(row=r, column=3).value)
        except Exception:
            break
        region = ws.cell(row=r, column=(idx['region'] + 1)).value if idx['region'] is not None else None
        shop = ws.cell(row=r, column=(idx['shop'] + 1)).value if idx['shop'] is not None else None
        key = shop_key(region, shop) if shop is not None else f'?|{otdel}'
        row = {}
        for k, j in idx.items():
            if k in ('region', 'shop'):
                continue
            row[k] = ws.cell(row=r, column=j + 1).value if j is not None else None
        row['отдел'] = otdel
        shops.setdefault(key, []).append(row)
        r += 1
    return shops, filter_line

def compute_ranks(shops, my_key):
    """Для каждого отдела и метрики: (ранг магазина my_key, n магазинов с данными)."""
    my_rows = {r['отдел']: r for r in shops.get(my_key, [])}
    departments = sorted({r['отдел'] for rows in shops.values() for r in rows})
    ranks = {}
    for dept in departments:
        vals = {}
        for key, rows in shops.items():
            row = next((r for r in rows if r['отдел'] == dept), None)
            if row is not None:
                vals[key] = row
        ranks[dept] = {}
        for metric in RANK_METRICS:
            direction = RANK_METRICS[metric][0]
            # В выгрузке АХ пусто = 0 (см. файл: настоящих нулей нет вообще).
            arr = [(k, (r.get(metric) or 0)) for k, r in vals.items()]
            n = len(arr)
            my = (my_rows.get(dept, {}).get(metric) or 0) if my_rows.get(dept) else 0
            if n < 2:
                ranks[dept][metric] = (None, n)
                continue
            if direction == 'higher':
                better = sum(1 for _, v in arr if v > my)
            else:
                better = sum(1 for _, v in arr if v < my)
            ranks[dept][metric] = (better + 1, n)
    return ranks

def rank_badge(rank_info):
    r, n = rank_info
    if r is None:
        return '<span class="rank rank-na">н/д</span>'
    top_cut = max(1, n // 10)
    bot_cut = n - max(1, (n - 1) // 10)
    if r <= top_cut:
        cls = 'rank rank-top'
    elif r >= bot_cut:
        cls = 'rank rank-bot'
    else:
        cls = 'rank rank-mid'
    return f'<span class="{cls}">{r}/{n}</span>'

def shop_digits(v):
    return _re.sub(r'\D', '', str(v)) if v is not None else ''


# ============================================================
# Вариант E (D2) · «Метрика | РАНГ» — у каждой метрики соседний столбец с местом в стране
# ============================================================

THEME_E = r'''
table.dept2{width:100%;border-collapse:collapse;font-size:12.5px;font-variant-numeric:tabular-nums;table-layout:fixed;border:1.5px solid #b7c9a0}
table.dept2 th{background:#2c5a1e;color:#fff;font-size:8.5px;letter-spacing:.04em;text-transform:uppercase;padding:5px 3px;text-align:center;line-height:1.2;border-right:1px solid rgba(255,255,255,.38)}
table.dept2 th.rk{background:#1e3d13;font-size:8px;color:#cde6b4}
table.dept2 th.l{text-align:left}
table.dept2 td{padding:3px 4px;text-align:center;vertical-align:middle;border-right:1px solid #c3cfb0}
table.dept2 th:last-child,table.dept2 td:last-child{border-right:none}
table.dept2 td.lft{text-align:left}
table.dept2 tr:nth-child(even) td{background:#fbfdf7}
table.dept2 .otd{font-weight:900;font-size:15px}
table.dept2 .rkcell{background:#f4f7ee!important;font-weight:800;font-size:11.5px;text-align:center;letter-spacing:.02em}
table.dept2 .rkcell.rk-top{background:#dcf2e1!important;color:#0e6a2c}
table.dept2 .rkcell.rk-bot{background:#fbd9d4!important;color:#a92a1c}
table.dept2 .rkcell.rk-mid{color:#5d6b55}
table.dept2 .rkcell.rk-na{color:#c3ccba;font-weight:700}
table.dept2 tr.tot td{background:#d9ecb9!important;font-weight:900;border-top:2.5px solid #2c5a1e;font-size:12px}
table.dept2 tr.tot td.rkcell{background:#cfe3a8!important;color:#3f4b28;font-weight:800}
table.dept2 .c-sub{font-size:10.5px}
'''

def dept_rank_table_html(dr, cur, prev, dl, cur_lab, prev_lab, ranks=None, limits=None):
    R = ranks or {}
    def rk(dept, metric):
        info = R.get(dept, {}).get(metric)
        if info is None:
            return '<td class="rkcell rk-na">н/д</td>'
        r, n = info
        if r is None:
            return '<td class="rkcell rk-na">н/д</td>'
        top_cut = max(1, n // 10)
        bot_cut = n - max(1, (n - 1) // 10)
        cls = 'rk-top' if r <= top_cut else ('rk-bot' if r >= bot_cut else 'rk-mid')
        return f'<td class="rkcell {cls}">{r}<span style="font-size:8.5px;opacity:.75">/{n}</span></td>'
    body = []
    for r in dr:
        da, dneuc, dbez = r['d_anom'], r['d_neuc'], r['d_bez_ad']
        kpi_p, kpi_c = r['kpi_prev'], r['kpi']
        otdel = r['отдел']
        lim = lm_limit(limits, otdel)
        lim_txt = fmt_int(round(lim)) if lim is not None else '—'
        neuc_title = f'Лимит НТ (ЛМ) отдела {otdel}: {lim_txt} шт — {"ВЫШЕ лимита" if (r["neuc"] or 0) > lim else "в пределах лимита"}' if lim is not None else ''
        kpi_html = f'<span class="kpi-pair"><span class="kb">{kpi_p:.0f}</span><span class="kb-arrow">→</span><span class="kb cur">{kpi_c:.0f}</span></span>' if kpi_p is not None and kpi_c is not None else '—'
        pill_cls = {'ok': 'p-ok', 'warn': 'p-warn', 'crit': 'p-crit'}[r['status']]
        pill_txt = {'ok': 'норма', 'warn': 'вним.', 'crit': 'крит.'}[r['status']]
        body.append(f'''<tr class="st-{r['status']}">
<td class="lft otd">{otdel}</td>
<td class="{cls_bez_ad(r['bez_ad'])}" title="Без К-адресов: &lt; 20 зелёный · 20–30 жёлтый · &gt; 30 красный"><b>{fmt_int(r['bez_ad'])}</b>&nbsp;<span class="c-sub {'d-bad' if dbez > 0 else 'd-good' if dbez < 0 else 'd-flat'}">({fmt_delta(dbez)})</span></td>
{rk(otdel, 'bez_ad')}
<td class="{cls_anom(r['anom'])}" title="Аномалии Z: 0 зелёный · 1–5 жёлтый · &gt; 5 красный"><b>{fmt_int(r['anom'])}</b>&nbsp;<span class="c-sub {'d-bad' if da > 0 else 'd-good' if da < 0 else 'd-flat'}">({fmt_delta(da)})</span></td>
{rk(otdel, 'anom')}
<td class="{cls_neuc(r['neuc'], lim)}" title="{neuc_title}"><b>{fmt_int(r['neuc'])}</b>&nbsp;<span class="c-sub {'d-bad' if dneuc > 0 else 'd-good' if dneuc < 0 else 'd-flat'}">({fmt_delta(dneuc)})</span></td>
{rk(otdel, 'neuc')}
<td class="{cls_kpi(kpi_c)}" title="KPI: 5 зелёный · 3–4 жёлтый · &lt; 3 красный">{kpi_html}</td>
{rk(otdel, 'kpi')}
<td><span class="pill2 {pill_cls}">{pill_txt}</span></td>
</tr>''')
    tot = f'''<tr class="tot">
<td class="lft">ИТОГО</td>
<td>{fmt_int(cur['bez_ad'])} <span class="c-sub d-bad">({fmt_delta(dl['bez_ad'])})</span></td><td class="rkcell">—</td>
<td>{fmt_int(cur['anom'])} <span class="c-sub d-good">({fmt_delta(dl['anom'])})</span></td><td class="rkcell">—</td>
<td>{fmt_int(cur['neuc'])} <span class="c-sub d-bad">({fmt_delta(dl['neuc'])})</span></td><td class="rkcell">—</td>
<td class="c-sub">{prev['kpi_sum']:.0f} → {cur['kpi_sum']:.0f}</td><td class="rkcell">—</td>
<td></td>
</tr>'''
    colgroup = ('<colgroup>' + ''.join(f'<col style="width:{w}">' for w in
                ['4%', '14.5%', '7%', '12.5%', '7%', '17%', '7%', '19%', '7%', '5%'])
                + '</colgroup>')
    return f'''<table class="dept2">{colgroup}
<thead><tr>
<th class="l">Отд</th><th>Без К-адресов (Δ)</th><th class="rk">РАНГ</th><th>Аномалии Z (Δ)</th><th class="rk">РАНГ</th><th>Неучт. товар, шт (Δ)</th><th class="rk">РАНГ</th><th>KPI {prev_lab[:5]}→{cur_lab[:5]}</th><th class="rk">РАНГ</th><th>Статус</th>
</tr></thead>
<tbody>{''.join(body)}</tbody><tfoot>{tot}</tfoot></table>'''

def render_e(cur, prev, dl, dr, ins, cur_lab, prev_lab, daily_name, gen_ts, limits,
             ranks=None, n_stores=1, filter_line=None):
    rank_note = (f'РАНГ — место 075 в стране по отделу и метрике (1 = лучший, пусто = 0) · всего магазинов: {n_stores}'
                 if n_stores and n_stores > 1 else
                 'в файле только магазин 075 — РАНГ н/д')
    foot_extra = (' · ' + filter_line[:90]) if filter_line else ''
    dep14 = next((r for r in dr if r['отдел'] == 14), None)
    ch = []
    ch.append(f'<span class="schip bad">▲ без К-адресов <b>{fmt_int(cur["bez_ad"])}</b> ({fmt_delta(dl["bez_ad"])})</span>')
    ch.append(f'<span class="schip bad">▲ неучтённый <b>{fmt_int(cur["neuc"])}</b> шт ({fmt_delta(dl["neuc"])}, +{(dl["neuc"]/prev["neuc"]*100):.1f}%)</span>'.replace('.', ','))
    ch.append(f'<span class="schip ok">▼ аномалии Z <b>{fmt_int(cur["anom"])}</b> ({fmt_delta(dl["anom"])})</span>')
    ch.append(f'<span class="schip">● отдел 14: К-адрес <b>{fmt_pct(dep14["imeut"], 1) if dep14 else "—"}</b> · крит.</span>')
    ch.append(f'<span class="schip">KPI <b>{cur["kpi_sum"]:.0f}/75</b> ({fmt_delta(dl["kpi_sum"])})</span>')
    body = f'''<div class="fit"><div class="slide" id="slide">
  <header class="slide-head">
    <div class="l">
      <div class="badge">075</div>
      <div><div class="shop">Владивосток · Адресное хранение (АХ)</div>
      <div class="region">Регион 8 · отделы 1–15 · магазин 075</div></div>
    </div>
    <div class="r"><div class="today">{cur_lab}<span>данные на сегодня · Δ к {prev_lab}</span></div></div>
  </header>
  <main class="slide-body" style="grid-template-columns:400px 1fr">
    <section class="panel-x"><h3>Сводка по магазину <span class="h3-note">ИТОГО 15 отделов · {prev_lab[:5]} → {cur_lab[:5]}</span></h3>
      <div style="padding:8px 10px 10px;overflow:auto">{sum_table_html(cur, prev, dl, cur_lab, prev_lab)}</div>
    </section>
    <section class="panel-x"><h3>По отделам <span class="h3-note"><span class="h3-ranks">{rank_note}</span></span></h3>
      <div style="padding:6px 6px 8px;overflow:auto">{dept_rank_table_html(dr, cur, prev, dl, cur_lab, prev_lab, ranks, limits)}</div>
      <div style="flex:0 0 auto;border-top:1px solid #e3e9d8;background:#fbfdf7;padding:4px 10px;font-size:9.5px;line-height:1.5;color:#4a6134"><b>Цвета:</b> Без К-адресов — <span style="color:#127a37;font-weight:800">зелёный &lt; 20</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 20–30</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; 30</span> &nbsp;|&nbsp; Аномалии Z — <span style="color:#127a37;font-weight:800">зелёный 0</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 1–5</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; 5</span> &nbsp;|&nbsp; Неучт. товар — <span style="color:#127a37;font-weight:800">зелёный ≤ лимита ЛМ</span> · <span style="color:#a92a1c;font-weight:800">красный &gt; лимита</span> (лимит в подсказке) &nbsp;|&nbsp; KPI — <span style="color:#127a37;font-weight:800">зелёный 5</span> · <span style="color:#8a5a00;font-weight:800">жёлтый 3–4</span> · <span style="color:#a92a1c;font-weight:800">красный &lt; 3</span></div>
    </section>
  </main>
  <footer class="slide-foot">
    <div class="chips">{''.join(ch)}</div>
    <div class="foot-meta">{daily_name} · Δ к {prev_lab} · сформировано {gen_ts}{foot_extra}</div>
  </footer>
</div></div>
<script>
(function(){{
  var slide=document.getElementById('slide');
  function fit(){{
    var s=Math.min(window.innerWidth/1600, window.innerHeight/900);
    slide.style.transform='scale('+s+')';
  }}
  window.addEventListener('resize', fit); fit();
}})();
</script>'''
    return html_page(f'АХ · Слайд 2 · РАНГ {cur_lab}', THEME_D + THEME_D_RANKS + THEME_E, body)

if __name__ == '__main__':
    main()
