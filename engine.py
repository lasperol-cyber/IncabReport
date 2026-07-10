# -*- coding: utf-8 -*-
"""Инкаб · Студия отчётов — вычислительное ядро (pandas).
Совместимо с pandas 2.x и 3.x. Без GUI-зависимостей — тестируется автономно."""
import os
import re
import glob
import uuid
import datetime as dt

import numpy as np
import pandas as pd

# ── Метки агрегатов (совместимы с шаблонами веб-версии) ──────────────────
AGG_LABEL = {'count': 'Количество', 'sum': 'Сумма', 'avg': 'Среднее',
             'min': 'Минимум', 'max': 'Максимум', 'distinct': 'Уникальных'}

def agg_label(a):
    return f"{AGG_LABEL[a['fn']]}: {a['col']}"

_DATE_RX = re.compile(r'^(\d{1,2})[./](\d{1,2})[./](\d{2,4})(?:\s+(\d{1,2}):(\d{2}))?$')
_ISO_RX = re.compile(r'^(\d{4})-(\d{2})-(\d{2})')
_NUM_CLEAN_RX = re.compile(r'[\s\u00A0\u202F]')
_THOUS_RX = re.compile(r'^-?\d{1,3}(\.\d{3})+(,\d+)?$')
_NUM_RX = re.compile(r'^[-+]?\d*\.?\d+([eE][-+]?\d+)?$')


# ── Разбор одиночных значений ─────────────────────────────────────────────
def parse_number(v):
    """'1 200,5' -> 1200.5; '1.234.567,8' -> 1234567.8; '12.05.2026' -> NaN."""
    if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
        return float(v) if np.isfinite(v) else np.nan
    if not isinstance(v, str):
        return np.nan
    s = _NUM_CLEAN_RX.sub('', v.strip())
    if not s:
        return np.nan
    pct = s.endswith('%')
    if pct:
        s = s[:-1]
    if _THOUS_RX.match(s):
        s = s.replace('.', '').replace(',', '.')
    else:
        s = s.replace(',', '.')
    if not _NUM_RX.match(s):
        return np.nan
    n = float(s)
    return n / 100 if pct else n


def parse_date(v):
    """Date/datetime/Timestamp, 'дд.мм.гггг[ чч:мм]', 'гггг-мм-дд' -> Timestamp | NaT."""
    if isinstance(v, pd.Timestamp):
        return v
    if isinstance(v, dt.datetime):
        return pd.Timestamp(v)
    if isinstance(v, dt.date):
        return pd.Timestamp(v)
    if isinstance(v, str):
        s = v.strip()
        m = _DATE_RX.match(s)
        if m:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if y < 100:
                y += 2000
            try:
                return pd.Timestamp(y, mo, d, int(m.group(4) or 0), int(m.group(5) or 0))
            except ValueError:
                return pd.NaT
        m = _ISO_RX.match(s)
        if m:
            try:
                return pd.Timestamp(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return pd.NaT
    return pd.NaT


# ── Типизация колонок ─────────────────────────────────────────────────────
def type_series(s):
    """Возвращает (typed_series, 'number'|'date'|'text'). Порог уверенности 85%."""
    nn = s.dropna()
    if not len(nn):
        return s, 'text'
    sample = nn.iloc[:500]
    dts = sample.map(parse_date)
    if dts.notna().sum() / len(sample) >= 0.85:
        return pd.to_datetime(s.map(parse_date), errors='coerce'), 'date'
    nums = sample.map(parse_number)
    if nums.notna().sum() / len(sample) >= 0.85:
        return pd.to_numeric(s.map(parse_number), errors='coerce'), 'number'
    return s.map(lambda v: v if v is None or (isinstance(v, float) and np.isnan(v)) else str(v)), 'text'


def type_frame(df):
    """Типизирует все колонки. Возвращает (typed_df, {col: type})."""
    out, types = {}, {}
    for c in df.columns:
        out[c], types[c] = type_series(df[c])
    return pd.DataFrame(out, index=df.index)[list(df.columns)], types


# ── Хранилище загруженных файлов ──────────────────────────────────────────
class DataStore:
    def __init__(self):
        self.files = {}   # id -> {name, path, raw:{sheet:DataFrame(raw)}, order, active_sheet, header_row, cache}

    # -- загрузка --------------------------------------------------------
    def load_path(self, path):
        name = os.path.basename(path)
        ext = os.path.splitext(name)[1].lower()
        if ext == '.csv':
            raw = {'CSV': self._read_csv(path)}
        elif ext in ('.xlsx', '.xls', '.xlsm'):
            sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
            raw = {k: v for k, v in sheets.items()}
        else:
            raise ValueError(f'Формат {ext} не поддерживается (нужны .xlsx, .xls, .csv)')
        fid = 'f' + uuid.uuid4().hex[:8]
        self.files[fid] = {'id': fid, 'name': name, 'path': path, 'raw': raw,
                           'order': list(raw.keys()), 'active_sheet': list(raw.keys())[0],
                           'header_row': 1, 'cache': {}}
        return fid

    @staticmethod
    def _read_csv(path):
        for enc in ('utf-8-sig', 'cp1251'):
            try:
                return pd.read_csv(path, header=None, dtype=object, sep=None,
                                   engine='python', encoding=enc)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(path, header=None, dtype=object, sep=None,
                           engine='python', encoding='cp1251', encoding_errors='replace')

    def remove(self, fid):
        self.files.pop(fid, None)

    def set_sheet(self, fid, sheet):
        f = self.files[fid]
        if sheet in f['raw']:
            f['active_sheet'] = sheet
            f['cache'].clear()

    def set_header_row(self, fid, n):
        f = self.files[fid]
        f['header_row'] = max(1, min(int(n), 30))
        f['cache'].clear()

    # -- типизированная таблица листа -------------------------------------
    def table(self, fid):
        """-> (typed_df, cols, types) для активного листа файла."""
        f = self.files[fid]
        key = (f['active_sheet'], f['header_row'])
        if key in f['cache']:
            return f['cache'][key]
        raw = f['raw'][f['active_sheet']]
        hi = min(f['header_row'], max(len(raw), 1)) - 1
        head = raw.iloc[hi] if len(raw) else pd.Series(dtype=object)
        cols, seen = [], {}
        for i, h in enumerate(head):
            nm = str(h).strip() if h is not None and str(h).strip() != '' and not (isinstance(h, float) and np.isnan(h)) else f'Колонка {i + 1}'
            if nm in seen:
                seen[nm] += 1
                nm = f'{nm} ({seen[nm]})'
            else:
                seen[nm] = 1
            cols.append(nm)
        body = raw.iloc[hi + 1:].copy()
        body.columns = cols
        body = body.replace('', np.nan)
        body = body.dropna(how='all').reset_index(drop=True)
        typed, types = type_frame(body)
        res = (typed, cols, types)
        f['cache'][key] = res
        return res

    def find_by_name(self, name):
        for fid, f in self.files.items():
            if f['name'] == name:
                return fid
        return None

    def meta(self):
        out = []
        for fid, f in self.files.items():
            df, cols, _ = self.table(fid)
            out.append({'id': fid, 'name': f['name'], 'sheets': f['order'],
                        'active_sheet': f['active_sheet'], 'header_row': f['header_row'],
                        'rows': int(len(df)), 'cols': len(cols)})
        return out


# ── Сборка источника: файл / объединение / связка + вычисляемые колонки ──
def _norm_key(s):
    def one(v):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return None
        if isinstance(v, (int, np.integer)):
            return str(int(v))
        if isinstance(v, (float, np.floating)):
            return str(int(v)) if float(v).is_integer() else str(v)
        return str(v).strip()
    return s.map(one)


_CC_TOKEN_RX = re.compile(r'\[([^\[\]]+)\]')
_CC_SAFE_RX = re.compile(r'^[\s0-9+\-*/().,<>=!&|c_]*$')


def apply_computed(df, types, computed, warnings):
    """Вычисляемые колонки. Синтаксис: [Имя колонки] * 2, ([Дата 1] - [Дата 2]) -> дни."""
    for cc in computed or []:
        name = (cc.get('name') or '').strip()
        expr = (cc.get('expr') or '').strip()
        if not name or not expr:
            continue
        names = _CC_TOKEN_RX.findall(expr)
        missing = [n for n in names if n not in df.columns]
        if missing:
            warnings.append(f'«{name}»: нет колонок {", ".join(missing)}')
            continue
        local, work = {}, expr
        for i, n in enumerate(dict.fromkeys(names)):
            alias = f'c{i}'
            local[alias] = df[n]
            work = work.replace(f'[{n}]', alias)
        if not _CC_SAFE_RX.match(work):
            warnings.append(f'«{name}»: в выражении допустимы только [колонки], числа и + - * / ( ) сравнения')
            continue
        try:
            res = pd.eval(work.replace(',', '.'), local_dict=local, engine='python')
        except Exception as e:
            warnings.append(f'«{name}»: ошибка выражения — {e}')
            continue
        if not isinstance(res, pd.Series):
            res = pd.Series([res] * len(df), index=df.index)
        if pd.api.types.is_timedelta64_dtype(res):
            res = res.dt.days.astype('float')  # разность дат -> дни
        df[name] = res
        if pd.api.types.is_datetime64_any_dtype(res):
            types[name] = 'date'
        elif pd.api.types.is_numeric_dtype(res):
            types[name] = 'number'
        else:
            types[name] = 'text'
    return df, types


def assemble(store, source, computed=None):
    """-> (df, types, label, warnings). source:
       {'mode':'single','file_id'| 'fileName'}
       {'mode':'union'}
       {'mode':'join','left':fid,'right':fid,'left_on':..,'right_on':..,'how':'left'|'inner'}"""
    warnings = []
    mode = (source or {}).get('mode', 'single')
    if mode == 'union':
        fids = list(store.files.keys())
        if not fids:
            raise ValueError('Файлы не загружены')
        base_df, base_cols, base_types = store.table(fids[0])
        sig = tuple(sorted(base_cols))
        parts, used = [], []
        for fid in fids:
            df, cols, _ = store.table(fid)
            if tuple(sorted(cols)) == sig:
                p = df.copy()
                p.insert(0, 'Файл', store.files[fid]['name'])
                parts.append(p[['Файл'] + base_cols])
                used.append(store.files[fid]['name'])
        df = pd.concat(parts, ignore_index=True)
        types = dict(base_types)
        types['Файл'] = 'text'
        label = f'Объединение {len(used)} файлов'
    elif mode == 'join':
        lf, rf = source.get('left'), source.get('right')
        if lf not in store.files or rf not in store.files:
            raise ValueError('Для связки выберите оба файла')
        ldf, lcols, ltypes = store.table(lf)
        rdf, rcols, rtypes = store.table(rf)
        lk, rk = source.get('left_on'), source.get('right_on')
        if lk not in lcols or rk not in rcols:
            raise ValueError('Ключи связки не найдены в колонках')
        L = ldf.copy()
        R = rdf.copy()
        L['__k'] = _norm_key(L[lk])
        R['__k'] = _norm_key(R[rk])
        ren = {}
        for c in rcols:
            if c == rk:
                continue
            ren[c] = f'{c} (спр.)' if c in lcols else c
        R = R.drop(columns=[rk]).rename(columns=ren)
        R = R.drop_duplicates(subset='__k', keep='first')  # справочник: одна строка на ключ
        how = 'inner' if source.get('how') == 'inner' else 'left'
        df = L.merge(R, on='__k', how=how).drop(columns='__k')
        types = dict(ltypes)
        for c in rcols:
            if c != rk:
                types[ren[c]] = rtypes[c]
        matched = int(df[list(ren.values())[0]].notna().sum()) if ren else len(df)
        label = (f'Связка: {store.files[lf]["name"]} ← {store.files[rf]["name"]} '
                 f'по «{lk}»')
        if how == 'left' and ren:
            warnings.append(f'Связка: найдено соответствие для {matched} из {len(df)} строк')
    else:
        fid = source.get('file_id')
        if not fid and source.get('fileName'):
            fid = store.find_by_name(source['fileName'])
        if not fid or fid not in store.files:
            raise ValueError('Источник не найден — загрузите файл')
        df, cols, types = store.table(fid)
        df = df.copy()
        f = store.files[fid]
        label = f['name'] + (f' · {f["active_sheet"]}' if len(f['order']) > 1 else '')
    df, types = apply_computed(df, dict(types), computed, warnings)
    return df, types, label, warnings


# ── Фильтры ───────────────────────────────────────────────────────────────
def apply_filters(df, types, filters):
    mask = pd.Series(True, index=df.index)
    for f in filters or []:
        col, op, val = f.get('col'), f.get('op'), f.get('val', '')
        if not col or col not in df.columns or not op:
            continue
        s = df[col]
        if types.get(col) == 'text':
            empty = s.isna() | (s.fillna('').astype(str).str.strip() == '')
        else:
            empty = s.isna()
        if op == 'empty':
            mask &= empty
            continue
        if op == 'nempty':
            mask &= ~empty
            continue
        t = types.get(col, 'text')
        if t == 'number':
            b = parse_number(val)
            if np.isnan(b):
                mask &= False
                continue
            cmp = {'eq': s == b, 'neq': s != b, 'gt': s > b, 'gte': s >= b,
                   'lt': s < b, 'lte': s <= b}.get(op)
        elif t == 'date':
            b = parse_date(val)
            if pd.isna(b):
                mask &= False
                continue
            d = s.dt.normalize()
            b = b.normalize()
            cmp = {'on': d == b, 'after': d >= b, 'before': d <= b}.get(op)
        else:
            sv = s.fillna('').astype(str).str.lower()
            q = str(val or '').lower()
            cmp = {'contains': sv.str.contains(re.escape(q), na=False),
                   'ncontains': ~sv.str.contains(re.escape(q), na=False),
                   'eq': sv == q, 'neq': sv != q}.get(op)
        if cmp is None:
            continue
        mask &= cmp.fillna(False) & ~empty
    return df[mask]


# ── Отчёт ─────────────────────────────────────────────────────────────────
def _agg_fn(fn):
    return {'count': 'count', 'distinct': pd.Series.nunique,
            'sum': lambda s: s.sum(min_count=1), 'avg': 'mean',
            'min': 'min', 'max': 'max'}[fn]


def _pivot_report(df, fdf, types, cfg, groups, aggs, pcol):
    """Свод «строки × колонки»: строки — группировка, столбцы — значения pcol,
    ячейки — первый показатель. Колонка и строка «Итого» считаются тем же агрегатом."""
    a = aggs[0]
    uniq = fdf[pcol].dropna().unique()
    if len(uniq) > 60:
        raise ValueError(f'В колонке «{pcol}» {len(uniq)} разных значений — '
                         f'для свода нужно не более 60, сузьте фильтром')
    w = fdf.copy()
    for c in set(groups + [pcol]):  # пустые ключи не теряем
        w[c] = w[c].astype(object).where(w[c].notna(), '(пусто)')
    pv = pd.pivot_table(w, index=groups, columns=pcol, values=a['col'],
                        aggfunc=_agg_fn(a['fn']), margins=True,
                        margins_name='Итого', observed=True)
    pv.columns = [c.strftime('%d.%m.%Y') if isinstance(c, pd.Timestamp) else str(c)
                  for c in pv.columns]
    out = pv.reset_index()
    tot = out[out[groups[0]] == 'Итого']
    out = out[out[groups[0]] != 'Итого'].reset_index(drop=True)
    totals = ({c: tot.iloc[0][c] for c in out.columns if c not in groups}
              if len(tot) else None)
    vtype = 'date' if a['fn'] in ('min', 'max') and types.get(a['col']) == 'date' else 'number'
    out_types = {}
    for g in groups:
        out_types[g] = types.get(g, 'text')
    for c in out.columns:
        if c not in groups:
            out_types[c] = vtype
    sort = cfg.get('sort') or {}
    field = sort.get('field') if sort.get('field') in out.columns else None
    if not field and 'Итого' in out.columns:
        field = 'Итого'
    if field:
        out = out.sort_values(field, ascending=(sort.get('dir') == 'asc'),
                              na_position='last', kind='mergesort').reset_index(drop=True)
    return {'mode': 'pivot', 'out_df': out, 'out_types': out_types, 'totals': totals,
            'src_count': int(len(df)), 'filtered_count': int(len(fdf))}


def _one_agg(obj, col, fn, ctype):
    if fn == 'count':
        return obj[col].count()
    if fn == 'distinct':
        return obj[col].nunique()
    if fn in ('sum', 'avg') and ctype != 'number':
        return obj[col].apply(lambda s: np.nan) if hasattr(obj, 'groups') else np.nan
    if fn == 'sum':
        return obj[col].sum(min_count=1)
    if fn == 'avg':
        return obj[col].mean()
    if fn == 'min':
        return obj[col].min()
    if fn == 'max':
        return obj[col].max()
    raise ValueError(fn)


def compute_report(df, types, cfg):
    """-> dict: mode, out_df, out_types, totals, src_count, filtered_count."""
    fdf = apply_filters(df, types, cfg.get('filters'))
    groups = [g for g in (cfg.get('groups') or []) if g in df.columns]
    aggs = [a for a in (cfg.get('aggs') or [])
            if a.get('col') in df.columns and a.get('fn') in AGG_LABEL]
    pcol = (cfg.get('pivot') or {}).get('col')
    if pcol and pcol in df.columns and groups and aggs:
        return _pivot_report(df, fdf, types, cfg, groups, aggs, pcol)
    totals = None
    if groups or aggs:
        mode = 'grouped'
        labels = [agg_label(a) for a in aggs]
        if groups:
            gb = fdf.groupby(groups, dropna=False, sort=False)
            data = {lbl: _one_agg(gb, a['col'], a['fn'], types.get(a['col'], 'text'))
                    for lbl, a in zip(labels, aggs)}
            if data:
                out = pd.DataFrame(data).reset_index()
            else:
                out = gb.size().reset_index(name='Строк')
                labels = ['Строк']
        else:
            out = pd.DataFrame([{lbl: _one_agg(fdf, a['col'], a['fn'], types.get(a['col'], 'text'))
                                 for lbl, a in zip(labels, aggs)}])
        totals = {lbl: _one_agg(fdf, a['col'], a['fn'], types.get(a['col'], 'text'))
                  for lbl, a in zip(labels, aggs)}
        out_types = {}
        for g in groups:
            out_types[g] = types.get(g, 'text')
        for lbl, a in zip(labels, aggs):
            out_types[lbl] = 'date' if a['fn'] in ('min', 'max') and types.get(a['col']) == 'date' else 'number'
        if not aggs:
            out_types['Строк'] = 'number'
    else:
        mode = 'detail'
        cols = [c for c in (cfg.get('detailCols') or []) if c in df.columns] or list(df.columns)
        out = fdf[cols].copy()
        out_types = {c: types.get(c, 'text') for c in cols}
    sort = cfg.get('sort') or {}
    field = sort.get('field') if sort.get('field') in out.columns else None
    if not field and mode == 'grouped' and aggs:
        field = agg_label(aggs[0])
    if field:
        out = out.sort_values(field, ascending=(sort.get('dir') == 'asc'),
                              na_position='last', kind='mergesort')
    out = out.reset_index(drop=True)
    return {'mode': mode, 'out_df': out, 'out_types': out_types, 'totals': totals,
            'src_count': int(len(df)), 'filtered_count': int(len(fdf))}


# ── Сериализация для интерфейса ──────────────────────────────────────────
def cell_out(v):
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NaT:
        return None
    if isinstance(v, pd.Timestamp):
        return {'d': v.strftime('%d.%m.%Y')}
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return None if np.isnan(v) else float(v)
    if isinstance(v, (int, float, str, bool)):
        return v
    return str(v)


def df_records(df, cap=None):
    d = df.head(cap) if cap else df
    return [[cell_out(v) for v in row] for row in d.itertuples(index=False, name=None)]


# ── Пакетный режим ────────────────────────────────────────────────────────
def batch_match(folder, tpl):
    """Находит файл для шаблона: точное имя, иначе шаблон-маска filePattern, свежайший по mtime."""
    src = tpl.get('source') or {}
    exact = os.path.join(folder, src.get('fileName') or '')
    if src.get('fileName') and os.path.isfile(exact):
        return exact
    pat = tpl.get('filePattern')
    if pat:
        hits = sorted(glob.glob(os.path.join(folder, pat)), key=os.path.getmtime, reverse=True)
        if hits:
            return hits[0]
    return None
