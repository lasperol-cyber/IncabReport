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
             'min': 'Минимум', 'max': 'Максимум', 'distinct': 'Уникальных',
             'median': 'Медиана'}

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
_STR_RX = re.compile(r'"[^"]*"|\'[^\']*\'')
_TOK_RX = re.compile(r'(?<!\w)[A-Za-zА-Яа-яЁё_]\w*')
_EQ_RX = re.compile(r'(?<![<>!=])=(?!=)')


def _f_idx(*xs):
    for x in xs:
        if isinstance(x, pd.Series):
            return x.index
    return None


def _f_wrap(r, idx):
    if isinstance(r, np.ndarray) and idx is not None and len(r) == len(idx):
        return pd.Series(r, index=idx)
    return r


def _S(x):
    """К строке/строковой серии, пустые -> ''."""
    if isinstance(x, pd.Series):
        return x.map(lambda v: '' if v is None or v is pd.NaT or
                     (isinstance(v, float) and np.isnan(v)) else str(v))
    return '' if x is None or (isinstance(x, float) and np.isnan(x)) else str(x)


def _pair(a, b):
    """Выравнивает два аргумента до серий с общим индексом (или оба скаляры)."""
    idx = _f_idx(a, b)
    if idx is None:
        return a, b, None
    A = a if isinstance(a, pd.Series) else pd.Series([a] * len(idx), index=idx)
    B = b if isinstance(b, pd.Series) else pd.Series([b] * len(idx), index=idx)
    return A, B, idx


# ── логика ──
def _f_if(c, a, b):
    return _f_wrap(np.where(c, a, b), _f_idx(c, a, b))

def _f_and(*xs):
    r = xs[0]
    for x in xs[1:]:
        r = np.logical_and(r, x)
    return _f_wrap(np.asarray(r), _f_idx(*xs)) if isinstance(r, np.ndarray) else r

def _f_or(*xs):
    r = xs[0]
    for x in xs[1:]:
        r = np.logical_or(r, x)
    return _f_wrap(np.asarray(r), _f_idx(*xs)) if isinstance(r, np.ndarray) else r

def _f_not(x):
    r = np.logical_not(x)
    return _f_wrap(np.asarray(r), _f_idx(x)) if isinstance(r, np.ndarray) else r

def _f_isna(x):
    return x.isna() if isinstance(x, pd.Series) else pd.isna(x)

def _f_notna(x):
    return x.notna() if isinstance(x, pd.Series) else not pd.isna(x)

def _f_ifempty(x, alt):
    return _f_wrap(np.where(_f_isna(x), alt, x), _f_idx(x, alt))

def _f_switch(x, *rest):
    default = rest[-1] if len(rest) % 2 == 1 else np.nan
    pairs = rest[:len(rest) - 1] if len(rest) % 2 == 1 else rest
    conds = [x == pairs[i] for i in range(0, len(pairs), 2)]
    vals = [pairs[i + 1] for i in range(0, len(pairs), 2)]
    return _f_wrap(np.select(conds, vals, default=default), _f_idx(x))


# ── даты ──
def _f_today():
    return pd.Timestamp.today().normalize()

def _f_date(y, m, d):
    return pd.Timestamp(int(y), int(m), int(d))

def _f_datev(x):
    if isinstance(x, pd.Series):
        return pd.to_datetime(x.map(parse_date), errors='coerce')
    return parse_date(x)

def _f_days(a, b):
    d = a - b
    if isinstance(d, pd.Series):
        return d.dt.days
    return d.days if hasattr(d, 'days') else np.nan

def _f_workdays(a, b):
    A, B, idx = _pair(a, b)
    if idx is None:
        if pd.isna(A) or pd.isna(B):
            return np.nan
        return float(np.busday_count(np.datetime64(pd.Timestamp(A).date()),
                                     np.datetime64(pd.Timestamp(B).date())))
    m = (pd.isna(A) | pd.isna(B)).to_numpy()
    Ad = np.where(m, np.datetime64('2000-01-01'),
                  pd.to_datetime(A).to_numpy().astype('datetime64[D]'))
    Bd = np.where(m, np.datetime64('2000-01-01'),
                  pd.to_datetime(B).to_numpy().astype('datetime64[D]'))
    r = np.busday_count(Ad.astype('datetime64[D]'), Bd.astype('datetime64[D]')).astype('float')
    r[m] = np.nan
    return pd.Series(r, index=idx)

def _f_edate(x, n):
    return x + pd.DateOffset(months=int(n))

def _f_eom(x):
    r = x + pd.offsets.MonthEnd(0)
    return r.dt.normalize() if isinstance(r, pd.Series) else r.normalize()

def _f_bom(x):
    if isinstance(x, pd.Series):
        return x.dt.to_period('M').dt.start_time
    return pd.Timestamp(x.year, x.month, 1)

def _part(x, attr):
    return getattr(x.dt, attr) if isinstance(x, pd.Series) else getattr(x, attr)

def _f_year(x):
    return _part(x, 'year')

def _f_month(x):
    return _part(x, 'month')

def _f_dayn(x):
    return _part(x, 'day')

def _f_quarter(x):
    return _part(x, 'quarter')

def _f_weekday(x):
    return (x.dt.dayofweek + 1) if isinstance(x, pd.Series) else (x.dayofweek + 1)

def _f_weeknum(x):
    if isinstance(x, pd.Series):
        return x.dt.isocalendar().week.astype('float')
    return float(x.isocalendar()[1])


# ── числа ──
def _f_round(x, n=0):
    return _f_wrap(np.round(np.asarray(x, dtype='float') if isinstance(x, pd.Series) else x, int(n)), _f_idx(x))

def _f_ceil(x, n=0):
    m = 10 ** int(n)
    return _f_wrap(np.ceil(np.multiply(x, m)) / m, _f_idx(x))

def _f_floor(x, n=0):
    m = 10 ** int(n)
    return _f_wrap(np.floor(np.multiply(x, m)) / m, _f_idx(x))

def _f_int(x):
    return _f_wrap(np.floor(x), _f_idx(x))

def _f_mod(a, b):
    return _f_wrap(np.mod(a, b), _f_idx(a, b))

def _f_abs(x):
    return _f_wrap(np.abs(x), _f_idx(x))

def _f_sign(x):
    return _f_wrap(np.sign(x), _f_idx(x))

def _f_sqrt(x):
    return _f_wrap(np.sqrt(x), _f_idx(x))

def _f_pow(a, b):
    return _f_wrap(np.power(a, b), _f_idx(a, b))

def _f_min(a, b):
    return _f_wrap(np.minimum(a, b), _f_idx(a, b))

def _f_max(a, b):
    return _f_wrap(np.maximum(a, b), _f_idx(a, b))

def _f_num(x):
    if isinstance(x, pd.Series):
        return pd.to_numeric(x.map(parse_number), errors='coerce')
    return parse_number(x)


# ── текст ──
def _f_concat(*xs):
    idx = _f_idx(*xs)
    if idx is None:
        return ''.join(_S(x) for x in xs)
    r = pd.Series([''] * len(idx), index=idx)
    for x in xs:
        r = r + _S(x)
    return r

def _f_len(x):
    s = _S(x)
    return s.str.len() if isinstance(s, pd.Series) else len(s)

def _f_left(x, n):
    n = max(0, int(n))
    s = _S(x)
    return s.str[:n] if isinstance(s, pd.Series) else s[:n]

def _f_right(x, n):
    n = max(0, int(n))
    s = _S(x)
    if n == 0:
        return s.str[:0] if isinstance(s, pd.Series) else ''
    return s.str[-n:] if isinstance(s, pd.Series) else s[-n:]

def _f_mid(x, start, n):
    a = max(0, int(start) - 1)
    b = a + max(0, int(n))
    s = _S(x)
    return s.str.slice(a, b) if isinstance(s, pd.Series) else s[a:b]

def _f_trim(x):
    s = _S(x)
    return s.str.strip() if isinstance(s, pd.Series) else s.strip()

def _f_upper(x):
    s = _S(x)
    return s.str.upper() if isinstance(s, pd.Series) else s.upper()

def _f_lower(x):
    s = _S(x)
    return s.str.lower() if isinstance(s, pd.Series) else s.lower()

def _f_substitute(x, a, b):
    s = _S(x)
    return s.str.replace(str(a), str(b), regex=False) if isinstance(s, pd.Series) else s.replace(str(a), str(b))

def _f_find(what, where):
    s = _S(where)
    if isinstance(s, pd.Series):
        return s.str.find(str(what)) + 1
    return s.find(str(what)) + 1

def _f_contains(x, sub):
    s = _S(x)
    q = str(sub).lower()
    return s.str.lower().str.contains(q, regex=False) if isinstance(s, pd.Series) else (q in s.lower())

def _f_starts(x, sub):
    s = _S(x)
    q = str(sub).lower()
    return s.str.lower().str.startswith(q) if isinstance(s, pd.Series) else s.lower().startswith(q)

def _f_ends(x, sub):
    s = _S(x)
    q = str(sub).lower()
    return s.str.lower().str.endswith(q) if isinstance(s, pd.Series) else s.lower().endswith(q)

_TXT_FMT = [('ГГГГ', '%Y'), ('ГГ', '%y'), ('ММ', '%m'), ('ДД', '%d')]

def _f_text(x, fmt=None):
    is_dt = (isinstance(x, pd.Series) and pd.api.types.is_datetime64_any_dtype(x)) or isinstance(x, pd.Timestamp)
    if fmt and is_dt:
        f = str(fmt)
        for ru, py in _TXT_FMT:
            f = f.replace(ru, py)
        return x.dt.strftime(f) if isinstance(x, pd.Series) else x.strftime(f)
    return _S(x)


# ── итоги и оконные (по всему источнику до группировки) ──
def _f_total(x):
    return x.sum() if isinstance(x, pd.Series) else x

def _f_avg_all(x):
    return x.mean() if isinstance(x, pd.Series) else x

def _f_share(x):
    t = x.sum()
    return x / t if t else x * np.nan

def _f_cumsum(x):
    return x.cumsum()

def _f_rank(x):
    return x.rank(ascending=False, method='min')

def _f_sumby(x, g):
    return x.groupby(g).transform('sum')

def _f_avgby(x, g):
    return x.groupby(g).transform('mean')

def _f_cntby(x, g):
    return x.groupby(g).transform('count')

def _f_minby(x, g):
    return x.groupby(g).transform('min')

def _f_maxby(x, g):
    return x.groupby(g).transform('max')

def _f_shareby(x, g):
    t = x.groupby(g).transform('sum')
    return x / t.where(t != 0)


def _f_sumif(x, c):
    return x.where(c).sum() if isinstance(x, pd.Series) else (x if c else 0.0)

def _f_cntif(c):
    return float(pd.Series(c).sum()) if not np.isscalar(c) else float(bool(c))

def _f_avgif(x, c):
    return x.where(c).mean() if isinstance(x, pd.Series) else (x if c else np.nan)


# (имя, алиас, реализация) — при подстановке сортируются по длине имени
FORMULA_FUNCS = [
    ('ЕСЛИПУСТО', '_ifempty', _f_ifempty), ('ПЕРЕКЛЮЧ', '_switch', _f_switch),
    ('НЕПУСТО', '_notna', _f_notna), ('ПУСТО', '_isna', _f_isna),
    ('ЕСЛИ', '_if', _f_if), ('ИЛИ', '_or', _f_or), ('НЕ', '_not', _f_not), ('И', '_and', _f_and),
    ('СЕГОДНЯ', '_today', _f_today), ('ДАТАЗНАЧ', '_datev', _f_datev), ('ДАТАМЕС', '_edate', _f_edate),
    ('ДАТА', '_date', _f_date), ('РАБДНИ', '_workdays', _f_workdays), ('ДНЕЙ', '_days', _f_days),
    ('КОНМЕСЯЦА', '_eom', _f_eom), ('НАЧМЕСЯЦА', '_bom', _f_bom),
    ('ГОД', '_year', _f_year), ('МЕСЯЦ', '_month', _f_month), ('ДЕНЬНЕД', '_weekday', _f_weekday),
    ('ДЕНЬ', '_dayn', _f_dayn), ('КВАРТАЛ', '_quarter', _f_quarter), ('НОМНЕДЕЛИ', '_weeknum', _f_weeknum),
    ('ОКРУГЛВВЕРХ', '_ceil', _f_ceil), ('ОКРУГЛВНИЗ', '_floor', _f_floor), ('ОКРУГЛ', '_round', _f_round),
    ('ЦЕЛОЕ', '_int', _f_int), ('ОСТАТ', '_mod', _f_mod), ('АБС', '_abs', _f_abs),
    ('ЗНАК', '_sign', _f_sign), ('КОРЕНЬ', '_sqrt', _f_sqrt), ('СТЕПЕНЬ', '_pow', _f_pow),
    ('МИН', '_fmin', _f_min), ('МАКС', '_fmax', _f_max), ('ЧИСЛО', '_num', _f_num),
    ('СЦЕПИТЬ', '_concat', _f_concat), ('ДЛСТР', '_len', _f_len),
    ('ЛЕВСИМВ', '_left', _f_left), ('ПРАВСИМВ', '_right', _f_right), ('ПСТР', '_mid', _f_mid),
    ('СЖПРОБЕЛЫ', '_trim', _f_trim), ('ПРОПИСН', '_upper', _f_upper), ('СТРОЧН', '_lower', _f_lower),
    ('ПОДСТАВИТЬ', '_subst', _f_substitute), ('НАЙТИ', '_find', _f_find),
    ('СОДЕРЖИТ', '_contains', _f_contains), ('НАЧИНАЕТСЯ', '_starts', _f_starts),
    ('ЗАКАНЧИВАЕТСЯ', '_ends', _f_ends), ('ТЕКСТ', '_text', _f_text),
    ('ИТОГ', '_total', _f_total), ('СРЗНАЧВСЕГО', '_avg_all', _f_avg_all),
    ('ДОЛЯ', '_share', _f_share), ('НАРАСТИТОГ', '_cumsum', _f_cumsum), ('РАНГ', '_rank', _f_rank),
    ('СУММАПО', '_sumby', _f_sumby), ('СРЗНАЧПО', '_avgby', _f_avgby), ('КОЛПО', '_cntby', _f_cntby),
    ('МИНПО', '_minby', _f_minby), ('МАКСПО', '_maxby', _f_maxby), ('ДОЛЯПО', '_shareby', _f_shareby),
    ('СУММЕСЛИ', '_sumif', _f_sumif), ('СЧЁТЕСЛИ', '_cntif', _f_cntif),
    ('СЧЕТЕСЛИ', '_cntif', _f_cntif), ('СРЗНАЧЕСЛИ', '_avgif', _f_avgif),
]
_FN_IMPL = {al: fn for _, al, fn in FORMULA_FUNCS}


def eval_formula(df, expr):
    """Формула в стиле Excel (рус.): [Колонка], ~60 функций, «;» между аргументами,
    десятичная запятая, строки в кавычках, сравнения = <> > >= < <=.
    Возвращает (Series|скаляр, None) или (None, 'текст ошибки')."""
    work = expr
    local = {}
    def _take_str(m):
        k = f's{len(local)}'
        local[k] = m.group(0)[1:-1]
        return k
    work = _STR_RX.sub(_take_str, work)
    names = _CC_TOKEN_RX.findall(work)
    missing = [n for n in names if n not in df.columns]
    if missing:
        return None, 'нет колонок: ' + ', '.join(missing)
    for i, n in enumerate(dict.fromkeys(names)):
        local[f'c{i}'] = df[n]
        work = work.replace(f'[{n}]', f'c{i}')
    for ru, al, _ in sorted(FORMULA_FUNCS, key=lambda t: -len(t[0])):
        work = re.sub(rf'(?i)(?<![\wА-Яа-яЁё]){ru}\s*\(', al + '(', work)
    work = work.replace(',', '.').replace(';', ',').replace('<>', '!=')
    work = _EQ_RX.sub('==', work)
    allowed = set(local) | set(_FN_IMPL)
    bad = sorted(set(_TOK_RX.findall(work)) - allowed)
    if bad:
        return None, ('неизвестные имена: ' + ', '.join(bad) +
                      ' — колонки берите в [квадратных скобках], список функций — в конструкторе ƒx')
    env = dict(local)
    env.update(_FN_IMPL)
    try:
        res = eval(compile(work, '<формула>', 'eval'), {'__builtins__': {}}, env)
    except Exception as e:
        return None, f'ошибка вычисления — {e}'
    return res, None


def formula_used_cols(df, expr):
    """Колонки, на которые ссылается формула (для предпросмотра)."""
    clean = _STR_RX.sub('', expr or '')
    return [n for n in dict.fromkeys(_CC_TOKEN_RX.findall(clean)) if n in df.columns]


def apply_computed(df, types, computed, warnings):
    """Вычисляемые колонки: [Колонка], функции Excel (рус.), «;» между аргументами."""
    for cc in computed or []:
        name = (cc.get('name') or '').strip()
        expr = (cc.get('expr') or '').strip()
        if not name or not expr:
            continue
        res, err = eval_formula(df, expr)
        if err:
            warnings.append(f'«{name}»: {err}')
            continue
        if not isinstance(res, pd.Series):
            res = pd.Series([res] * len(df), index=df.index)
        if pd.api.types.is_timedelta64_dtype(res):
            res = res.dt.days.astype('float')  # разность дат -> дни
        if pd.api.types.is_bool_dtype(res):
            res = res.astype(int)              # логика -> 1/0
        df[name] = res
        if pd.api.types.is_datetime64_any_dtype(res):
            types[name] = 'date'
        elif pd.api.types.is_numeric_dtype(res):
            types[name] = 'number'
        else:
            types[name] = 'text'
    return df, types


def preview_formula(df, types, computed_before, name, expr):
    """Живая проверка формулы для конструктора: тип + первые значения на образце."""
    sample = df.head(200).copy()
    w = []
    sample, st = apply_computed(sample, dict(types), computed_before, w)
    res, err = eval_formula(sample, expr)
    if err:
        return {'err': err}
    if not isinstance(res, pd.Series):
        res = pd.Series([res] * len(sample), index=sample.index)
    if pd.api.types.is_timedelta64_dtype(res):
        res = res.dt.days.astype('float')
    if pd.api.types.is_bool_dtype(res):
        res = res.astype(int)
    if pd.api.types.is_datetime64_any_dtype(res):
        t = 'date'
    elif pd.api.types.is_numeric_dtype(res):
        t = 'number'
    else:
        t = 'text'
    used = formula_used_cols(sample, expr)[:4]
    n = min(5, len(sample))
    rows = []
    for i in range(n):
        rows.append([cell_out(sample[c].iloc[i]) for c in used] + [cell_out(res.iloc[i])])
    vals = [cell_out(v) for v in res.head(5)]
    return {'ok': True, 'type': t, 'sample': vals, 'cols': used, 'rows': rows}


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
    elif mode == 'model':
        base = source.get('base')
        if (not base or base not in store.files) and source.get('baseName'):
            base = store.find_by_name(source['baseName'])
        if not base or base not in store.files:
            raise ValueError('Базовая таблица модели не найдена — загрузите файлы')

        def _fid(l, key, nkey):
            fid = l.get(key)
            if not fid or fid not in store.files:
                fid = store.find_by_name(l.get(nkey) or '')
            return fid

        pending = []
        for l in (source.get('links') or []):
            lf, rf = _fid(l, 'left', 'leftName'), _fid(l, 'right', 'rightName')
            if not lf or not rf:
                raise ValueError('Связка ссылается на файл, который не загружен: '
                                 + str(l.get('leftName') or l.get('rightName') or '?'))
            pending.append({'lf': lf, 'rf': rf, 'lk': l.get('left_on'), 'rk': l.get('right_on'),
                            'how': 'inner' if l.get('how') == 'inner' else 'left'})
        bdf, bcols, btypes = store.table(base)
        df = bdf.copy()
        types = dict(btypes)
        colmap = {(base, c): c for c in bcols}
        attached = {base}
        nlinks = len(pending)
        while pending:
            progressed = False
            for l in pending[:]:
                if l['rf'] in attached and l['lf'] not in attached:
                    # связь протянута «наоборот» — разворачиваем
                    l['lf'], l['rf'], l['lk'], l['rk'] = l['rf'], l['lf'], l['rk'], l['lk']
                if l['lf'] not in attached:
                    continue
                if l['rf'] in attached:
                    pending.remove(l)
                    warnings.append('Лишняя связка пропущена: обе таблицы уже в модели')
                    progressed = True
                    continue
                lcol = colmap.get((l['lf'], l['lk']))
                if not lcol or lcol not in df.columns:
                    raise ValueError(f'Ключ «{l["lk"]}» не найден в модели')
                rdf, rcols, rtypes = store.table(l['rf'])
                if l['rk'] not in rcols:
                    raise ValueError(f'Ключ «{l["rk"]}» не найден в «{store.files[l["rf"]]["name"]}»')
                short = os.path.splitext(store.files[l['rf']]['name'])[0]
                R = rdf.copy()
                R['__k'] = _norm_key(R[l['rk']])
                R = R.drop(columns=[l['rk']]).drop_duplicates(subset='__k', keep='first')
                ren = {}
                for c in R.columns:
                    if c == '__k':
                        continue
                    nc = c if c not in df.columns else f'{c} · {short}'
                    k = 2
                    while nc in df.columns:
                        nc = f'{c} · {short} ({k})'
                        k += 1
                    ren[c] = nc
                R = R.rename(columns=ren)
                df = df.assign(__k=_norm_key(df[lcol])).merge(R, on='__k', how=l['how']).drop(columns='__k')
                for c, nc in ren.items():
                    colmap[(l['rf'], c)] = nc
                    types[nc] = rtypes[c]
                colmap[(l['rf'], l['rk'])] = lcol  # ключ справочника «слился» с левым
                if l['how'] == 'left' and ren:
                    first = list(ren.values())[0]
                    warnings.append(f'{short}: найдено {int(df[first].notna().sum())} из {len(df)}')
                attached.add(l['rf'])
                pending.remove(l)
                progressed = True
            if not progressed:
                raise ValueError('Связки не образуют цепочку от базовой таблицы — '
                                 'соедините каждую таблицу с базовой напрямую или через другие')
        label = f'Модель: {store.files[base]["name"]} + связок: {nlinks}'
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
    today = pd.Timestamp.today().normalize()
    mask = pd.Series(True, index=df.index)
    for f in filters or []:
        col, op = f.get('col'), f.get('op')
        val, val2 = f.get('val', ''), f.get('val2', '')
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
        cmp = None
        if t == 'number':
            a = parse_number(val)
            if op == 'between':
                b = parse_number(val2)
                cmp = (s >= a) & (s <= b) if not (np.isnan(a) or np.isnan(b)) else (mask & False)
            elif not np.isnan(a):
                cmp = {'eq': s == a, 'neq': s != a, 'gt': s > a, 'gte': s >= a,
                       'lt': s < a, 'lte': s <= a}.get(op)
            else:
                mask &= False
                continue
        elif t == 'date':
            d = s.dt.normalize()
            if op == 'last_days':
                n = parse_number(val)
                if np.isnan(n):
                    mask &= False
                    continue
                cmp = (d >= today - pd.Timedelta(days=max(0, int(n) - 1))) & (d <= today)
            elif op == 'this_month':
                cmp = (d.dt.year == today.year) & (d.dt.month == today.month)
            elif op == 'last_month':
                pm = (today.replace(day=1) - pd.Timedelta(days=1))
                cmp = (d.dt.year == pm.year) & (d.dt.month == pm.month)
            elif op == 'this_year':
                cmp = d.dt.year == today.year
            elif op == 'between':
                a, b = parse_date(val), parse_date(val2)
                cmp = (d >= a.normalize()) & (d <= b.normalize()) if not (pd.isna(a) or pd.isna(b)) else (mask & False)
            else:
                a = parse_date(val)
                if pd.isna(a):
                    mask &= False
                    continue
                a = a.normalize()
                cmp = {'on': d == a, 'after': d >= a, 'before': d <= a}.get(op)
        else:
            sv = s.fillna('').astype(str).str.lower()
            q = str(val or '').lower()
            if op == 'in_list':
                items = {x.strip().lower() for x in str(val or '').split(';') if x.strip()}
                cmp = sv.isin(items) if items else (mask & False)
            else:
                cmp = {'contains': sv.str.contains(re.escape(q), na=False),
                       'ncontains': ~sv.str.contains(re.escape(q), na=False),
                       'eq': sv == q, 'neq': sv != q,
                       'starts': sv.str.startswith(q)}.get(op)
        if cmp is None:
            continue
        mask &= cmp.fillna(False) & ~empty
    return df[mask]


def distinct_values(df, col, cap=200):
    """Частые значения колонки для подсказок в фильтрах."""
    if col not in df.columns:
        return []
    s = df[col].dropna()
    if pd.api.types.is_datetime64_any_dtype(s):
        s = s.dt.strftime('%d.%m.%Y')
    vc = s.astype(str).str.strip()
    vc = vc[vc != ''].value_counts().head(cap)
    return sorted(vc.index.tolist(), key=str.lower)


# ── Отчёт ─────────────────────────────────────────────────────────────────
def _agg_fn(fn):
    return {'count': 'count', 'distinct': pd.Series.nunique,
            'sum': lambda s: s.sum(min_count=1), 'avg': 'mean',
            'min': 'min', 'max': 'max', 'median': 'median'}[fn]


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
    if fn == 'median':
        return obj[col].median() if ctype == 'number' else np.nan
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


# ── Профиль данных (для «зрячего» ИИ) ─────────────────────────────────────
def profile(df, types, top=8):
    """Текстовый профиль: реальные значения, статистика, пустые — по каждой колонке."""
    lines = []
    n = max(len(df), 1)
    tn = {'number': 'число', 'date': 'дата', 'text': 'текст'}
    for c in df.columns:
        t = types.get(c, 'text')
        s = df[c]
        emp = int(s.isna().sum())
        info = f'- [{c}] ({tn.get(t, t)}'
        if emp:
            info += f', пусто {round(emp * 100 / n)}%'
        info += ')'
        nn = s.dropna()
        if not len(nn):
            lines.append(info + ': все значения пустые')
            continue
        if t == 'number':
            info += f': от {nn.min():g} до {nn.max():g}, среднее {nn.mean():g}'
        elif t == 'date':
            info += f': с {nn.min().strftime("%d.%m.%Y")} по {nn.max().strftime("%d.%m.%Y")}'
        else:
            vc = nn.astype(str).str.strip()
            vc = vc[vc != ''].value_counts()
            u = len(vc)
            vals = '; '.join(f'"{v}"×{k}' for v, k in vc.head(top).items())
            if len(vals) > 220:
                vals = vals[:220] + '…'
            info += f': уникальных {u}. Частые: {vals}'
            if u > top:
                info += ' …'
        lines.append(info)
    return '\n'.join(lines)


# ── Drill-through: детальные строки за ячейкой свода ─────────────────────
def drill_rows(df, types, cfg, group_vals, cap=500):
    """Строки источника после фильтров, сузенные до выбранной группы.
    group_vals: [[колонка, значение], ...] — значение как в сериализации UI
    (число, строка, {'d': 'дд.мм.гггг'} или None для пустых)."""
    fdf = apply_filters(df, types, cfg.get('filters'))
    for col, val in group_vals or []:
        if col not in fdf.columns:
            continue
        s = fdf[col]
        if val is None:
            fdf = fdf[s.isna()]
        elif isinstance(val, dict) and 'd' in val:
            d = parse_date(val['d'])
            fdf = fdf[s.dt.normalize() == d.normalize()] if not pd.isna(d) else fdf[s.isna()]
        elif types.get(col) == 'number':
            fdf = fdf[s == float(val)]
        elif types.get(col) == 'text' and str(val) == '(пусто)':
            fdf = fdf[s.isna() | (s.fillna('').astype(str).str.strip() == '')]
        else:
            fdf = fdf[s.astype(str) == str(val)]
    total = int(len(fdf))
    out = fdf.head(cap)
    return out, total


# ── Сравнение двух выгрузок: что изменилось ───────────────────────────────
def compare_files(store, fid_a, fid_b, key, sample=6):
    """A — прошлая выгрузка, B — новая. Возвращает новые/исчезнувшие ключи
    и изменившиеся значения по совпадающим колонкам."""
    dfa, ca, ta = store.table(fid_a)
    dfb, cb, tb = store.table(fid_b)
    if key not in ca or key not in cb:
        raise ValueError(f'Колонка «{key}» должна быть в обоих файлах')
    A = dfa.copy()
    B = dfb.copy()
    A['__k'] = _norm_key(A[key])
    B['__k'] = _norm_key(B[key])
    A = A.dropna(subset=['__k']).drop_duplicates('__k').set_index('__k')
    B = B.dropna(subset=['__k']).drop_duplicates('__k').set_index('__k')
    ka, kb = set(A.index), set(B.index)
    added = sorted(kb - ka)
    removed = sorted(ka - kb)
    common = sorted(ka & kb)
    cols = [c for c in cb if c in ca and c != key]
    changed = []
    if common:
        Ai, Bi = A.loc[common], B.loc[common]
        for c in cols:
            sa, sb = Ai[c], Bi[c]
            both_na = sa.isna() & sb.isna()
            if ta.get(c) == 'text' or tb.get(c) == 'text' or ta.get(c) != tb.get(c):
                neq = (sa.fillna('').astype(str).str.strip() !=
                       sb.fillna('').astype(str).str.strip())
            else:
                neq = (sa != sb) & ~both_na
            idxs = list(neq[neq].index)
            if idxs:
                smp = [{'key': k, 'old': cell_out(Ai.at[k, c]), 'new': cell_out(Bi.at[k, c])}
                       for k in idxs[:sample]]
                changed.append({'col': c, 'n': len(idxs), 'sample': smp})
    changed.sort(key=lambda x: -x['n'])
    return {'key': key,
            'a': store.files[fid_a]['name'], 'b': store.files[fid_b]['name'],
            'rows_a': int(len(A)), 'rows_b': int(len(B)), 'common': len(common),
            'added': {'n': len(added), 'sample': added[:10]},
            'removed': {'n': len(removed), 'sample': removed[:10]},
            'changed': changed[:12]}
