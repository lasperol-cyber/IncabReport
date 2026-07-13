# -*- coding: utf-8 -*-
"""Смоук-тест ядра: типизация -> фильтры -> группировка -> объединение -> связка ->
вычисляемые колонки -> сортировка -> сериализация -> пакетный подбор файла."""
import os
import sys
import datetime as dt

import numpy as np
import pandas as pd

# Windows-консоль (в т.ч. раннер GitHub Actions) по умолчанию cp1252/cp866 —
# кириллица в print() падает с UnicodeEncodeError. Переводим вывод в UTF-8.
try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import engine as E

TMP = '/tmp/rsp_test'
os.makedirs(TMP, exist_ok=True)
N = 0


def ok(name, cond):
    global N
    N += 1
    if not cond:
        print('FAIL:', name)
        sys.exit(1)
    print('  ok', name)


# ── Синтетические выгрузки САП ────────────────────────────────────────────
orders = pd.DataFrame({
    'Заказ': [1001, 1002, 1003, 1004, 1005],
    'Менеджер': ['Иванов', 'Иванов', 'Петров', 'Петров', 'Сидоров'],
    'Км': ['1 200,5', 10, 7, '', '2 000'],
    'Дата отгрузки': ['12.05.2026', dt.datetime(2026, 5, 20), '01.06.2026', '02.06.2026', '15.06.2026'],
    'Статус': ['принят', 'принят', 'отклонён', 'принят', 'принят'],
})
orders.to_excel(os.path.join(TMP, 'заказы_июнь.xlsx'), index=False)

orders2 = orders.copy()
orders2['Заказ'] = [2001, 2002, 2003, 2004, 2005]
orders2.to_excel(os.path.join(TMP, 'заказы_июль.xlsx'), index=False)

disp = pd.DataFrame({
    'Номер заказа': ['1001', '1002', '1003', '9999'],
    'Дата выпуска': ['10.05.2026', '25.05.2026', '30.05.2026', '01.01.2026'],
    'Статус пр-ва': ['выпущен', 'выпущен', 'в работе', 'выпущен'],
})
disp.to_csv(os.path.join(TMP, 'диспетчерский.csv'), index=False, sep=';', encoding='cp1251')

# ── Загрузка и типизация ─────────────────────────────────────────────────
st = E.DataStore()
f1 = st.load_path(os.path.join(TMP, 'заказы_июнь.xlsx'))
f2 = st.load_path(os.path.join(TMP, 'заказы_июль.xlsx'))
f3 = st.load_path(os.path.join(TMP, 'диспетчерский.csv'))

df, cols, types = st.table(f1)
ok('xlsx: 5 строк, 5 колонок', len(df) == 5 and len(cols) == 5)
ok('типизация: Км=число, Дата=дата, Менеджер=текст',
   types['Км'] == 'number' and types['Дата отгрузки'] == 'date' and types['Менеджер'] == 'text')
ok('«1 200,5» разобрано в 1200.5', df['Км'].iloc[0] == 1200.5)

ddf, dcols, dtypes = st.table(f3)
ok('csv cp1251 «;»: 4 строки, кириллица цела', len(ddf) == 4 and 'Статус пр-ва' in dcols)

# ── Одиночный источник: фильтр + группировка + агрегаты + сортировка ─────
src_df, src_types, label, warn = E.assemble(st, {'mode': 'single', 'file_id': f1})
rep = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Статус', 'op': 'eq', 'val': 'принят'}],
    'groups': ['Менеджер'],
    'aggs': [{'col': 'Км', 'fn': 'sum'}, {'col': 'Дата отгрузки', 'fn': 'max'}],
    'sort': {'field': '', 'dir': 'desc'},
})
out = rep['out_df']
ok('фильтр: 4 из 5', rep['filtered_count'] == 4)
ok('групп: 3', len(out) == 3)
iv = out[out['Менеджер'] == 'Иванов'].iloc[0]
ok('Сумма Иванов = 1210.5', abs(iv['Сумма: Км'] - 1210.5) < 1e-9)
pt = out[out['Менеджер'] == 'Петров'].iloc[0]
ok('Сумма Петров (пустые Км) = NaN', pd.isna(pt['Сумма: Км']))
ok('Макс. дата Иванов = 20.05.2026', iv['Максимум: Дата отгрузки'] == pd.Timestamp(2026, 5, 20))
ok('Итого = 3210.5', abs(rep['totals']['Сумма: Км'] - 3210.5) < 1e-9)
ok('убыв.: Сидоров(2000) после Иванова? нет — 2000>1210.5, Сидоров первый',
   out.iloc[0]['Менеджер'] == 'Сидоров')
ok('NaN в конце при убывании', pd.isna(out.iloc[-1]['Сумма: Км']))

repa = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Статус', 'op': 'eq', 'val': 'принят'}],
    'groups': ['Менеджер'],
    'aggs': [{'col': 'Км', 'fn': 'sum'}],
    'sort': {'field': 'Сумма: Км', 'dir': 'asc'},
})
ok('NaN в конце и при возрастании', pd.isna(repa['out_df'].iloc[-1]['Сумма: Км']))

# ── Фильтр по дате ────────────────────────────────────────────────────────
repd = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Дата отгрузки', 'op': 'after', 'val': '2026-05-20'}],
    'groups': [], 'aggs': [{'col': 'Заказ', 'fn': 'count'}],
})
ok('дата «не раньше 20.05»: 4 строки', repd['out_df'].iloc[0]['Количество: Заказ'] == 4)

# ── Объединение совместимых файлов ────────────────────────────────────────
u_df, u_types, u_label, _ = E.assemble(st, {'mode': 'union'})
ok('объединение: 10 строк + колонка «Файл»', len(u_df) == 10 and 'Файл' in u_df.columns)

# ── Связка по ключу (число 1001 ↔ строка "1001") ─────────────────────────
j_df, j_types, j_label, j_warn = E.assemble(st, {
    'mode': 'join', 'left': f1, 'right': f3,
    'left_on': 'Заказ', 'right_on': 'Номер заказа', 'how': 'left',
})
ok('связка: 5 строк, подтянуты колонки справочника',
   len(j_df) == 5 and 'Статус пр-ва' in j_df.columns)
m = j_df[j_df['Заказ'] == 1001].iloc[0]
ok('ключ число↔строка сматчился', m['Статус пр-ва'] == 'выпущен')
ok('несматченный заказ 1004 -> NaN', pd.isna(j_df[j_df['Заказ'] == 1004].iloc[0]['Статус пр-ва']))
ok('предупреждение о покрытии связки', any('3 из 5' in w for w in j_warn))

# ── Вычисляемая колонка: разность дат -> дни ──────────────────────────────
c_df, c_types, _, c_warn = E.assemble(st, {
    'mode': 'join', 'left': f1, 'right': f3,
    'left_on': 'Заказ', 'right_on': 'Номер заказа', 'how': 'left',
}, computed=[{'name': 'Запас, дн', 'expr': '[Дата отгрузки] - [Дата выпуска]'},
             {'name': 'Км x2', 'expr': '[Км] * 2'}])
ok('вычисляемая: тип число', c_types['Запас, дн'] == 'number')
ok('разность дат в днях = 2', c_df[c_df['Заказ'] == 1001].iloc[0]['Запас, дн'] == 2)
ok('Км x2 = 2401.0', c_df[c_df['Заказ'] == 1001].iloc[0]['Км x2'] == 2401.0)

bad_df, bad_types, _, bad_warn = E.assemble(st, {'mode': 'single', 'file_id': f1},
                                            computed=[{'name': 'x', 'expr': '__import__("os")'}])
ok('опасное выражение отклонено', any('неизвестные имена' in w for w in bad_warn))

# ── Сериализация ─────────────────────────────────────────────────────────
recs = E.df_records(rep['out_df'], cap=10)
ok('сериализация: дата как {d:...}, NaN как None',
   isinstance(recs[0][2], dict) and 'd' in recs[0][2] and recs[-1][1] is None)

# ── Пакетный подбор файла ────────────────────────────────────────────────
tpl = {'source': {'fileName': 'заказы_июнь.xlsx'}}
ok('batch: точное имя', E.batch_match(TMP, tpl).endswith('заказы_июнь.xlsx'))
tpl2 = {'source': {'fileName': 'нет_такого.xlsx'}, 'filePattern': 'заказы_*.xlsx'}
ok('batch: маска берёт свежайший', E.batch_match(TMP, tpl2) is not None)

print(f'ENGINE_OK — тестов пройдено: {N}')

# ── Свод «строки × колонки» ───────────────────────────────────────────────
pvr = E.compute_report(src_df, src_types, {
    'filters': [],
    'groups': ['Менеджер'],
    'aggs': [{'col': 'Км', 'fn': 'sum'}],
    'pivot': {'col': 'Статус'},
    'sort': {'field': '', 'dir': 'desc'},
})
po = pvr['out_df']
ok('свод: режим pivot, 3 строки', pvr['mode'] == 'pivot' and len(po) == 3)
ok('свод: столбцы = статусы + Итого',
   'принят' in po.columns and 'отклонён' in po.columns and 'Итого' in po.columns)
iv2 = po[po['Менеджер'] == 'Иванов'].iloc[0]
ok('свод: Иванов/принят = 1210.5, отклонён пусто',
   abs(iv2['принят'] - 1210.5) < 1e-9 and pd.isna(iv2['отклонён']))
ok('свод: строка Итого — 3217.5 всего, 7 отклонённых',
   abs(pvr['totals']['Итого'] - 3217.5) < 1e-9 and abs(pvr['totals']['отклонён'] - 7) < 1e-9)
ok('свод: сортировка по Итого убыв. — Сидоров первый', po.iloc[0]['Менеджер'] == 'Сидоров')
ok('свод: тип значений — число', pvr['out_types']['принят'] == 'number')
print(f'PIVOT_OK — всего тестов: {N}')

# ── Формулы в стиле Excel (рус.) ─────────────────────────────────────────
def calc(expr):
    d, t, _, w = E.assemble(st, {'mode': 'single', 'file_id': f1},
                            computed=[{'name': 'X', 'expr': expr}])
    return d, t, w

d1, t1, w1 = calc('ЕСЛИ([Статус]="принят"; [Км]; 0)')
ok('ЕСЛИ со строкой: принят -> Км, отклонён -> 0',
   d1[d1['Заказ'] == 1001].iloc[0]['X'] == 1200.5 and d1[d1['Заказ'] == 1003].iloc[0]['X'] == 0)
d2, t2, _ = calc('ГОД([Дата отгрузки])')
ok('ГОД() = 2026, тип число', d2['X'].iloc[0] == 2026 and t2['X'] == 'number')
d3, _, _ = calc('ОКРУГЛ([Км]*1,105; 1)')
ok('ОКРУГЛ с десятичной запятой', abs(d3['X'].iloc[0] - 1326.6) < 1e-9)
d4, _, _ = calc('ЕСЛИ(И([Дата отгрузки]>=ДАТА(2026;6;1); [Дата отгрузки]<=ДАТА(2026;6;30)); 1; 0)')
ok('диапазон дат через И()+ДАТА(): 3 попадания', d4['X'].sum() == 3)
d5, t5, _ = calc('ДНЕЙ(СЕГОДНЯ(); [Дата отгрузки])')
ok('ДНЕЙ(СЕГОДНЯ();...) считается, тип число', t5['X'] == 'number' and d5['X'].notna().all())
d6, _, _ = calc('ЕСЛИ(ПУСТО([Км]); 0; [Км])')
ok('ПУСТО(): пустой Км стал 0', d6[d6['Заказ'] == 1004].iloc[0]['X'] == 0)
_, _, wb1 = calc('__import__("os")')
ok('__import__ отклонён контролем токенов', any('неизвестные имена' in w for w in wb1))
_, _, wb2 = calc('[Км].__class__')
ok('доступ к атрибутам отклонён', any('неизвестные имена' in w for w in wb2))
pv = E.preview_formula(*(st.table(f1)[0::2]), [], 'Тест', 'ЕСЛИ([Статус]="принят"; [Км]; 0)')
ok('предпросмотр формулы: тип и образцы', pv.get('ok') and pv['type'] == 'number' and pv['sample'][0] == 1200.5)
pv2 = E.preview_formula(*(st.table(f1)[0::2]), [], 'Тест', 'ЕСЛИ([Нет такой]; 1; 0)')
ok('предпросмотр: ошибка про отсутствующую колонку', 'нет колонок' in pv2.get('err', ''))

# ── Модель данных: цепочка из трёх таблиц, авторазворот направления ───────
mgr = pd.DataFrame({'Менеджер': ['Иванов', 'Петров'], 'Отдел': ['Продажи', 'Логистика']})
mgr.to_excel(os.path.join(TMP, 'отделы.xlsx'), index=False)
f4 = st.load_path(os.path.join(TMP, 'отделы.xlsx'))
m_df, m_types, m_label, m_warn = E.assemble(st, {
    'mode': 'model', 'base': f1,
    'links': [
        # нарочно «наоборот»: слева справочник — движок должен развернуть
        {'left': f4, 'left_on': 'Менеджер', 'right': f1, 'right_on': 'Менеджер', 'how': 'left'},
        {'left': f1, 'left_on': 'Заказ', 'right': f3, 'right_on': 'Номер заказа', 'how': 'left'},
    ]})
ok('модель: 5 строк, колонки обоих справочников',
   len(m_df) == 5 and 'Отдел' in m_df.columns and 'Статус пр-ва' in m_df.columns)
ok('модель: Иванов -> Продажи', m_df[m_df['Менеджер'] == 'Иванов'].iloc[0]['Отдел'] == 'Продажи')
ok('модель: Сидоров без отдела -> пусто', pd.isna(m_df[m_df['Менеджер'] == 'Сидоров'].iloc[0]['Отдел']))
ok('модель: покрытие по каждому справочнику', sum('найдено' in w for w in m_warn) == 2)
# формула поверх модели: остаток без выпуска
m2_df, _, _, _ = E.assemble(st, {
    'mode': 'model', 'base': f1,
    'links': [{'left': f1, 'left_on': 'Заказ', 'right': f3, 'right_on': 'Номер заказа', 'how': 'left'}],
}, computed=[{'name': 'Не выпущено', 'expr': 'ЕСЛИ(ПУСТО([Дата выпуска]); [Км]; 0)'}])
ok('формула поверх модели: заказ 1004 без выпуска -> Км в остатке',
   m2_df[m2_df['Заказ'] == 1005].iloc[0]['Не выпущено'] == 2000)
print(f'FORMULA_MODEL_OK — всего тестов: {N}')

# ── Библиотека формул v2 ─────────────────────────────────────────────────
d, t, w = calc('СЦЕПИТЬ([Менеджер]; " / "; [Статус])')
ok('СЦЕПИТЬ', d['X'].iloc[0] == 'Иванов / принят' and t['X'] == 'text')
d, _, _ = calc('ЛЕВСИМВ([Менеджер]; 3)')
ok('ЛЕВСИМВ', d['X'].iloc[0] == 'Ива')
d, _, _ = calc('ПОДСТАВИТЬ([Статус]; "принят"; "OK")')
ok('ПОДСТАВИТЬ', d['X'].iloc[0] == 'OK')
d, _, _ = calc('ЕСЛИ(СОДЕРЖИТ([Менеджер]; "ИВА"); 1; 0)')
ok('СОДЕРЖИТ без учёта регистра', d['X'].iloc[0] == 1 and d['X'].iloc[2] == 0)
d, _, _ = calc('ПЕРЕКЛЮЧ([Статус]; "принят"; 100; "отклонён"; -1; 0)')
ok('ПЕРЕКЛЮЧ со значением по умолчанию', d['X'].iloc[0] == 100 and d['X'].iloc[2] == -1)
d, _, _ = calc('ЕСЛИПУСТО([Км]; 999)')
ok('ЕСЛИПУСТО', d[d['Заказ'] == 1004].iloc[0]['X'] == 999)
d, t, _ = calc('ТЕКСТ([Дата отгрузки]; "ММ.ГГГГ")')
ok('ТЕКСТ формат месяца (для группировки по месяцам)', d['X'].iloc[0] == '05.2026' and t['X'] == 'text')
d, _, _ = calc('КВАРТАЛ([Дата отгрузки])')
ok('КВАРТАЛ', d['X'].iloc[0] == 2)
d, _, _ = calc('ДЕНЬНЕД([Дата отгрузки])')
ok('ДЕНЬНЕД: 12.05.2026 — вторник (2)', d['X'].iloc[0] == 2)
d, t, _ = calc('КОНМЕСЯЦА([Дата отгрузки])')
ok('КОНМЕСЯЦА -> 31.05, тип дата', d['X'].iloc[0] == pd.Timestamp(2026, 5, 31) and t['X'] == 'date')
d, _, _ = calc('ДАТАМЕС([Дата отгрузки]; 2)')
ok('ДАТАМЕС +2 месяца', d['X'].iloc[0] == pd.Timestamp(2026, 7, 12))
d, _, _ = calc('РАБДНИ(ДАТА(2026;6;1); ДАТА(2026;6;8))')
ok('РАБДНИ пн->пн = 5', d['X'].iloc[0] == 5)
d, _, _ = calc('ОСТАТ([Заказ]; 2)')
ok('ОСТАТ', d['X'].iloc[0] == 1 and d['X'].iloc[1] == 0)
d, _, _ = calc('ОКРУГЛВВЕРХ([Км]/1000; 0)')
ok('ОКРУГЛВВЕРХ', d['X'].iloc[0] == 2)
d, _, _ = calc('ИТОГ([Км])')
ok('ИТОГ по столбцу = 3217.5', abs(d['X'].iloc[0] - 3217.5) < 1e-9)
d, _, _ = calc('ОКРУГЛ(ДОЛЯ([Км])*100; 1)')
ok('ДОЛЯ от итога', abs(d['X'].iloc[0] - 37.3) < 0.05)
d, _, _ = calc('СУММАПО([Км]; [Менеджер])')
ok('СУММАПО менеджеру (оконная)', abs(d['X'].iloc[0] - 1210.5) < 1e-9 and abs(d['X'].iloc[4] - 2000) < 1e-9)
d, _, _ = calc('РАНГ([Км])')
ok('РАНГ: 2000 -> 1-е место', d[d['Заказ'] == 1005].iloc[0]['X'] == 1)
d, _, _ = calc('НАРАСТИТОГ(ЕСЛИПУСТО([Км]; 0))')
ok('НАРАСТИТОГ', abs(d['X'].iloc[-1] - 3217.5) < 1e-9)

# ── Фильтры v2 ───────────────────────────────────────────────────────────
rf1 = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Км', 'op': 'between', 'val': '10', 'val2': '2000'}],
    'groups': [], 'aggs': [{'col': 'Заказ', 'fn': 'count'}]})
ok('фильтр «между» по числу', rf1['out_df'].iloc[0]['Количество: Заказ'] == 3)
rf2 = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Дата отгрузки', 'op': 'between', 'val': '2026-06-01', 'val2': '2026-06-30'}],
    'groups': [], 'aggs': [{'col': 'Заказ', 'fn': 'count'}]})
ok('фильтр «между» по дате: июнь = 3', rf2['out_df'].iloc[0]['Количество: Заказ'] == 3)
rf3 = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Менеджер', 'op': 'in_list', 'val': 'Иванов; Сидоров'}],
    'groups': [], 'aggs': [{'col': 'Заказ', 'fn': 'count'}]})
ok('фильтр «в списке»', rf3['out_df'].iloc[0]['Количество: Заказ'] == 3)
rf4 = E.compute_report(src_df, src_types, {
    'filters': [{'col': 'Менеджер', 'op': 'starts', 'val': 'ив'}],
    'groups': [], 'aggs': [{'col': 'Заказ', 'fn': 'count'}]})
ok('фильтр «начинается с»', rf4['out_df'].iloc[0]['Количество: Заказ'] == 2)
# относительные даты — на синтетике вокруг сегодня
import datetime as _dt
tdy = pd.Timestamp.today().normalize()
rel = pd.DataFrame({'Д': [tdy, tdy - pd.Timedelta(days=3), tdy - pd.Timedelta(days=40)], 'V': [1, 1, 1]})
rel_t = {'Д': 'date', 'V': 'number'}
rr = E.compute_report(rel, rel_t, {'filters': [{'col': 'Д', 'op': 'last_days', 'val': '7'}],
                                   'groups': [], 'aggs': [{'col': 'V', 'fn': 'count'}]})
ok('«за последние 7 дней» = 2', rr['out_df'].iloc[0]['Количество: V'] == 2)
rr2 = E.compute_report(rel, rel_t, {'filters': [{'col': 'Д', 'op': 'this_year', 'val': ''}],
                                    'groups': [], 'aggs': [{'col': 'V', 'fn': 'count'}]})
ok('«текущий год» >= 2', rr2['out_df'].iloc[0]['Количество: V'] >= 2)

# ── Медиана и подсказки значений ─────────────────────────────────────────
rm = E.compute_report(src_df, src_types, {'filters': [], 'groups': [],
                                          'aggs': [{'col': 'Км', 'fn': 'median'}]})
ok('медиана Км = 605.25', abs(rm['out_df'].iloc[0]['Медиана: Км'] - 605.25) < 1e-9)
dv = E.distinct_values(src_df, 'Менеджер')
ok('подсказки значений: 3 менеджера по алфавиту', dv == ['Иванов', 'Петров', 'Сидоров'])
pv3 = E.preview_formula(*(st.table(f1)[0::2]), [], 'X', 'ЕСЛИ([Статус]="принят"; [Км]; 0)')
ok('предпросмотр v2: колонки и мини-таблица', pv3['cols'] == ['Статус', 'Км'] and len(pv3['rows']) == 5 and pv3['rows'][0][2] == 1200.5)
print(f'V2_OK — всего тестов: {N}')
