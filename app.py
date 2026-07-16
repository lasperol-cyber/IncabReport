# -*- coding: utf-8 -*-
"""Инкаб · Студия отчётов — Desktop. Точка входа.
Запуск для разработки:  python app.py   (флаг --debug открывает DevTools)
Сборка exe:             build.bat"""
import datetime as dt
import json
import os
import re
import sys
import traceback

import webview

# pywebview 6.x перенёс константы диалогов в webview.FileDialog — поддерживаем оба API
_FD = getattr(webview, 'FileDialog', None)
DLG_OPEN = getattr(webview, 'OPEN_DIALOG', getattr(_FD, 'OPEN', None))
DLG_SAVE = getattr(webview, 'SAVE_DIALOG', getattr(_FD, 'SAVE', None))
DLG_FOLDER = getattr(webview, 'FOLDER_DIALOG', getattr(_FD, 'FOLDER', None))

import engine as E
import exporter as X
import ai as AI

APP_NAME = 'Инкаб · Студия отчётов'
APP_VERSION = '2.7.2'

# Портативная схема: данные лежат рядом с exe (или с app.py при разработке)
if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(sys.executable)

else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

import logging
LOG_PATH = os.path.join(APP_DIR, 'app.log')
try:
    logging.basicConfig(filename=LOG_PATH, level=logging.INFO, encoding='utf-8',
                        format='%(asctime)s %(levelname)s %(message)s')
except Exception:
    logging.basicConfig(level=logging.INFO)
log = logging.getLogger('studio')
TPL_DIR = os.path.join(APP_DIR, 'templates')
SETTINGS_PATH = os.path.join(APP_DIR, 'settings.json')
os.makedirs(TPL_DIR, exist_ok=True)


def rpath(rel):
    """Путь к ресурсу и при разработке, и внутри PyInstaller-сборки."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def _safe_name(s):
    return re.sub(r'[\\/:*?"<>|]+', '_', str(s or '')).strip()[:80] or 'отчёт'


def guard(fn):
    """Любая ошибка API уходит в интерфейс как {'error': ...}, а не падение окна."""
    def wrap(self, *a, **kw):
        log.info('api %s', fn.__name__)
        try:
            return fn(self, *a, **kw)
        except Exception as e:
            traceback.print_exc()
            log.exception('api %s: ошибка', fn.__name__)
            return {'error': str(e)}
    wrap.__name__ = fn.__name__
    return wrap


class Api:
    def __init__(self):
        self._store = E.DataStore()
        self._window = None
        self._last = None          # {'rep':..., 'cfg':..., 'label':..., 'warnings':[...]}
        self._settings = self._load_settings()
        self._ai = None

    # ── настройки ─────────────────────────────────────────────────────────
    def _load_settings(self):
        s = {'ai': json.loads(json.dumps(AI.DEFAULT_SETTINGS)), 'batch_folder': ''}
        try:
            if os.path.isfile(SETTINGS_PATH):
                with open(SETTINGS_PATH, encoding='utf-8') as f:
                    saved = json.load(f)
                for k, v in saved.items():
                    if k in s and isinstance(s[k], dict) and isinstance(v, dict):
                        s[k].update(v)
                    else:
                        s[k] = v
        except Exception:
            pass
        return s

    @guard
    def get_settings(self):
        return self._settings

    @guard
    def save_settings(self, settings):
        self._settings.update(settings or {})
        with open(SETTINGS_PATH, 'w', encoding='utf-8') as f:
            json.dump(self._settings, f, ensure_ascii=False, indent=2)
        self._ai = None  # пересоздать клиента с новыми ключами
        return {'ok': True}

    def _ai_client(self):
        if self._ai is None:
            self._ai = AI.AIClient(self._settings.get('ai') or {})
        return self._ai

    # ── служебное ─────────────────────────────────────────────────────────
    @guard
    def app_info(self):
        return {'name': APP_NAME, 'version': APP_VERSION,
                'templates_dir': TPL_DIR, 'app_dir': APP_DIR}

    # ── файлы ─────────────────────────────────────────────────────────────
    @guard
    def pick_files(self):
        paths = self._window.create_file_dialog(
            DLG_OPEN, allow_multiple=True,
            file_types=('Таблицы Excel и CSV (*.xlsx;*.xls;*.csv)', 'Все файлы (*.*)'))
        added, errors = 0, []
        for p in paths or []:
            try:
                self._store.load_path(p)
                added += 1
            except Exception as e:
                errors.append(f'{os.path.basename(p)}: {e}')
        return {'added': added, 'errors': errors, 'files': self._store.meta()}

    @guard
    def files(self):
        return {'files': self._store.meta()}

    @guard
    def set_sheet(self, fid, sheet):
        self._store.set_sheet(fid, sheet)
        return {'files': self._store.meta()}

    @guard
    def set_header_row(self, fid, n):
        self._store.set_header_row(fid, n)
        return {'files': self._store.meta()}

    @guard
    def remove_file(self, fid):
        self._store.remove(fid)
        return {'files': self._store.meta()}

    @guard
    def preview(self, fid):
        df, cols, types = self._store.table(fid)
        return {'cols': [{'name': c, 'type': types[c]} for c in cols],
                'rows': E.df_records(df, cap=50), 'total': int(len(df))}

    @guard
    def columns(self, fid):
        _, cols, types = self._store.table(fid)
        return {'cols': [{'name': c, 'type': types[c]} for c in cols]}

    # ── источник и отчёт ──────────────────────────────────────────────────
    @guard
    def describe_source(self, source, computed):
        df, types, label, warnings = E.assemble(self._store, source, computed)
        return {'cols': [{'name': c, 'type': types.get(c, 'text')} for c in df.columns],
                'rows': int(len(df)), 'label': label, 'warnings': warnings}

    @guard
    def build(self, cfg):
        df, types, label, warnings = E.assemble(self._store, cfg.get('source'),
                                                cfg.get('computed'))
        rep = E.compute_report(df, types, cfg)
        self._last = {'rep': rep, 'cfg': cfg, 'label': label, 'warnings': warnings}
        out = rep['out_df']
        totals = rep.get('totals')
        return {
            'mode': rep['mode'],
            'out_cols': [{'name': c, 'type': rep['out_types'].get(c, 'text')}
                         for c in out.columns],
            'rows': E.df_records(out, cap=1000),
            'total_rows': int(len(out)),
            'src_count': rep['src_count'],
            'filtered_count': rep['filtered_count'],
            'totals': {k: E.cell_out(v) for k, v in totals.items()} if totals else None,
            'label': label,
            'warnings': warnings,
        }

    # ── экспорт ───────────────────────────────────────────────────────────
    def _save_dialog(self, suggested, ftypes):
        p = self._window.create_file_dialog(DLG_SAVE,
                                           save_filename=suggested, file_types=ftypes)
        if isinstance(p, (list, tuple)):
            p = p[0] if p else None
        return p

    @guard
    def export_excel(self, name, style=None):
        if not self._last:
            return {'error': 'Сначала постройте отчёт'}
        path = self._save_dialog(_safe_name(name) + '.xlsx', ('Excel (*.xlsx)',))
        if not path:
            return {'cancelled': True}
        X.write_report(path, name or 'Отчёт', self._last['rep'], self._last['cfg'],
                       self._last['label'], self._last['warnings'], style=style)
        return {'path': path}

    @guard
    def export_csv(self, name):
        if not self._last:
            return {'error': 'Сначала постройте отчёт'}
        path = self._save_dialog(_safe_name(name) + '.csv', ('CSV (*.csv)',))
        if not path:
            return {'cancelled': True}
        df = self._last['rep']['out_df'].copy()
        for c in df.columns:
            if self._last['rep']['out_types'].get(c) == 'date':
                df[c] = df[c].dt.strftime('%d.%m.%Y')
        df.to_csv(path, sep=';', index=False, encoding='utf-8-sig', decimal=',')
        return {'path': path}

    @guard
    def open_path(self, path):
        if path and os.path.exists(path):
            os.startfile(path)  # Windows
            return {'ok': True}
        return {'error': 'Путь не найден'}

    # ── шаблоны (JSON-файлы в папке templates рядом с exe) ────────────────
    @guard
    def templates_list(self):
        out = []
        for fn in sorted(os.listdir(TPL_DIR)):
            if not fn.lower().endswith('.json'):
                continue
            try:
                with open(os.path.join(TPL_DIR, fn), encoding='utf-8') as f:
                    t = json.load(f)
                if isinstance(t, dict) and t.get('name'):
                    t['_file'] = fn
                    out.append(t)
            except Exception:
                continue
        return {'templates': out}

    @guard
    def template_save(self, tpl):
        name = (tpl.get('name') or '').strip()
        if not name:
            return {'error': 'У шаблона должно быть название'}
        tpl.pop('_file', None)
        fn = _safe_name(name) + '.json'
        with open(os.path.join(TPL_DIR, fn), 'w', encoding='utf-8') as f:
            json.dump(tpl, f, ensure_ascii=False, indent=2)
        return self.templates_list()

    @guard
    def template_delete(self, file_name):
        p = os.path.join(TPL_DIR, os.path.basename(file_name))
        if os.path.isfile(p):
            os.remove(p)
        return self.templates_list()

    @guard
    def find_file_by_name(self, name):
        return {'file_id': self._store.find_by_name(name)}

    # ── пакетный режим: все шаблоны по папке с выгрузками ─────────────────
    @guard
    def batch_pick_folder(self):
        p = self._window.create_file_dialog(DLG_FOLDER)
        if isinstance(p, (list, tuple)):
            p = p[0] if p else None
        if p:
            self._settings['batch_folder'] = p
            self.save_settings({})
        return {'folder': p or self._settings.get('batch_folder') or ''}

    @guard
    def batch_run(self, folder):
        folder = folder or self._settings.get('batch_folder')
        if not folder or not os.path.isdir(folder):
            return {'error': 'Выберите папку с выгрузками'}
        tpls = self.templates_list().get('templates', [])
        if not tpls:
            return {'error': 'Нет сохранённых шаблонов (шаг 04)'}
        out_dir = os.path.join(folder, 'Отчёты')
        os.makedirs(out_dir, exist_ok=True)
        stamp = dt.datetime.now().strftime('%d.%m.%Y')
        log = []
        for t in tpls:
            src = t.get('source') or {}
            if src.get('mode') not in (None, 'single'):
                log.append({'tpl': t['name'], 'status': 'пропущен',
                            'note': 'объединение/связка/модель — соберите на шаге 02'})
                continue
            path = E.batch_match(folder, t)
            if not path:
                log.append({'tpl': t['name'], 'status': 'нет файла',
                            'note': src.get('fileName') or t.get('filePattern') or '—'})
                continue
            try:
                tmp = E.DataStore()
                fid = tmp.load_path(path)
                if src.get('sheet'):
                    tmp.set_sheet(fid, src['sheet'])
                if src.get('headerRow'):
                    tmp.set_header_row(fid, src['headerRow'])
                df, types, label, warns = E.assemble(
                    tmp, {'mode': 'single', 'file_id': fid}, t.get('computed'))
                rep = E.compute_report(df, types, t)
                out_path = os.path.join(out_dir, f'{_safe_name(t["name"])} {stamp}.xlsx')
                X.write_report(out_path, t['name'], rep, t, label, warns,
                               style=t.get('style'))
                log.append({'tpl': t['name'], 'status': 'готов',
                            'note': f'{os.path.basename(path)} → {rep["filtered_count"]} строк',
                            'path': out_path})
            except Exception as e:
                log.append({'tpl': t['name'], 'status': 'ошибка', 'note': str(e)})
        return {'log': log, 'out_dir': out_dir, 'folder': folder}

    @guard
    def drill(self, cfg, group_vals):
        """Детальные строки за выбранной ячейкой свода (drill-through)."""
        df, types, label, _ = E.assemble(self._store, cfg.get('source'), cfg.get('computed'))
        out, total = E.drill_rows(df, types, cfg, group_vals)
        return {'cols': [{'name': c, 'type': types.get(c, 'text')} for c in out.columns],
                'rows': E.df_records(out), 'total': total, 'label': label}

    @guard
    def distinct_values(self, source, computed, col):
        """Частые значения колонки — подсказки в фильтрах."""
        df, _, _, _ = E.assemble(self._store, source, computed)
        uniq = int(df[col].nunique()) if col in df.columns else 0
        return {'values': E.distinct_values(df, col), 'unique': uniq}

    @guard
    def validate_formula(self, source, computed_before, name, expr):
        """Живая проверка формулы: тип результата и первые значения на образце."""
        df, types, _, _ = E.assemble(self._store, source, None)
        return E.preview_formula(df, types, computed_before or [], name, expr)

    @guard
    def compare_files(self, fid_a, fid_b, key):
        """Сравнение прошлой и новой выгрузки по ключу."""
        return E.compare_files(self._store, fid_a, fid_b, key)

    @guard
    def ai_insights(self, diff):
        """Короткие выводы ИИ по результату сравнения выгрузок."""
        lines = [f"Сравнение «{diff.get('a')}» (было) и «{diff.get('b')}» (стало) по ключу «{diff.get('key')}».",
                 f"Строк было {diff.get('rows_a')}, стало {diff.get('rows_b')}, общих {diff.get('common')}.",
                 f"Новых ключей: {diff.get('added', {}).get('n')} (например: {', '.join(map(str, diff.get('added', {}).get('sample', [])[:5]))}).",
                 f"Исчезнувших: {diff.get('removed', {}).get('n')} (например: {', '.join(map(str, diff.get('removed', {}).get('sample', [])[:5]))})."]
        for c in diff.get('changed', [])[:10]:
            ex = '; '.join(f"{s['key']}: {s['old']} -> {s['new']}" for s in c.get('sample', [])[:3])
            lines.append(f"Колонка «{c['col']}»: изменений {c['n']}. Примеры: {ex}")
        gloss = self._settings.get('glossary', '')
        sys_msg = ('Ты — аналитик производственных данных завода «Инкаб». '
                   'По фактам сравнения двух выгрузок дай 3–6 коротких деловых выводов по-русски: '
                   'что важно заметить, где риски, что проверить. Только по переданным фактам, без выдумок.'
                   + ((' Словарь терминов: ' + gloss) if gloss else ''))
        answer = self._ai_client().chat([{'role': 'system', 'content': sys_msg},
                                         {'role': 'user', 'content': '\n'.join(lines)}],
                                        temperature=0.3)
        return {'answer': answer}

    # ── ИИ ────────────────────────────────────────────────────────────────
    @guard
    def ai_formula(self, text, source, computed_before):
        """ИИ пишет формулу по описанию словами — только известные колонки и функции."""
        df, types, _, _ = E.assemble(self._store, source, computed_before)
        cols_types = [(c, types.get(c, 'text')) for c in df.columns]
        raw = self._ai_client().chat(AI.formula_messages(text, cols_types,
                                     glossary=self._settings.get('glossary', '')), temperature=0.1)
        s = raw.strip()
        s = re.sub(r'^```[a-zA-Z]*\s*|\s*```$', '', s).strip()
        s = s.splitlines()[0].strip().strip('`').strip()
        if s.lower().startswith('формула:'):
            s = s.split(':', 1)[1].strip()
        return {'formula': s}

    def _validate_ai_cfg(self, cfg, known):
        cfg['groups'] = [g for g in (cfg.get('groups') or []) if g in known][:3]
        cfg['aggs'] = [a for a in (cfg.get('aggs') or [])
                       if isinstance(a, dict) and a.get('col') in known
                       and a.get('fn') in E.AGG_LABEL]
        cfg['filters'] = [f for f in (cfg.get('filters') or [])
                          if isinstance(f, dict) and f.get('col') in known]
        cfg['detailCols'] = [c for c in (cfg.get('detailCols') or []) if c in known]
        pv = cfg.get('pivot')
        cfg['pivot'] = pv if isinstance(pv, dict) and pv.get('col') in known else None
        return cfg

    @guard
    def ai_suggest(self, text, source, computed, prev_cfg=None):
        """Профиль данных в промте + самопроверка исполнением: если конфигурация
        падает или фильтры дают 0 строк — ИИ получает ошибку и исправляет себя."""
        df, types, label, _ = E.assemble(self._store, source, computed)
        cols_types = [(c, types.get(c, 'text')) for c in df.columns]
        known = {c for c, _ in cols_types}
        prof = E.profile(df, types)
        gloss = self._settings.get('glossary', '')
        today = dt.date.today().strftime('%d.%m.%Y')

        def ask(feedback=None):
            msgs = AI.config_messages(text, cols_types, today, profile_text=prof,
                                      glossary=gloss, prev_cfg=prev_cfg, feedback=feedback)
            raw = self._ai_client().chat(msgs, temperature=0.1)
            return self._validate_ai_cfg(AI.extract_json(raw), known)

        def try_run(cfg):
            try:
                rep = E.compute_report(df, types, cfg)
                if (cfg.get('filters') and rep['filtered_count'] == 0):
                    return 'фильтры отобрали 0 строк — значения не совпали с данными'
                return None
            except Exception as e:
                return f'ошибка построения: {e}'

        cfg = ask()
        problem = try_run(cfg)
        note = None
        if problem:
            import json as _json
            fb = problem + '. Неудачная конфигурация: ' + _json.dumps(cfg, ensure_ascii=False)
            cfg2 = ask(feedback=fb)
            if try_run(cfg2) is None:
                cfg, note = cfg2, 'ИИ исправил конфигурацию со второй попытки (первая: ' + problem + ')'
            else:
                note = 'Внимание: ' + problem + ' — проверьте фильтры на шаге 02'
        return {'config': cfg, 'note': note}

    @guard
    def ai_ask(self, question):
        if not self._last:
            return {'error': 'Сначала постройте отчёт — вопросы задаются по его данным'}
        rep = self._last['rep']
        df = rep['out_df'].head(200).copy()
        for c in df.columns:
            if rep['out_types'].get(c) == 'date':
                df[c] = df[c].dt.strftime('%d.%m.%Y')
        csv_text = df.to_csv(sep=';', index=False)
        totals = rep.get('totals') or {}
        totals_text = '; '.join(f'{k} = {E.cell_out(v) if not isinstance(E.cell_out(v), dict) else E.cell_out(v)["d"]}'
                                for k, v in totals.items())
        msgs = AI.ask_messages(question, self._last['cfg'].get('repName'),
                               self._last['label'], csv_text, totals_text,
                               glossary=self._settings.get('glossary', ''))
        return {'answer': self._ai_client().chat(msgs, temperature=0.3)}


def run_batch_cli(folder):
    """Headless-режим для Планировщика заданий: ReportStudio.exe --batch "D:\\Выгрузки"."""
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    api = Api()
    res = api.batch_run(folder)
    if isinstance(res, dict) and res.get('error'):
        print('Ошибка:', res['error'])
        return 1
    for l in res.get('log', []):
        print(f"[{l['status']}] {l['tpl']} — {l.get('note', '')}")
    print('Отчёты в папке:', res.get('out_dir', ''))
    return 0


def main():
    if '--batch' in sys.argv:
        i = sys.argv.index('--batch')
        folder = sys.argv[i + 1] if len(sys.argv) > i + 1 else None
        sys.exit(run_batch_cli(folder))
    try:
        import pandas as _pd
        log.info('=== старт v%s · python %s · pywebview %s · pandas %s',
                 APP_VERSION, sys.version.split()[0],
                 getattr(webview, '__version__', '?'), _pd.__version__)
    except Exception:
        pass
    api = Api()
    window = webview.create_window(
        APP_NAME, url=rpath(os.path.join('ui', 'index.html')), js_api=api,
        width=1400, height=880, min_size=(1120, 700), text_select=True)
    api._window = window
    log.info('окно создано, запускаю цикл GUI')
    try:
        webview.start(debug='--debug' in sys.argv)
        log.info('GUI завершён штатно')
    except Exception:
        log.exception('GUI упал')
        raise


if __name__ == '__main__':
    main()
