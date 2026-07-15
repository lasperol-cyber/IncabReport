# -*- coding: utf-8 -*-
"""ИИ-модуль: провайдеры (GigaChat / DeepSeek / OpenAI / свой) и промты.
GigaChat: OAuth2-обмен ключа на токен, кэш ~25 мин, verify=False по умолчанию
(сертификаты Минцифры). Ключи нигде не логируются."""
import json
import re
import time
import uuid

import requests

DEFAULT_SETTINGS = {
    'provider': 'gigachat',
    'gigachat': {'auth_key': '', 'scope': 'GIGACHAT_API_PERS',
                 'model': 'GigaChat', 'verify_tls': False},
    'deepseek': {'api_key': '', 'model': 'deepseek-chat'},
    'openai':   {'api_key': '', 'model': 'gpt-4o-mini'},
    'custom':   {'base_url': '', 'api_key': '', 'model': ''},
}

GIGA_OAUTH = 'https://ngw.devices.sberbank.ru:9443/api/v2/oauth'
GIGA_BASE = 'https://gigachat.devices.sberbank.ru/api/v1'
DEEPSEEK_BASE = 'https://api.deepseek.com/v1'
OPENAI_BASE = 'https://api.openai.com/v1'


class AIError(RuntimeError):
    pass


class AIClient:
    def __init__(self, settings):
        self.s = settings or {}
        self._tok = None
        self._tok_exp = 0.0

    # ── GigaChat: обмен ключа авторизации на access_token ────────────────
    def _giga_token(self):
        g = self.s.get('gigachat', {})
        key = (g.get('auth_key') or '').strip()
        if not key:
            raise AIError('Не задан ключ авторизации GigaChat (Настройки → ИИ)')
        if self._tok and time.time() < self._tok_exp:
            return self._tok
        try:
            r = requests.post(
                GIGA_OAUTH,
                headers={'Authorization': 'Basic ' + key,
                         'RqUID': str(uuid.uuid4()),
                         'Content-Type': 'application/x-www-form-urlencoded',
                         'Accept': 'application/json'},
                data={'scope': g.get('scope') or 'GIGACHAT_API_PERS'},
                verify=bool(g.get('verify_tls', False)),
                timeout=30)
        except requests.RequestException as e:
            raise AIError(f'GigaChat OAuth недоступен: {e}')
        if r.status_code != 200:
            raise AIError(f'GigaChat OAuth: HTTP {r.status_code} — проверьте ключ и scope')
        self._tok = r.json().get('access_token')
        self._tok_exp = time.time() + 25 * 60  # токен живёт 30 мин, кэшируем 25
        return self._tok

    def _route(self):
        p = self.s.get('provider', 'gigachat')
        if p == 'gigachat':
            g = self.s.get('gigachat', {})
            return (GIGA_BASE + '/chat/completions',
                    {'Authorization': 'Bearer ' + self._giga_token()},
                    g.get('model') or 'GigaChat', bool(g.get('verify_tls', False)))
        if p == 'deepseek':
            d = self.s.get('deepseek', {})
            if not d.get('api_key'):
                raise AIError('Не задан API-ключ DeepSeek (Настройки → ИИ)')
            return (DEEPSEEK_BASE + '/chat/completions',
                    {'Authorization': 'Bearer ' + d['api_key']},
                    d.get('model') or 'deepseek-chat', True)
        if p == 'openai':
            o = self.s.get('openai', {})
            if not o.get('api_key'):
                raise AIError('Не задан API-ключ OpenAI (Настройки → ИИ)')
            return (OPENAI_BASE + '/chat/completions',
                    {'Authorization': 'Bearer ' + o['api_key']},
                    o.get('model') or 'gpt-4o-mini', True)
        c = self.s.get('custom', {})
        if not c.get('base_url'):
            raise AIError('Не задан адрес совместимого API (Настройки → ИИ)')
        h = {'Authorization': 'Bearer ' + c['api_key']} if c.get('api_key') else {}
        return (c['base_url'].rstrip('/') + '/chat/completions', h,
                c.get('model') or 'model', True)

    def chat(self, messages, temperature=0.2, max_tokens=1500):
        url, headers, model, verify = self._route()
        headers = dict(headers)
        headers['Content-Type'] = 'application/json'
        body = {'model': model, 'messages': messages,
                'temperature': temperature, 'max_tokens': max_tokens}
        try:
            r = requests.post(url, headers=headers, json=body, verify=verify, timeout=120)
        except requests.RequestException as e:
            raise AIError(f'Запрос к ИИ не прошёл: {e}')
        if r.status_code != 200:
            raise AIError(f'ИИ вернул HTTP {r.status_code}: {r.text[:300]}')
        try:
            return r.json()['choices'][0]['message']['content']
        except (KeyError, IndexError, ValueError):
            raise AIError('Неожиданный формат ответа ИИ')


# ── Разбор JSON из ответа модели ──────────────────────────────────────────
_FENCE_RX = re.compile(r'```(?:json)?\s*([\s\S]*?)```', re.IGNORECASE)


def extract_json(text):
    """Достаёт JSON-объект из ответа: снимает ```-ограждения, берёт от '{' до '}'."""
    if not text:
        raise AIError('Пустой ответ ИИ')
    m = _FENCE_RX.search(text)
    if m:
        text = m.group(1)
    a, b = text.find('{'), text.rfind('}')
    if a < 0 or b <= a:
        raise AIError('В ответе ИИ нет JSON')
    return json.loads(text[a:b + 1])


# ── Промты ────────────────────────────────────────────────────────────────
CONFIG_SCHEMA = '''{
  "filters":   [{"col": "<колонка>", "op": "<оператор>", "val": "<значение>"}],
  "groups":    ["<колонка>", "... до 3"],
  "aggs":      [{"col": "<колонка>", "fn": "count|sum|avg|min|max|distinct"}],
  "detailCols": ["<колонки детального режима, только если groups и aggs пусты>"],
  "pivot":     {"col": "<колонка для свода строки×колонки или null>"},
  "sort":      {"field": "<колонка или метка вида 'Сумма: X'>", "dir": "asc|desc"},
  "chart":     {"type": "bar|hbar|line|pie", "metric": "<метка вида 'Сумма: X'>"},
  "repName":   "<короткое название отчёта>"
}'''

OPS_HELP = ('текст: contains, ncontains, eq, neq, starts, in_list (значения через ;), empty, nempty; '
            'число: eq, neq, gt, gte, lt, lte, between (val и val2), empty, nempty; '
            'дата: on, after, before, between (val и val2 в формате ГГГГ-ММ-ДД), '
            'last_days (val=N), this_month, last_month, this_year, empty, nempty')


FORMULA_HELP = (
    'Логика: ЕСЛИ(усл;да;нет), И(...), ИЛИ(...), НЕ(x), ПУСТО(x), НЕПУСТО(x), '
    'ЕСЛИПУСТО(x;замена), ПЕРЕКЛЮЧ(x;знач;рез;...;иначе). '
    'Даты: СЕГОДНЯ(), ДАТА(г;м;д), ДАТАЗНАЧ(текст), ДНЕЙ(позже;раньше), РАБДНИ(нач;кон), '
    'ДАТАМЕС(дата;мес), КОНМЕСЯЦА, НАЧМЕСЯЦА, ГОД, МЕСЯЦ, ДЕНЬ, КВАРТАЛ, ДЕНЬНЕД, НОМНЕДЕЛИ. '
    'Числа: ОКРУГЛ(x;зн), ОКРУГЛВВЕРХ, ОКРУГЛВНИЗ, ЦЕЛОЕ, ОСТАТ, АБС, ЗНАК, КОРЕНЬ, '
    'СТЕПЕНЬ, МИН(a;b), МАКС(a;b), ЧИСЛО(текст). '
    'Текст: СЦЕПИТЬ, ДЛСТР, ЛЕВСИМВ, ПРАВСИМВ, ПСТР, СЖПРОБЕЛЫ, ПРОПИСН, СТРОЧН, '
    'ПОДСТАВИТЬ, НАЙТИ, СОДЕРЖИТ, НАЧИНАЕТСЯ, ЗАКАНЧИВАЕТСЯ, ТЕКСТ(дата;"ММ.ГГГГ"). '
    'Итоги: ИТОГ(x), СРЗНАЧВСЕГО(x), ДОЛЯ(x), НАРАСТИТОГ(x), РАНГ(x), '
    'СУММАПО(x;ключ), СРЗНАЧПО, КОЛПО, МИНПО, МАКСПО, ДОЛЯПО(x;ключ), '
    'СУММЕСЛИ(x;усл), СЧЁТЕСЛИ(усл), СРЗНАЧЕСЛИ(x;усл).')


def formula_messages(user_text, cols_types, glossary=''):
    cols = '\n'.join(f'- [{c}] ({t})' for c, t in cols_types)
    sys_msg = (
        'Ты пишешь формулы для «Инкаб · Студия отчётов». Синтаксис как в русском Excel: '
        'колонки в [квадратных скобках], аргументы через точку с запятой «;», '
        'десятичная запятая, текст в кавычках, сравнения = <> > >= < <=. '
        'Доступны ТОЛЬКО эти функции: ' + FORMULA_HELP + '\n'
        f'Колонки источника:\n{cols}\n'
        'Используй только перечисленные колонки и функции. '
        'Ответь ТОЛЬКО формулой одной строкой, без пояснений, кавычек вокруг и markdown.')
    if glossary:
        sys_msg += ' Словарь терминов предприятия: ' + glossary
    return [{'role': 'system', 'content': sys_msg},
            {'role': 'user', 'content': user_text}]


def config_messages(user_text, cols_types, today, profile_text='', glossary='',
                    prev_cfg=None, feedback=None):
    cols = profile_text or '\n'.join(f'- {c} ({t})' for c, t in cols_types)
    sys_msg = (
        'Ты — конструктор отчётов в приложении «Инкаб · Студия отчётов». '
        'По описанию пользователя составь конфигурацию отчёта.\n'
        f'Сегодня: {today}.\n'
        f'Профиль данных источника (реальные значения и статистика):\n{cols}\n\n')
    if glossary:
        sys_msg += f'Словарь терминов предприятия (важно учитывать):\n{glossary}\n\n'
    sys_msg += (
        f'Операторы фильтров: {OPS_HELP}\n'
        'Метки показателей строятся как «Сумма: Колонка», «Количество: Колонка», '
        '«Среднее: Колонка», «Минимум: …», «Максимум: …», «Уникальных: …».\n'
        'Используй ТОЛЬКО перечисленные колонки, ничего не выдумывай. '
        'Значения фильтров сверяй с частыми значениями из профиля — бери точные строки оттуда. '
        'Если просят период — задай фильтры по дате. '
        'Если просят таблицу вида «строки × колонки» (например, менеджеры по месяцам '
        'или статусам) — заполни pivot.col, оставив groups для строк. '
        'Ответь ТОЛЬКО одним JSON-объектом без пояснений и без markdown по схеме:\n'
        + CONFIG_SCHEMA)
    user = user_text
    if prev_cfg:
        user = ('Текущая конфигурация отчёта:\n' + json.dumps(prev_cfg, ensure_ascii=False) +
                '\n\nПользователь просит изменить её так: ' + user_text +
                '\nВерни ПОЛНУЮ обновлённую конфигурацию (JSON), сохранив то, что менять не просили.')
    if feedback:
        user += ('\n\nПредыдущая попытка оказалась неудачной: ' + feedback +
                 '\nИсправь конфигурацию с учётом профиля данных.')
    return [{'role': 'system', 'content': sys_msg},
            {'role': 'user', 'content': user}]


def ask_messages(question, report_name, src_label, csv_text, totals_text, glossary=''):
    sys_msg = (
        'Ты — аналитик производственных данных завода «Инкаб». '
        'Отвечай кратко, по-русски, только на основе переданных данных отчёта. '
        'Если данных недостаточно — так и скажи. Числа приводи с разделением разрядов.')
    if glossary:
        sys_msg += ' Словарь терминов предприятия: ' + glossary
    user = (f'Отчёт: {report_name or "без названия"}\nИсточник: {src_label}\n'
            f'Итоги: {totals_text or "—"}\n\nДанные (CSV, до 200 строк):\n{csv_text}\n\n'
            f'Вопрос: {question}')
    return [{'role': 'system', 'content': sys_msg},
            {'role': 'user', 'content': user}]
