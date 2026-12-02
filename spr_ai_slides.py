"""Слайды ИИ-упражнений (формат отчета эталон, 16.10.2026): один слайд на упражнение.

Слева — оранжевая панель на всю высоту: метка «ИИ-упражнение · модуль N из 10», связь с тестом,
«Как устроено ИИ-упражнение», «Что проверяет это упражнение», «Термины», «Хороший ответ».
Справа — заголовок «Инструмент: упражнение k из n», подзаголовок-вывод, тема и число диалогов,
таблица «Вопрос ИИ → Анализ ответов участников» (одна или несколько строк), блок «Что это значит», сноска.

Данные упражнения (texts.json → ai_exercises[]):
  {"tool": "Делегирование", "k": 1, "n": 4, "module": 2,
   "test_note": "В тесте это один из трех самых слабых инструментов группы (68%)",
   "how": "Участник обсуждает с ИИ свою текущую рабочую ситуацию: ...",
   "checks": "Подготовку к делегированию: ...",
   "terms": [["Полномочия", "решения, которые ..."], ...],
   "good": "задача выбрана осознанно, ...",
   "sub": "вывод одной строкой",
   "head": "Подготовка к делегированию", "dialogs": 6,
   "col_q": "Вопрос ИИ" | "Пример вопроса ИИ",
   "rows": [{"q": "текст вопроса ИИ",
             "a": ["вводная фраза", {"h": "Подгруппа:"}, {"quote": "цитата", "who": "Фамилия И. О."},
                   {"lead": "Конкретная:", "quote": "цитата", "who": "Фамилия И. О."}, ...]}],
   "meaning": "Что это значит: ..."}
"""
from spr_common import *  # noqa

PANEL, ROWF, MEANF = F_OR, F_BL, F_ORM
XR, WR = 10.1, 18.3                 # правая колонка
QW = 6.2                            # колонка «Вопрос ИИ»
AX = XR + QW + 0.25
AW = 11.65
BOTTOM = 18.5                       # нижняя граница содержимого (ниже — сноска)


def _panel_paras(D):
    P = [P_(f'ИИ-упражнение · модуль {D["module"]} из 10'.upper(), 12, True, ORANGE)]
    if D.get('test_note'):
        P.append(P_(D['test_note'], 12, False, INK, 3))
    P.append(P_('Как устроено ИИ-упражнение', 14, True, INK, 6))
    P.append(P_(D.get('how') or 'Участник обсуждает с ИИ свою текущую рабочую ситуацию: ИИ задает вопросы по одному '
                'и комментирует ответы. Мы прочитали все диалоги группы.', 12, False, INK, 3))
    P.append(P_('Что проверяет это упражнение', 14, True, INK, 6))
    P.append(P_(D['checks'], 12, False, INK, 3))
    if D.get('terms'):
        P.append(([('Термины', 12, False, INK)], 9))
        for t, d in D['terms']:
            P.append(([(t + ' — ', 12, True, INK), (d, 12, False, INK)], 5))
    if D.get('good'):
        P.append(([('Хороший ответ: ', 12, True, ORANGE), (D['good'], 12, False, INK)], 5))
    return P


def _answer_paras(items):
    P = []
    for i, it in enumerate(items):
        if isinstance(it, str):
            P.append(([(it, 12, False, INK)], 0 if i == 0 else 3))
        elif 'h' in it:
            P.append(([(it['h'], 12, True, INK)], 7))
        elif 'quote' in it:
            q = it['quote']
            if not q.startswith('«'):
                q = '«' + q + '»'
            runs = [(q, 12, False, INK)]
            if it.get('lead'):
                runs.insert(0, (it['lead'] + ' ', 12, True, INK))
            if it.get('who'):
                runs.append((' — ' + it['who'], 12, False, INK2))
            P.append((runs, 3))
    return P


def build(sl, D, foot_text):
    """sl — копия слайда ai_ex из шаблона. Перестраивает его по данным D. Возвращает список предупреждений."""
    warn = []
    keep = {'panel', 'title', 'sub', 'page', 'foot'}
    for s_ in list(sl.shapes):
        if s_.name not in keep:
            rm(s_)
    g = lambda n: get(sl, n)
    place(g('panel'), 0, 0, 9.4, 21.0)
    paras = _panel_paras(D)
    hp = text_height(paras, 7.9)
    if hp > 19.4:
        warn.append(f'ИИ «{D["tool"]} {D["k"]}»: левая панель {hp:.1f} см > 19,4 — сократить термины')
    tb(sl, 0.9, 1.0, 7.9, 19.4, paras, name='panel_text')

    title = f'{D["tool"]}: упражнение {D["k"]} из {D["n"]}'
    set_text(g('title'), title); place(g('title'), XR, 0.8, WR, 1.3)
    set_text(g('sub'), D['sub']); run_size(g('sub'), 16); run_color(g('sub'), INK, bold=False)
    hs = text_height([P_(D['sub'], 16)], WR)
    place(g('sub'), XR, 2.2, WR, hs + 0.05)
    y = 2.2 + hs + 0.45
    tb(sl, XR, y, WR, 0.6, [([(D['head'] + ' ', 14, True, INK), ('· ' + f'{D["dialogs"]} ' + plural(D['dialogs'], 'диалог', 'диалога', 'диалогов'), 14, True, INK)], 0)],
       name='group_head')
    y += 0.84
    tb(sl, XR + 0.2, y, QW, 0.5, [P_(D.get('col_q', 'Вопрос ИИ'), 12, True, INK2)], name='col_q')
    tb(sl, AX, y, AW, 0.5, [P_('Анализ ответов участников', 12, True, INK2)], name='col_a')
    y += 0.7
    meaning = [P_('Что это значит', 16, True, INK), P_(D['meaning'], 12, False, INK, 7)]
    hm = text_height(meaning, WR - 0.6) + 0.5
    rows = D['rows']
    hrows = []
    for r in rows:
        hq = text_height([P_(r['q'], 12, True)], QW)
        ha = text_height(_answer_paras(r['a']), AW)
        hrows.append(max(hq, ha) + 0.3)
    need = sum(hrows) + 0.12 * (len(rows) - 1) + 0.42 + hm
    avail = BOTTOM - y
    if need > avail:
        warn.append(f'ИИ «{D["tool"]} {D["k"]}»: текст на {need - avail:.1f} см больше места — сократить цитаты')
    # строки тянутся, чтобы блок «Что это значит» стоял у нижнего края (как в эталоне)
    extra = max(0.0, avail - need)
    stretch = extra if len(rows) == 1 else extra * 0.5
    for i, (r, h) in enumerate(zip(rows, hrows)):
        h = h + stretch / len(rows)
        box(sl, XR, y, WR, h, ROWF, name=f'row{i + 1}_box')
        tb(sl, XR + 0.2, y + 0.1, QW, h - 0.15, [P_(r['q'], 12, True)], name=f'row{i + 1}_q')
        tb(sl, AX, y + 0.1, AW, h - 0.15, _answer_paras(r['a']), name=f'row{i + 1}_a')
        y += h + 0.12
    y += 0.3
    if len(rows) > 1:
        y = max(y, BOTTOM - hm)
    box(sl, XR, y, WR, hm, MEANF, name='meaning_box')
    tb(sl, XR + 0.3, y + 0.2, WR - 0.6, hm - 0.3, meaning, name='meaning')
    f = g('foot'); set_text(f, foot_text); place(f, XR, 19.1, 16.7, 1.1)
    # порядок: панель — вниз
    tree = sl.shapes._spTree
    pe = g('panel')._element; tree.remove(pe); tree.insert(2, pe)
    return warn


def plural(n, one, few, many):
    n = abs(n) % 100
    if 11 <= n <= 14:
        return many
    n %= 10
    return one if n == 1 else (few if 2 <= n <= 4 else many)
