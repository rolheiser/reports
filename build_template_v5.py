#!/usr/bin/env python3
"""
Сборка мастер-шаблона «Шаблон отчета СПР v5.pptx» из финального отчета для клиента (Google Slides → PPTX).

  python3 build_template_v5.py admix.pptx "Шаблон отчета СПР v5.pptx"

Что переносится из эталона (решения 15–16.10.2026):
  * прямые углы вместо скруглений;
  * логика заголовка: заголовок — о чем слайд, подзаголовок 16 pt — вывод, база и методика — серой сноской внизу;
    исключения с выводом в заголовке: участники, статус, NPS, финальный тест;
  * раздел ИИ: слайд «Практика с ИИ и тренажерами» с левой панелью и по слайду на каждое разобранное ИИ-упражнение
    (левая панель «как устроено / что проверяет / термины / хороший ответ», справа «Вопрос ИИ → Анализ ответов участников»,
    внизу «Что это значит»);
  * трудности с блоком «Рекомендации», отзывы карточками, рекомендации «Ситуация: что показали данные / Решение: что сделать и
    кто действует», матрица участники × инструменты с рамками пар «тест · сам.», кейсы теста, вопросы самооценки, глоссарий;
  * разделы: 1 О проекте, 2 Прохождение, 3 Результаты обучения, 4 Практика, 5 Выводы и приложения.

Что делает скрипт: дает слайдам ключи (имя слайда), фигурам — имена слотов, убирает данные клиента
(имена, цитаты, название компании, тексты выводов и рекомендаций), оставляет одну копию слайда ИИ-упражнения,
добавляет на слайд статуса строки и блоки «в процессе» / «не приступили». Числа на слайдах — пример.
"""
import argparse
import copy
import json

from pptx import Presentation

from spr_common import *  # noqa

# ---------------------------------------------------------------- ключи слайдов (номер в отчете эталон → ключ)
KEYS = {1: 'title', 2: 'main', 3: 'sec_about', 4: 'passport', 5: 'people', 6: 'program', 7: 'measure',
        8: 'sec_progress', 9: 'status', 10: 'funnel', 11: 'pace', 12: 'time', 13: 'sec_results', 14: 'results',
        15: 'nps', 16: 'test', 17: 'test_tools', 18: 'self', 19: 'zones', 20: 'sec_practice', 21: 'practice',
        22: 'ai_ex', 29: 'barriers', 30: 'voices', 31: 'sec_conclusions', 32: 'recs', 33: 'matrix', 34: 'hard',
        35: 'selfq', 36: 'selfq', 37: 'glossary', 38: 'contacts'}
DROP = [23, 24, 25, 26, 27, 28]          # остальные ИИ-упражнения эталона: в шаблоне остается одна копия

# ---------------------------------------------------------------- слоты: id фигуры в отчете эталон → имя слота
HEAD = {'title': None, 'sub': None, 'foot': None}
SLOTS = {
    1: {148: 'course_title', 151: 'report_type', 152: 'snapshot_date'},
    2: {157: 'title', 158: 'sub', 161: 'A04_value', 162: 'A04_label', 163: 'A04_base', 165: 'F03_value', 166: 'F03_label',
        167: 'F03_base', 169: 'I02_value', 170: 'I02_label', 171: 'I02_base', 173: 'G02_value', 174: 'G02_label',
        175: 'G02_base', 178: 'finding1_section', 179: 'finding1_text', 181: 'finding2_section', 182: 'finding2_text',
        184: 'finding3_section', 185: 'finding3_text', 188: 'action1', 189: 'action2', 190: 'action3', 191: 'foot'},
    3: {197: 'section_title', 198: 'section_sub', 199: 'section_no'},
    4: {206: 'program_about', 217: 'goal', 218: 'A01_value', 225: 'audience', 220: 'duration', 222: 'project_dates',
        223: 'format', 227: 'title', 228: 'sub', 229: 'foot'},
    5: {234: 'title', 235: 'base_line', 238: 'A01_value', 239: 'A01_label', 241: 'audience', 243: 'people_note',
        244: 'people_table', 240: 'h_who', 242: 'h_read'},
    6: {249: 'title', 250: 'sub'},
    7: {311: 'title', 312: 'sub', 318: 'src1_slides', 323: 'src2_slides', 328: 'src3_slides', 333: 'src4_slides',
        338: 'src5_slides', 343: 'src6_slides', 344: 'foot'},
    8: {350: 'section_title', 351: 'section_sub', 352: 'section_no'},
    9: {368: 'title', 369: 'base_line', 360: 'item1_dot', 361: 'item1_value', 362: 'item1_label', 363: 'item2_dot',
        364: 'item2_value', 365: 'item2_label', 359: 'item3_dot', 366: 'item3_value', 367: 'item3_label', 358: 'item_line',
        371: 'so_what_box', 373: 'so_what', 374: 'block_A01', 375: 'block_A01_value', 376: 'block_A01_label',
        377: 'block_done', 378: 'block_done_value', 379: 'block_done_label'},
    10: {384: 'title', 385: 'sub', 450: 'B03_value', 451: 'B03_label', 452: 'A04_value', 453: 'A04_label', 455: 'so_what',
         456: 'foot'},
    11: {461: 'title', 462: 'sub', 465: 'A04_value', 466: 'A04_label', 467: 'C02_block', 468: 'C03_block', 469: 'C04_block',
         470: 'so_what_box', 471: 'so_what_head', 472: 'so_what', 474: 'chart_title', 475: 'chart_pace', 476: 'chart_footnote', 477: 'foot'},
    12: {482: 'title', 483: 'sub', 486: 'so_what_head', 487: 'so_what', 489: 'D01_value', 490: 'D01_label', 491: 'D01_iqr',
         493: 'T01_line', 495: 'D02_value', 496: 'D02_label', 497: 'D02_sub', 499: 'D03_value', 500: 'D03_label',
         501: 'D03_sub', 504: 'K08_value', 505: 'K08_label', 506: 'K08_sub', 502: 'foot'},
    13: {512: 'section_title', 513: 'section_sub', 514: 'section_no'},
    14: {520: 'title', 521: 'sub', 523: 'results_table', 524: 'foot'},
    15: {529: 'title', 530: 'base_line', 534: 'chart_nps', 536: 'G03_pro_pct', 539: 'G03_pro_bar', 538: 'G03_pro_track',
         541: 'G03_pas_pct', 544: 'G03_pas_bar', 543: 'G03_pas_track', 546: 'G03_det_pct', 549: 'G03_det_bar',
         548: 'G03_det_track', 554: 'chart_nps_dist', 556: 'scale_row1', 560: 'scale_row2', 565: 'scale_row3',
         569: 'scale_row4', 564: 'scale_mark', 574: 'so_what', 575: 'foot'},
    16: {580: 'title', 581: 'base_line', 585: 'chart_gauge', 607: 'gauge_value', 588: 'so_what', 593: 'F04_ge80_value',
         597: 'F04_40_79_value', 601: 'F04_lt40_value', 603: 'foot'},
    17: {612: 'title', 613: 'sub', 659: 'S04_strong', 661: 'S04_weak', 663: 'so_what', 664: 'foot'},
    18: {669: 'title', 670: 'sub', 715: 'T23_value', 716: 'T23_label', 718: 'self_method', 720: 'so_what', 721: 'foot'},
    19: {726: 'title', 727: 'sub', 732: 'col_name', 733: 'col_test', 734: 'col_self', 735: 'col_diff', 736: 'legend',
         737: 'weak3', 731: 'foot'},
    20: {743: 'section_title', 744: 'section_sub', 745: 'section_no'},
    21: {751: 'title', 752: 'sub', 754: 'panel', 756: 'ai_mech', 757: 'game_mech', 758: 'K06_note', 824: 'foot'},
    22: {829: 'panel', 830: 'title', 831: 'sub', 833: 'panel_text', 836: 'group_head', 834: 'col_q', 835: 'col_a',
         838: 'row1_box', 839: 'row1_q', 840: 'row1_a', 841: 'meaning_box', 842: 'meaning', 837: 'foot'},
    29: {964: 'title', 965: 'sub', 967: 'h_name', 968: 'h_q24', 969: 'h_ai', 970: 'h_total', 971: 'h_quote',
         972: 'row1_box', 973: 'row1_name', 974: 'row1_q24', 975: 'row1_ai', 976: 'row1_total', 977: 'row1_quote',
         978: 'row2_box', 979: 'row2_name', 980: 'row2_q24', 981: 'row2_ai', 982: 'row2_total', 983: 'row2_quote',
         984: 'row3_box', 985: 'row3_name', 986: 'row3_q24', 988: 'row3_ai', 989: 'row3_total', 990: 'row3_quote',
         991: 'recs_box', 992: 'recs_head', 993: 'recs_text', 987: 'note', 994: 'foot'},
    30: {999: 'title', 1000: 'sub', 1002: 'voice1_box', 1003: 'voice1_label', 1004: 'voice1_quote', 1005: 'voice1_sub',
         1021: 'voice1_count', 1006: 'voice2_box', 1007: 'voice2_label', 1008: 'voice2_quote', 1009: 'voice2_sub',
         1022: 'voice2_count', 1010: 'voice3_box', 1011: 'voice3_label', 1012: 'voice3_quote', 1013: 'voice3_sub',
         1023: 'voice3_count', 1014: 'voice4_box', 1015: 'voice4_label', 1016: 'voice4_quote', 1017: 'voice4_sub',
         1024: 'voice4_count', 1018: 'so_what_box', 1020: 'so_what', 1025: 'foot'},
    31: {1031: 'section_title', 1032: 'section_sub', 1033: 'section_no'},
    32: {1039: 'title', 1040: 'sub', 1044: 'h_situation', 1043: 'h_solution', 1065: 'foot',
         1042: 'rec1_lbox', 1045: 'rec1_rbox', 1046: 'rec1_theme', 1047: 'rec1_ref', 1048: 'rec1_why', 1049: 'rec1_title',
         1050: 'rec1_body',
         1051: 'rec2_lbox', 1052: 'rec2_rbox', 1053: 'rec2_theme', 1054: 'rec2_ref', 1055: 'rec2_why', 1056: 'rec2_title',
         1057: 'rec2_body',
         1058: 'rec3_lbox', 1059: 'rec3_rbox', 1062: 'rec3_theme', 1060: 'rec3_ref', 1061: 'rec3_why', 1063: 'rec3_title',
         1064: 'rec3_body'},
    33: {1070: 'title', 1071: 'sub', 1081: 'matrix_table', 1073: 'legend', 1080: 'foot'},
    34: {1086: 'title', 1087: 'sub', 1090: 'hard_head', 1091: 'hard1_topic', 1092: 'hard1_value', 1093: 'hard2_topic',
         1094: 'hard2_value', 1095: 'hard3_topic', 1096: 'hard3_value', 1098: 'easy_head', 1099: 'easy1_topic',
         1100: 'easy1_value', 1101: 'easy2_topic', 1102: 'easy2_value', 1103: 'easy3_topic', 1104: 'easy3_value',
         1107: 'so_what', 1108: 'foot'},
    35: {1113: 'title', 1114: 'sub', 1116: 'selfq_table', 1117: 'foot'},
    36: {1122: 'title', 1123: 'sub', 1125: 'selfq_table', 1126: 'foot'},
    37: {1131: 'title', 1132: 'sub'},
}
# повторяющиеся строки: (слайд, id первой фигуры, шаг, число строк, имена полей)
ROWS = {
    10: (389, 5, 12, ['num', 'name', 'value', 'track', 'bar'], 'step'),
    17: (617, 4, 10, ['name', 'track', 'bar', 'value'], 'row'),
    18: (674, 4, 10, ['name', 'track', 'bar', 'value'], 'row'),
    21: (764, 6, 10, ['box', 'name', 'ai_open', 'ai_started', 'game', 'gtime'], 'row'),
}

# ---------------------------------------------------------------- примеры в слотах «текст» (пишет Claude под клиента)
PH = 'Вывод: одна строка о главном на этом слайде'
EXAMPLE = {
    ('title', 'report_type'): 'Итоговый отчет для АО «Ромашка»',
    ('main', 'sub'): 'Инсайт по итогам обучения: что получилось и что пока проседает в работе',
    ('main', 'finding1_text'): ['Вывод о прохождении курса', 'Подтверждающие факты: кто, когда, сколько'],
    ('main', 'finding2_text'): ['Вывод о результатах теста', 'Сертификаты и самые слабые инструменты'],
    ('main', 'finding3_text'): ['Вывод о применении в работе', 'Тест и самооценка по инструменту с самым большим разрывом'],
    ('main', 'action1'): ['Рекомендация 1 в инфинитиве', 'см. слайды …'],
    ('main', 'action2'): ['Рекомендация 2 в инфинитиве', 'см. слайды …'],
    ('main', 'action3'): ['Рекомендация 3 в инфинитиве', 'см. слайды …'],
    ('passport', 'audience'): 'Руководителей направлений (родительный падеж)',
    ('people', 'audience'): 'Кто в группе: должности участников одной фразой',
    ('status', 'so_what'): 'Что это значит: кто завершил, кто остановился и где, сроки завершения',
    ('funnel', 'so_what'): 'Где участники уходят с курса и почему это важно',
    ('pace', 'so_what'): 'Как распределены завершения во времени и что поможет не откладывать курс',
    ('time', 'so_what'): ['Сколько длится урок теории — около N минут.', '', 'Сколько времени уходит на ИИ-упражнение и тренажер.', '',
                          'Как часто уроки пролистывают.'],
    ('nps', 'so_what'): 'NPS в зоне «…»: сколько промоутеров и критиков',
    ('test', 'so_what'): 'Распределение по уровням сертификата и кто набрал от 80%',
    ('test_tools', 'S04_strong'): 'Инструмент — N%, инструмент — N%',
    ('test_tools', 'S04_weak'): 'Инструмент — N%, инструмент — N%',
    ('test_tools', 'so_what'): 'Какие группы инструментов освоены уверенно и что дается труднее',
    ('self', 'so_what'): 'Где участники видят больше и меньше всего изменений в своей работе',
    ('practice', 'K06_note'): 'Участники дали ответы в N из M открытий ИИ-упражнений; в остальных случаях открыли и пролистали без ответа',
    ('barriers', 'recs_text'): 'Рекомендация по трудностям: что поможет закрепить навыки в работе',
    ('voices', 'so_what'): 'Сколько участников описали изменения и в чем чаще всего',
    ('hard', 'so_what'): 'В каком решении чаще ошибаются и какие ловушки в трудных кейсах',
}
for k in ('test_tools', 'self', 'zones', 'funnel', 'pace', 'time', 'results', 'test', 'main', 'passport', 'recs', 'matrix',
          'hard', 'barriers', 'voices', 'practice', 'selfq'):
    EXAMPLE.setdefault((k, 'sub'), PH)


def name_shapes(prs):
    slides = list(prs.slides)
    for n, key in KEYS.items():
        s = slides[n - 1]
        s._element.cSld.set('name', key)
        ids = SLOTS.get(n, {})
        rows = ROWS.get(n)
        for sh in s.shapes:
            sid = sh.shape_id
            if sid in ids:
                sh.name = ids[sid]
            elif rows and rows[0] <= sid < rows[0] + rows[1] * rows[2]:
                k, f = divmod(sid - rows[0], rows[1])
                sh.name = f'{rows[4]}{k + 1:02d}_{rows[3][f]}'
            elif sh.has_text_frame and text_of(sh).strip() in ('‹#›',):
                sh.name = 'page'
            else:
                sh.name = f'static_{sid}'


def status_extra(prs):
    """Слайд статуса: добавить строку 4 (в процессе / не приступили) и блоки «в процессе», «не приступили»."""
    s = [x for x in prs.slides if slide_key(x) == 'status'][0]
    g = lambda n: get(s, n)
    tree = s.shapes._spTree
    step = 1.6
    for k in (2, 3):
        for part in ('dot', 'value', 'label'):
            sh_ = g(f'item{k}_{part}'); sh_.top = g(f'item1_{part}').top + C(step * (k - 1))
    for k in (4, 5):
        for part in ('dot', 'value', 'label'):
            src = g(f'item3_{part}')
            el = copy.deepcopy(src._element); tree.append(el)
            new = [x for x in s.shapes if x._element is el][0]
            new.name = f'item{k}_{part}'
            new.top = g(f'item1_{part}').top + C(step * (k - 1))
    set_text(g('item4_value'), '1'); set_text(g('item4_label'), 'не завершил курс: остановился на модуле N')
    set_text(g('item5_value'), '1'); set_text(g('item5_label'), 'не приступил к обучению')
    for part in ('value',):
        run_color(g('item4_value'), ORANGE); run_color(g('item5_value'), GREY)
    g('item_line').height = g('item5_dot').top + g('item5_dot').height // 2 - g('item_line').top
    # блоки справа: «завершили» (зеленый), «в процессе» (оранжевый), «не приступили» (серый)
    done = g('block_done')
    for key, color, label in (('proc', F_OR, 'в процессе'), ('none', 'EEF0F3', 'не приступили')):
        for part in ('', '_value', '_label'):
            src = g('block_done' + part)
            el = copy.deepcopy(src._element); tree.append(el)
            new = [x for x in s.shapes if x._element is el][0]
            new.name = f'block_{key}{part}'
        fill(g(f'block_{key}'), color)
        set_text(g(f'block_{key}_value'), '1'); set_text(g(f'block_{key}_label'), label)
        run_color(g(f'block_{key}_value'), ORANGE if key == 'proc' else GREY)
    layout_status_blocks(s, {'done': 8, 'proc': 1, 'none': 1})


def layout_status_blocks(s, vals):
    """Блоки справа: высота по данным, нулевые блоки убираются; минимум 2,6 см. Подпись — в верхней части блока."""
    top, bottom, gap, mn = 5.3, 19.1, 0.32, 2.6
    if has(s, "block_A01"):
        place(get(s, "block_A01"), y=top, h=bottom - top)
        center = (top + bottom) / 2
        place(get(s, "block_A01_value"), y=center - 1.35)
        place(get(s, "block_A01_label"), y=center + 0.35)
    keys = [k for k in ('done', 'proc', 'none') if vals.get(k, 0) > 0]
    for k in ('done', 'proc', 'none'):
        if k not in keys:
            for part in ('', '_value', '_label'):
                if has(s, f'block_{k}{part}'):
                    rm(get(s, f'block_{k}{part}'))
    avail = bottom - top - gap * (len(keys) - 1)
    tot = sum(vals[k] for k in keys)
    hs = {k: avail * vals[k] / tot for k in keys}
    small = [k for k in keys if hs[k] < mn]
    rest = [k for k in keys if k not in small]
    if rest:
        left = avail - mn * len(small)
        for k in keys:
            hs[k] = mn if k in small else left * vals[k] / sum(vals[q] for q in rest)
    y = top
    for k in keys:
        b, v, l = get(s, f'block_{k}'), get(s, f'block_{k}_value'), get(s, f'block_{k}_label')
        place(b, y=y, h=hs[k])
        inset = v.left - b.left
        for shape in (v, l):
            shape.width = b.width - 2 * inset
        # Keep both text boxes within short blocks after import to Google Slides.
        place(v, h=min(1.45, hs[k] - 1.03))
        place(l, h=0.65)
        if hs[k] >= 9:      # большой блок: число по центру, как в эталоне
            v.top = C(y + hs[k] / 2 - 1.1); l.top = C(y + hs[k] / 2 + 0.6)
        else:
            v.top = C(y + 0.35); l.top = C(y + min(1.95, hs[k] - 0.83))
        y += hs[k] + gap


def placeholders(prs):
    from_keys = {}
    for s in prs.slides:
        key = slide_key(s)
        for sh in s.shapes:
            if (key, sh.name) in EXAMPLE:
                set_text(sh, EXAMPLE[(key, sh.name)])
    # таблицы: имена → «Фамилия Имя Отчество» / «Фамилия И. О.»
    for s in prs.slides:
        key = slide_key(s)
        for sh in s.shapes:
            if not sh.has_table:
                continue
            rows = list(sh.table.rows)
            if key == 'people':
                for r in rows[1:]:
                    cell_set(r.cells[1], 'Фамилия Имя Отчество')
            if key in ('results', 'matrix'):
                for r in rows[1:]:
                    c = r.cells[1]
                    if text_of(c).strip() and text_of(c).strip() not in ('Группа', 'Участник', 'тест', 'сам.'):
                        cell_set(c, 'Фамилия И. О.')
    # цитаты и имена на слайдах трудностей, отзывов, ИИ-упражнения
    for s in prs.slides:
        key = slide_key(s)
        if key == 'barriers':
            for i in (1, 2, 3):
                set_text(get(s, f'row{i}_quote'), ['«дословная цитата участника»', 'Фамилия И. О. · опрос'])
        if key == 'voices':
            for i in (1, 2, 3, 4):
                set_text(get(s, f'voice{i}_quote'), '«дословная цитата участника из ответа на открытый вопрос»')
                set_text(get(s, f'voice{i}_sub'), 'Фамилия И. О.')
                set_text(get(s, f'voice{i}_label'), 'Категория по ответам потока')
        if key == 'ai_ex':
            a = get(s, 'row1_a')
            set_text(a, ['Сколько участников справились и в чем типичные пробелы', 'Подгруппа ответов:',
                         ['«дословная цитата участника»', ' — Фамилия И. О.'], ['«дословная цитата участника»', ' — Фамилия И. О.'],
                         'Подгруппа ответов:', ['«дословная цитата участника»', ' — Фамилия И. О.']],
                     [0, 1, 2, 3, 5, 6])
            set_text(get(s, 'meaning'), ['Что это значит', 'Вывод по упражнению: что участники умеют и что нужно закрепить'])
        if key == 'recs':
            for i in (1, 2, 3):
                set_text(get(s, f'rec{i}_why'), 'Факты из отчета: балл теста, доля диалогов, разрыв теста и самооценки')
                set_text(get(s, f'rec{i}_title'), 'Решение — в инфинитиве, без жаргона')
                set_text(get(s, f'rec{i}_body'), 'Кто действует (участники, руководство компании, HR), что именно делает, на каких '
                                                 'рабочих задачах клиента и какой эффект это даст.')


SIZE_MAP = {900: 1200, 1000: 1200, 1100: 1200, 1300: 1400, 1500: 1600, 1700: 1800, 2000: 1800, 2200: 1800, 2400: 2800, 3000: 2800}


def polish(prs):
    """Кегли только 12 / 14 / 16 / 18 / 28; «е» вместо «ё»; без висячих предлогов."""
    for s in prs.slides:
        for rpr in list(s._element.iter(f'{{{A}}}rPr')) + list(s._element.iter(f'{{{A}}}endParaRPr')):
            sz = rpr.get('sz')
            if sz and int(sz) in SIZE_MAP:
                rpr.set('sz', str(SIZE_MAP[int(sz)]))
        for t in s._element.iter(f'{{{A}}}t'):
            if t.text:
                t.text = typo(t.text)
        # границы таблиц с прозрачностью 0 (так их выгружает Google Slides) — без линии,
        # иначе PowerPoint и LibreOffice рисуют их черными
        for tcPr in s._element.iter(f'{{{A}}}tcPr'):
            for ln in list(tcPr):
                if ln.tag.split('}')[1] in ('lnL', 'lnR', 'lnT', 'lnB') and ln.find('.//a:alpha', NS) is not None \
                        and ln.find('.//a:alpha', NS).get('val') == '0':
                    for ch in list(ln):
                        ln.remove(ch)
                    from lxml import etree as _et
                    _et.SubElement(ln, f'{{{A}}}noFill')
        if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            s.notes_slide.notes_text_frame.clear()


def main(src, dst, replacements):
    prs = Presentation(src)
    slides = list(prs.slides)
    name_shapes(prs)
    for n in DROP:
        delete_slide(prs, slides[n - 1])
    status_extra(prs)
    placeholders(prs)
    square_corners(prs)
    polish(prs)
    # клиентские данные в основных текстах (участники, клиент, дата среза) — пример
    for s in prs.slides:
        for t in s._element.iter(f'{{{A}}}t'):
            if t.text:
                for original, replacement in replacements.items():
                    t.text = t.text.replace(original, replacement)
    prs.core_properties.title = 'Шаблон отчета СПР v5'
    prs.core_properties.author = 'Samolov Group'
    renumber_parts(prs)
    prs.save(dst)
    print('saved', dst, len(prs.slides), 'слайдов')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Собрать мастер-шаблон СПР v5")
    parser.add_argument("source")
    parser.add_argument("destination")
    parser.add_argument("--replacements", required=True,
                        help="Закрытый JSON со словарем замен клиентских формулировок")
    args = parser.parse_args()
    with open(args.replacements, encoding="utf-8") as file:
        replacements = json.load(file)
    main(args.source, args.destination, replacements)
