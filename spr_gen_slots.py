#!/usr/bin/env python3
"""Таблица слотов шаблона v5 для справочника (раздел 3 spr-template-slots.md).

  python3 spr_gen_slots.py "Шаблон отчета СПР v5.pptx" > slots_table.md
"""
import sys

from pptx import Presentation

sys.path.insert(0, __import__('os').path.dirname(__file__))
from spr_common import cm, slide_key, text_of

# источник слота: данные — считает spr_fill.py; текст — пишет Claude в texts.json; постоянный — не меняется
TEXT = {'sub', 'so_what', 'finding1_text', 'finding2_text', 'finding3_text', 'action1', 'action2', 'action3', 'audience',
        'C02_block', 'C03_block', 'C04_block', 'S04_strong', 'S04_weak', 'recs_text', 'K06_note', 'note'}
TEXT_PREFIX = ('row1_name', 'row2_name', 'row3_name', 'row1_quote', 'row2_quote', 'row3_quote', 'voice', 'rec1_', 'rec2_', 'rec3_',
               'meaning', 'panel_text', 'row1_q', 'row1_a', 'group_head')
CONST = {'course_title', 'section_title', 'section_sub', 'section_no', 'program_about', 'goal', 'format', 'self_method',
         'ai_mech', 'game_mech', 'h_who', 'h_read', 'h_situation', 'h_solution', 'h_name', 'h_q24', 'h_ai', 'h_total', 'h_quote',
         'hard_head', 'easy_head', 'so_what_head', 'recs_head', 'col_q', 'col_a', 'people_note', 'legend_static'}


def kind(key, name, sh):
    if name.startswith('static_') or name == 'page':
        return None
    if sh.shape_type == 13:
        return 'картинка'
    if sh.has_table:
        return 'таблица'
    if not sh.has_text_frame or not text_of(sh).strip():
        return 'фигура'
    if name in CONST:
        return 'постоянный'
    if name in TEXT or name.startswith(TEXT_PREFIX):
        if key in ('barriers',) and name.endswith(('q24', '_ai', 'total')):
            return 'текст'
        return 'текст'
    if name == 'title' and key in ('main', 'passport', 'program', 'measure', 'funnel', 'pace', 'time', 'results', 'test_tools',
                                   'self', 'zones', 'practice', 'barriers', 'voices', 'recs', 'matrix', 'hard', 'selfq', 'glossary'):
        return 'постоянный'
    return 'данные'


def main(path):
    prs = Presentation(path)
    seen = set()
    for i, s in enumerate(prs.slides, 1):
        key = slide_key(s)
        if key in seen:
            continue
        seen.add(key)
        rows = []
        import re
        groups = {}
        for sh in s.shapes:
            k = kind(key, sh.name, sh)
            if not k:
                continue
            m = re.match(r'^(row|step)(\d\d)_(\w+)$', sh.name)
            if m:
                g = (m.group(1), m.group(3))
                if g in groups:
                    groups[g][0] = m.group(2); continue
                groups[g] = [m.group(2), len(rows)]
                rows.append(None)
                rows[-1] = (g, sh, k)
                continue
            rows.append((None, sh, k))
        out = []
        for g, sh, k in rows:
            nm = f'{g[0]}01…{groups[g][0]}_{g[1]}' if g else sh.name
            ex = text_of(sh).replace('\n', ' / ').replace('|', '/')[:70] if sh.has_text_frame else ''
            out.append(f'| `{nm}` | {k} | {cm(sh.width):.1f} × {cm(sh.height):.1f} | {ex} |')
        rows = out
        if not rows:
            continue
        print(f'\n### {i}. `{key}`\n')
        print('| Слот | Источник | Размер, см | Пример в шаблоне |\n|---|---|---|---|')
        print('\n'.join(rows))


if __name__ == '__main__':
    main(sys.argv[1])
