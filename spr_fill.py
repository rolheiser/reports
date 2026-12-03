#!/usr/bin/env python3
"""
Заполнение шаблона отчета СПР v5.

  python3 spr_fill.py "Шаблон отчета СПР v5.pptx" metrics.json texts.json OUT.pptx [--charts DIR]

metrics.json — из spr_metrics.py (цифры). texts.json — тексты под клиента (выводы, рекомендации, цитаты,
ИИ-упражнения; формат — spr-template-slots.md, раздел 4). Скрипт:
  * считает и пишет все слоты «данные», раскрашивает уровни (общая цветовая схема);
  * пишет слоты «текст» из texts.json; ссылки вида {s:test_tools} или {r:ai_ex} превращает в номера слайдов;
  * скрывает слайды без данных, размножает таблицы и ИИ-упражнения, убирает нулевые строки статуса;
  * в конце печатает проверку: незаполненные примеры шаблона и тексты, которые не помещаются.
"""
import argparse
import json
import os
import re
import statistics as st
import sys
import datetime as dt

from pptx import Presentation
from pptx.opc.package import XmlPart
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

sys.path.insert(0, os.path.dirname(__file__))
from spr_common import *  # noqa
import spr_ai_slides as AI
import spr_charts as CH
from spr_ai_slides import plural

MSK = dt.timezone(dt.timedelta(hours=3))
WARN = []


def D(s):
    return dt.datetime.fromisoformat(s[:19] + '+00:00').astimezone(MSK) if s else None


def dmy(s):
    return D(s).strftime('%d.%m.%Y')


def dm(s):
    return D(s).strftime('%d.%m')


class Report:
    def __init__(self, prs, M, T, charts):
        self.prs, self.M, self.T, self.ch = prs, M, T, charts
        self.DATA = f'Данные на {M["snap_txt"]}'
        self.people = M['people']
        self.named_people = [p for p in self.people if not p.get('anonymous')]
        self.has_anonymous = len(self.named_people) < len(self.people)
        self.TOOLS = M['tools']
        self.template_slide_keys = {slide_key(slide) for slide in prs.slides}

    # ---------------------------------------------------------- доступ
    def slides(self, key):
        return [s for s in self.prs.slides if slide_key(s) == key]

    def S(self, key):
        return self.slides(key)[0]

    def t(self, key, slot, default=None):
        return self.T.get('slides', {}).get(key, {}).get(slot, default)

    def put(self, sl, slot, value, tmpl=None):
        if value is None:
            return
        set_text(get(sl, slot), value, tmpl)

    def foot(self, sl, text):
        set_text(get(sl, 'foot'), f'{self.DATA} · {text}' if text else self.DATA)

    def drop(self, key):
        for s in self.slides(key):
            delete_slide(self.prs, s)

    # ---------------------------------------------------------- слайды
    def title(self):
        sl = self.S('title'); M = self.M
        kind = 'Промежуточный отчет' if self.T.get('report_kind') == 'interim' else 'Итоговый отчет'
        self.put(sl, 'report_type', f'{kind} для {self.T["client"]}')
        self.put(sl, 'snapshot_date', self.DATA)
        for paragraph in get(sl, 'course_title').text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True

    def main(self):
        sl = self.S('main'); M = self.M; N = M['N']
        summary = self.t('main', 'sub') or f'Курс завершили {M["done"]} из {N} участников'
        self.put(sl, 'title', 'Итоги обучения')
        self.put(sl, 'sub', summary)
        self.put(sl, 'A04_value', f'{M["done"]} из {N}')
        base = f'от назначенных; приступили {M["started"]} из {N}'
        if self.t('main', 'A04_base'):
            base = self.t('main', 'A04_base')
        self.put(sl, 'A04_base', base)
        if M['test_avg'] is not None and M['test_n'] >= MIN_METRIC_N:
            self.put(sl, 'F03_value', pct(M['test_avg'])); run_color(get(sl, 'F03_value'), COL[lvl(M['test_avg'], 'group')])
            self.put(sl, 'F03_base', f'у {M["test_n"]} {plural(M["test_n"], "участника", "участников", "участников")}, выполнивших тест')
        else:
            self.status_card(sl, 'F03', M['started'], N, 'приступили к курсу', 'от назначенных')
        if M['self_avg'] is not None and M['self_n'] >= MIN_METRIC_N:
            self.put(sl, 'I02_value', pct(M['self_avg'])); run_color(get(sl, 'I02_value'), COL[lvl(M['self_avg'], 'group')])
            self.put(sl, 'I02_base', f'индекс изменений в работе, {M["self_n"]} {plural(M["self_n"], "ответ", "ответа", "ответов")}')
        else:
            self.status_card(sl, 'I02', M['started'] - M['done'], M['started'],
                             'в процессе', 'от приступивших')
        if M['nps'] and M['nps']['n'] >= MIN_PERCENT_N:
            n = M['nps']
            self.put(sl, 'G02_value', ('+' if n['score'] > 0 else '') + str(n['score']).replace('-', '−'))
            self.put(sl, 'G02_base', f'готовность рекомендовать курс, {n["n"]} {plural(n["n"], "ответ", "ответа", "ответов")}')
        else:
            self.status_card(sl, 'G02', N - M['started'], N, 'еще не начали', 'от назначенных')

        sections = ('Прохождение · слайд {s:status}', 'Результаты',
                    'Самооценка и практика')
        if M['test_n'] >= 5:
            sections = (sections[0], 'Результаты · слайд {s:test}', sections[2])
            if M['self_n'] >= 5 and M.get('tool_test') and M.get('tool_self'):
                sections = (sections[0], sections[1], 'Самооценка и практика · слайд {s:zones}')
        progress = M['started'] - M['done']
        pending = N - M['started']
        defaults = [
            {'section': sections[0], 'head': f'Курс завершили {M["done"]} из {N}',
             'text': f'В процессе — {progress}, еще не начали — {pending}.'},
            {'section': 'Темп · слайд {s:pace}', 'head': f'К обучению приступили {M["started"]} участников',
             'text': 'Динамика по периодам показана на слайде темпа.'},
        ]
        if M['test_n'] >= MIN_METRIC_N and M['test_avg'] is not None:
            defaults.append({'section': sections[1], 'head': f'Средний балл — {pct(M["test_avg"])}',
                             'text': f'База — {M["test_n"]} подтвержденных работ.'})
        elif M.get('funnel'):
            defaults.append({'section': 'Модули · слайд {s:funnel}',
                             'head': f'Первый модуль: {M["funnel"][0]} из {M["started"]}',
                             'text': 'База — участники, приступившие к курсу.'})
        findings = self.t('main', 'findings', []) or []
        findings = findings + defaults[len(findings):]
        actions = self.t('main', 'actions', [])
        if self.T.get('report_kind') == 'interim':
            if has(sl, 'static_187'):
                self.put(sl, 'static_187', 'На что обратить внимание')
            starts, finishes = self.recent_activity()
            actions = [
                {'text': (f'Еще не открыли курс: {pending} из {N} участников. Это резерв новых стартов.'
                          if pending else 'Все назначенные участники уже открыли курс.'),
                 'ref': 'см. слайд {s:status}'},
                {'text': (f'Первый модуль завершили {M["funnel"][0]} из {M["started"]} начавших. '
                          'Сравните прохождение следующих модулей.' if M.get('funnel') and M['started']
                          else 'Динамика по модулям появится после начала обучения.'),
                 'ref': 'см. слайд {s:funnel}'},
                {'text': f'За последние 7 дней: стартов — {starts}, завершений — {finishes}. '
                         'На графике видна динамика по периодам.',
                 'ref': 'см. слайд {s:pace}'},
            ]
        for i, section in enumerate(sections, 1):
            finding = findings[i - 1] if i <= len(findings) else None
            self.put(sl, f'finding{i}_section', finding.get('section', section) if finding else '')
            self.put(sl, f'finding{i}_text', [finding['head'], finding['text']] if finding else '')
            action = actions[i - 1] if i <= len(actions) else None
            self.put(sl, f'action{i}', ' '.join(filter(None, (action['text'], action.get('ref')))) if action else '')
        self.foot(sl, '')

    def status_card(self, slide, slot, count, total, label, base):
        self.put(slide, f'{slot}_value', f'{count} из {total}' if total else str(count))
        run_color(get(slide, f'{slot}_value'), BLUE)
        self.put(slide, f'{slot}_label', label)
        self.put(slide, f'{slot}_base', base if total else 'приступивших пока нет')

    def passport(self):
        sl = self.S('passport'); M = self.M
        start, end = D(M['start']), D(M['deadline'])
        weeks = R((end - start).days / 7) if start and end else None
        self.put(sl, 'A01_value', str(M['N']))
        self.put(sl, 'audience', self.T['audience_gen'])
        duration = f'{weeks} {plural(weeks, "неделя", "недели", "недель")}' if weeks is not None else '—'
        self.put(sl, 'duration', duration)
        self.put(sl, 'project_dates', ' — '.join(f'{date:%d.%m.%Y}' if date else '—' for date in (start, end)))
        self.put(sl, 'sub', self.t('passport', 'sub') or
                 (f'{M["N"]} {self.T["group_gen"]}, {duration} дистанционного обучения'
                  if weeks is not None else f'На курс назначены участники: {M["N"]}'))
        self.foot(sl, 'по списку назначений курса')

    def people_slide(self):
        if self.has_anonymous and not self.named_people:
            self.drop('people')
            return
        M = self.M; sl = self.S('people')
        self.put(sl, 'title', self.t('people', 'title') or f'Участники обучения: {M["N"]} {self.T["group_gen"]}')
        self.put(sl, 'base_line', f'по списку назначений курса · {M["snap_txt"]}')
        self.put(sl, 'A01_value', str(M['N']))
        self.put(sl, 'A01_label', plural(M['N'], 'участник назначен', 'участника назначено', 'участников назначено') + ' на курс')
        self.put(sl, 'audience', self.T['audience'])
        aud = get(sl, 'audience'); h = shape_text_height(aud)
        place(aud, h=h + 0.1)
        get(sl, 'h_read').top = aud.top + C(h + 0.55)
        get(sl, 'people_note').top = get(sl, 'h_read').top + C(0.9)
        if self.has_anonymous:
            self.put(sl, 'title', 'Именные участники')
            self.put(sl, 'base_line', f'{len(self.named_people)} из {M["N"]} участников · {M["snap_txt"]}')
        with_pos = any(p.get('position') for p in self.named_people)
        per = 10 if with_pos else 12
        self.paged_table(sl, 'people_table', self.named_people, per, self._people_row, header_fix=lambda tb_: cell_set(
            tb_.table.rows[0].cells[1], 'Участник и должность' if with_pos else 'Участник'))

    def _people_row(self, cells, p):
        cell_set(cells[0], str(p['no']), INK, True)
        if p.get('position'):
            set_text(cells[1].text_frame._txBody, [p['name'], p['position']])
            run_color(cells[1]._tc, INK2, para=1)
            for r in cells[1].text_frame.paragraphs[0].runs:
                r.font.bold = False
        else:
            cell_set(cells[1], p['name'], INK, False)
        if p['first']:
            cell_set(cells[2], dmy(p['first']), INK, False)
        else:
            cell_set(cells[2], 'не приступила' if is_fem(p['name']) else 'не приступил', GREY, False)

    def paged_table(self, sl, slot, rows, per, fill_row, header_rows=1, header_fix=None, extra_rows=None):
        """Таблица участников: до per строк на слайд; если строк больше — слайд дублируется, строки делятся поровну."""
        n = len(rows)
        pages = max(1, -(-n // per))
        size = -(-n // pages)
        chunks = [rows[i:i + size] for i in range(0, n, size)] or [[]]
        slides_ = [sl]
        for _ in range(pages - 1):
            slides_.append(dup_slide(self.prs, sl, after=slides_[-1]))
        for k, (s_, chunk) in enumerate(zip(slides_, chunks)):
            tb_ = get(s_, slot)
            if header_fix:
                header_fix(tb_)
            body = len(chunk) + (len(extra_rows) if (extra_rows and k == len(chunks) - 1) else 0)
            table_rows(tb_, body, header_rows=header_rows)
            trs = list(tb_.table.rows)
            for i, r in enumerate(chunk):
                fill_row(trs[header_rows + i].cells, r)
            if extra_rows and k == len(chunks) - 1:
                for j, fr in enumerate(extra_rows):
                    fr(trs[header_rows + len(chunk) + j].cells)
        return slides_

    def measure(self):
        sl = self.S('measure')
        refs = {1: ('status', 'time'), 2: ('nps', None), 3: ('barriers', 'voices'), 4: ('test', 'test_tools'),
                5: ('self', 'zones'), 6: ('practice', 'ai_ex')}
        open_n = sum(bool(p.get('open')) for p in self.people)
        bases = {2: (self.M.get('nps') or {}).get('n', 0), 3: open_n,
                 4: self.M['test_n'], 5: self.M['self_n']}
        for i, (a, b) in refs.items():
            keys = [key for key in (a, b) if key and self.slides(key)]
            if keys:
                label = (f'Слайды {{s:{keys[0]}}}–{{e:{keys[-1]}}}'
                         if len(keys) > 1 or len(self.slides(keys[0])) > 1 else f'Слайд {{s:{keys[0]}}}')
            else:
                n = bases.get(i, 0)
                label = 'Нет данных' if n == 0 else (
                    'База меньше 5' if n < MIN_METRIC_N else 'Раздел не включен'
                )
            self.put(sl, f'src{i}_slides', label)
        set_text(get(sl, 'foot'), f'Все цифры отчета — на {self.M["snap_txt"]}; база указана внизу каждого слайда')

    def status(self):
        M = self.M; sl = self.S('status'); N = M['N']
        inproc = [p for p in self.people if p['status'] == 'in_progress']
        nost = [p for p in self.people if p['status'] == 'not_started']
        title = self.t('status', 'title') or (f'Курс завершили все {N} назначенных участников' if M['done'] == N
                                             else f'Курс завершили {M["done"]} из {N} назначенных участников')
        self.put(sl, 'title', title)
        self.put(sl, 'base_line', f'из {N} назначенных · {M["snap_txt"]}')
        heading = get(sl, 'title')
        baseline = get(sl, 'base_line')
        baseline.top = heading.top + C(shape_text_height(heading) + 0.25)
        test_completed = M.get('test_completed_n', M['test_n'])
        test_status = ('Нет данных', 'о выполнении финального теста на дату среза')
        if test_completed is not None:
            test_status = (f'{test_completed} из {M["done"]}', 'завершивших выполнили финальный тест')
        items = [(f'{M["started"]} из {N}', 'приступили к прохождению'),
                 (f'{M["done"]} из {N}', 'завершили курс — от назначенных'),
                 test_status]
        if inproc:
            if len(inproc) == 1 and not self.has_anonymous:
                p = inproc[0]
                lab = f'{short_name(p["name"])} не {"завершила" if is_fem(p["name"]) else "завершил"} курс: ' + \
                      ('остался финальный тест' if p['last_module'] == 10 else f'остановился на модуле {p["last_module"] + 1}')
            else:
                lab = 'в процессе' if self.has_anonymous else 'не завершили курс, ' + (
                    '' if len(inproc) > 5 else ', '.join(short_name(p['name']) for p in inproc)
                )
            items.append((str(len(inproc)), lab.rstrip(', ')))
        else:
            items.append(None)
        if nost:
            names = ', '.join(short_name(p['name']) for p in nost) if len(nost) <= 5 and not self.has_anonymous else ''
            items.append((str(len(nost)), ('не приступили к обучению' if len(nost) > 1 else
                                          ('не приступила к обучению' if is_fem(nost[0]['name']) else 'не приступил к обучению'))
                          + (f': {names}' if names else '')))
        else:
            items.append(None)
        shown = [i for i, it in enumerate(items, 1) if it]
        for i, it in enumerate(items, 1):
            if not it:
                for part in ('dot', 'value', 'label'):
                    rm(get(sl, f'item{i}_{part}'))
            else:
                self.put(sl, f'item{i}_value', it[0]); self.put(sl, f'item{i}_label', it[1])
        self.put(sl, 'so_what', self.t('status', 'so_what') or
                 f'Курс завершили {M["done"]}. Продолжают {len(inproc)}, еще не начали {len(nost)}.')
        y = max(cm(get(sl, 'item1_dot').top), cm(baseline.top + baseline.height) + 0.25)
        gap = 0.55 if len(shown) <= 3 else 0.4
        for i in shown:
            d_, v_, l_ = (get(sl, f'item{i}_{x}') for x in ('dot', 'value', 'label'))
            hl = shape_text_height(l_)
            dv, dl = v_.top - d_.top, l_.top - d_.top
            d_.top = C(y); v_.top = d_.top + dv; l_.top = d_.top + dl; place(l_, h=hl + 0.05)
            y = cm(l_.top) + hl + gap + (cm(d_.top) - cm(v_.top))
        sw = get(sl, 'so_what'); box_ = get(sl, 'so_what_box'); hs = shape_text_height(sw)
        top = max(14.0, y + 0.1, 19.3 - hs - 1.6)
        place(box_, y=top, h=19.3 - top)
        hd = [x for x in sl.shapes if x.has_text_frame and text_of(x).strip() == 'Что это значит']
        if hd:
            place(hd[0], y=top + 0.5)
        place(sw, y=top + 1.4, h=19.3 - top - 1.5)
        if y + 0.1 > 19.3 - hs - 1.6:
            WARN.append('Статус: список и вывод не помещаются — сократить подписи или вывод')
        last = get(sl, f'item{shown[-1]}_dot')
        get(sl, 'item_line').height = last.top + last.height // 2 - get(sl, 'item_line').top
        self.put(sl, 'block_A01_value', str(N))
        if has(sl, 'block_A01_label'):
            self.put(sl, 'block_A01_label', plural(N, 'участник', 'участника', 'участников'))
        from build_template_v5 import layout_status_blocks
        for k, v in (('done', M['done']), ('proc', len(inproc)), ('none', len(nost))):
            if v:
                self.put(sl, f'block_{k}_value', str(v))
        self.put(sl, 'block_none_label', 'не приступили' if len(nost) != 1 else ('не приступила' if is_fem(nost[0]['name']) else 'не приступил'))
        layout_status_blocks(sl, {'done': M['done'], 'proc': len(inproc), 'none': len(nost)})
        if self.T.get('report_kind') != 'interim' and N and M['done'] == N and has(sl, 'block_A01'):
            total = get(sl, 'block_A01')
            completed = get(sl, 'block_done')
            width = completed.left + completed.width - total.left
            inset = get(sl, 'block_done_value').left - completed.left
            completed.left, completed.width = total.left, width
            for key in ('block_done_value', 'block_done_label'):
                shape = get(sl, key)
                shape.left, shape.width = total.left + inset, width - 2 * inset
            for key in ('block_A01', 'block_A01_value', 'block_A01_label'):
                rm(get(sl, key))

    def funnel(self):
        M = self.M; sl = self.S('funnel'); base = M['started']
        test_unknown = M.get('test_completed_n', 0) is None
        names = self.TOOLS + ['Оценка обучения', 'Завершили курс' if test_unknown else 'Финальный тест']
        prev = base
        minimum_steps = M.get('funnel_minimum', [False] * len(M['funnel']))
        for i, (nm, v, minimum) in enumerate(zip(names, M['funnel'], minimum_steps), 1):
            loss = v < prev and not minimum
            prefix = '≥' if minimum else ''
            self.put(sl, f'step{i:02d}_name', nm)
            self.put(sl, f'step{i:02d}_value', f'{prefix}{v} из {base}')
            value = get(sl, f'step{i:02d}_value')
            name = get(sl, f'step{i:02d}_name')
            track = get(sl, f'step{i:02d}_track')
            right = track.left + track.width
            place(value, x=cm(right) - 2.25, w=2.25)
            place(name, w=cm(value.left - name.left) - 0.12)
            run_size(name, 12)
            run_size(value, 12)
            for para in value.text_frame.paragraphs:
                para.alignment = PP_ALIGN.RIGHT
            run_color(value, INK2)
            if has(sl, f'step{i:02d}_num'):
                run_color(get(sl, f'step{i:02d}_num'), '8293A5')
            bar = get(sl, f'step{i:02d}_bar'); fill(bar, ORANGE if loss else BLUE)
            tr = get(sl, f'step{i:02d}_track')
            bar.width = max(int(tr.width * v / base) if base else 0, C(0.24))
            prev = v
        lost = base - M['done']
        self.put(sl, 'B03_value', str(lost))
        if M['in_progress']:
            self.put(sl, 'B03_label', plural(lost, 'участник пока не прошел', 'участника пока не прошли', 'участников пока не прошли') + ' курс до конца')
        else:
            self.put(sl, 'B03_label', plural(lost, 'участник прервал', 'участника прервали', 'участников прервали') + ' обучение')
        self.put(sl, 'A04_value', str(M['done']))
        self.put(sl, 'A04_label', plural(M['done'], 'участник прошел', 'участника прошли', 'участников прошли') +
                 ' все 10 инструментов и выполнили тест'.replace('выполнили', 'выполнил' if M['done'] % 10 == 1 and M['done'] % 100 != 11 else 'выполнили'))
        auto = (f'Все {base} {plural(base, "приступивший прошел", "приступивших прошли", "приступивших прошли")} каждый модуль курса '
                f'и {"выполнил" if base == 1 else "выполнили"} финальный тест') if lost == 0 else None
        if test_unknown:
            self.put(sl, 'A04_label', plural(M['done'], 'участник завершил', 'участника завершили',
                                             'участников завершили') + ' курс')
            auto = None
        if any(minimum_steps):
            auto = 'По отдельным шагам подтвержден только минимум'
        self.put(sl, 'sub', self.t('funnel', 'sub') or auto)
        self.put(sl, 'so_what', self.t('funnel', 'so_what'))
        explanation = get(sl, 'so_what')
        if shape_text_height(explanation) > cm(explanation.height):
            for paragraph in explanation.text_frame.paragraphs:
                for run in paragraph.runs:
                    size = run.font.size.pt if run.font.size else 14
                    if size > 12:
                        run.font.size = Pt(12)
        self.foot(sl, f'база — {base} {plural(base, "приступивший", "приступивших", "приступивших")}. Шаг пройден, если завершены все '
                      'уроки модуля; оранжевым — подтвержденное снижение.'
                      + (' ≥ — подтвержденный минимум из-за обновлений после среза.' if any(minimum_steps) else ''))

    def recent_activity(self):
        if not (self.M.get("first_dates") or self.M.get("done_dates")):
            return 0, 0
        cutoff = CH.P(self.M['snap'])
        recent = cutoff - dt.timedelta(days=7)
        return tuple(sum(recent < CH.P(stamp) <= cutoff for stamp in self.M.get(key, []))
                     for key in ('first_dates', 'done_dates'))

    def pace(self):
        M = self.M; sl = self.S('pace')
        self.put(sl, 'sub', self.t('pace', 'sub'))
        starts, finishes = self.recent_activity()
        all_started = bool(M['N']) and M['started'] == M['N']
        headline = f'Завершений: {finishes}' if all_started else f'Старты: {starts} · Завершения: {finishes}'
        self.put(sl, 'A04_value', headline)
        run_size(get(sl, 'A04_value'), 18)
        self.put(sl, 'A04_label', 'за последние 7 дней')
        series = self.ch.get('pace_series', {})
        labels = self.ch.get('pace_labels', [])
        peaks = {}
        for name, values in series.items():
            if len(labels) > 1 and max(values):
                index = values.index(max(values))
                peaks[name] = (index, labels[index], values[index])
        defaults = {
            'C02': ['Пик стартов', f'Период с {peaks["starts"][1]}: {peaks["starts"][2]}.'] if 'starts' in peaks else '',
            'C03': ['Пик завершений', f'Период с {peaks["finishes"][1]}: {peaks["finishes"][2]}.'] if 'finishes' in peaks else '',
            'C04': '',
        }
        for k, value in defaults.items():
            self.put(sl, f'{k}_block', self.t('pace', k) or value)
        if 'starts' in peaks and 'finishes' in peaks:
            first_peak, last_peak = peaks['starts'][0], peaks['finishes'][0]
            if first_peak < last_peak:
                insight = 'Максимум завершений пришелся на более поздний период, чем максимум стартов.'
            elif first_peak == last_peak:
                insight = 'Максимум стартов и завершений пришелся на один период.'
            else:
                insight = 'Максимум завершений пришелся на более ранний период, чем максимум стартов.'
        elif peaks:
            insight = 'Последний период на графике может быть неполным. Сравнивайте полные периоды.'
        else:
            insight = 'Пока недостаточно периодов для сравнения темпа.'
        self.put(sl, 'so_what', self.t('pace', 'so_what') or insight)
        y = 6.5
        for k in ('C02', 'C03', 'C04'):
            b = get(sl, f'{k}_block'); h = shape_text_height(b)
            place(b, y=y, h=h + 0.05); y += h + 0.35
        sw = get(sl, 'so_what')
        hs = shape_text_height(sw)
        panel = get(sl, 'static_464')
        box = get(sl, 'so_what_box')
        inset = box.left - panel.left
        bottom = cm(panel.top + panel.height - inset)
        top = bottom - hs - 1.35
        place(box, y=top, h=hs + 1.35)
        place(get(sl, 'so_what_head'), y=top + 0.32)
        place(sw, y=top + 1.02, h=hs + 0.05)
        if y + 0.15 > top:
            WARN.append('Темп: блоки слева пересекаются — сократить текст или вывод')
        series = self.ch.get('pace_series', {})
        unit = self.ch.get('pace_unit', 'day')
        labels = {'starts': 'Старты', 'finishes': 'Завершения'}
        chart = get(sl, 'chart_pace')
        if series and self.ch.get('pace_months'):
            title = ' и '.join(labels[key] for key in series).capitalize()
            self.put(sl, 'chart_title', title)
            replace_picture(sl, chart, self.chart('chart_pace.png'))
        else:
            rm(chart)
            self.put(sl, 'chart_title', f'Начали {M["started"]} из {M["N"]}. Завершили {M["done"]}.')
        note = ''
        if series and self.ch.get('pace_months'):
            note = 'На оси — начало периода.' if unit == 'week' else 'На оси — дата.'
            note += ' Последний период показан до среза.'
        self.put(sl, 'chart_footnote', note)
        self.foot(sl, f'база — {M["N"]} назначенных. Старт — первое открытие урока.')

    def chart(self, n):
        return os.path.join(self.charts_dir, n)

    def time(self):
        M = self.M; sl = self.S('time'); tt = M['time_total']
        if len(tt) < MIN_METRIC_N:
            self.drop('time')
            return
        med = st.median(tt)
        self.put(sl, 'sub', self.t('time', 'sub') or
                 f'Курс занимает около {R(med)} {plural(R(med), "часа", "часов", "часов")}' +
                 (f', финальный тест — еще около {R(M["t_exam"] / 10) * 10} минут' if M.get('t_exam') and M.get('t_exam_n', 0) >= MIN_METRIC_N else ''))
        self.put(sl, 'so_what', self.t('time', 'so_what'))
        self.put(sl, 'D01_value', comma(med) + ' ч')
        if len(tt) >= 4:
            q = st.quantiles(tt, n=4)
            self.put(sl, 'D01_iqr', self.t('time', 'D01_iqr') or f'у половины участников — от {comma(q[0])} до {comma(q[2])} ч')
        else:
            self.put(sl, 'D01_iqr', f'от {comma(min(tt))} до {comma(max(tt))} ч')
        self.put(sl, 'T01_line', '')
        if M.get('t_exam') and M.get('t_exam_n', 0) >= MIN_METRIC_N:
            self.put(sl, 'T01_line', [[f'Финальный тест — еще около {R(M["t_exam"] / 10) * 10} мин ',
                                       f'(медиана по {M["t_exam_n"]} {plural(M["t_exam_n"], "участнику", "участникам", "участникам")})']])
        for slot, kind in (('D02', 'theory'), ('D03', 'ai'), ('K08', 'game')):
            value = M[f't_{kind}'][0]
            n = M.get(f't_{kind}_n', 0)
            self.put(sl, f'{slot}_value', f'{R(value)} мин' if n >= MIN_METRIC_N and value is not None else '—')
            self.put(sl, f'{slot}_sub', f'база: {n} чел.' if n >= MIN_METRIC_N else 'недостаточно данных')
        self.foot(sl, f'медиана по {len(tt)} завершившим с валидным временем. '
                      'Время урока — от открытия до последнего действия, не больше 30 минут.')

    def results(self):
        if self.has_anonymous and not self.named_people:
            self.drop('results')
            return
        M = self.M; sl = self.S('results'); N = M['N']
        g_ = M['cert']['gold']
        done_txt = f'все {N} участников' if M['done'] == N else f'{M["done"]} из {N} участников'
        auto = f'Курс завершили {done_txt}' + \
               (', сертификаты получили все завершившие' if M['cert']['retake'] == 0 and M['done'] else '')
        self.put(sl, 'sub', self.t('results', 'sub') or auto)
        self.paged_table(sl, 'results_table', self.named_people, 12, self._results_row)
        if self.has_anonymous:
            self.put(sl, 'title', 'Именные результаты')
            self.put(sl, 'sub', f'{len(self.named_people)} из {N} участников')
        scope = f'именные участники — {len(self.named_people)} из {N}' if self.has_anonymous else f'все {N} назначенных участников'
        self.foot(sl, f'{scope}. Тест — балл, засчитанный платформой; сертификат: золотой — от 80%, '
                      'стандартный — 40–79%, ниже 40% — рекомендована пересдача. Самооценка: зеленый — от 80%, желтый — 65–79%, '
                      'красный — ниже 65%.' + (' NPS показан поименно, потому что в группе меньше 15 человек.' if N < 15 else ''))
        if N >= 15:
            pass   # при больших группах NPS поименно не показываем: колонку очищаем
        for s_ in self.slides('results'):
            if s_ is not sl:
                set_text(get(s_, 'foot'), text_of(get(sl, 'foot')))

    def _results_row(self, c, p):
        fem = is_fem(p['name'])
        cell_set(c[0], str(p['no']), INK, True); cell_set(c[1], short_name(p['name']), INK, False)
        if p['status'] == 'completed':
            cell_set(c[2], 'Завершила' if fem else 'Завершил', INK, False)
            cell_set(c[3], dmy(p['completed_at']), INK, False)
            if p['pct'] is not None:
                L = lvl(p['pct'], 'cert')
                cell_set(c[4], pct(p['pct']), COL[L], True)
                cell_set(c[5], {'g': 'Золотой', 'y': 'Стандартный', 'r': 'Пересдача'}[L], COL[L], True)
            else:
                cell_set(c[4], '—', LGREY); cell_set(c[5], '—', LGREY)
        elif p['status'] == 'in_progress':
            cell_set(c[2], 'В процессе', ORANGE, True)
            cell_set(c[3], 'остался тест' if p['last_module'] == 10 else f'на модуле {p["last_module"] + 1} из 10', INK2, False)
            cell_set(c[4], '—', LGREY); cell_set(c[5], '—', LGREY)
        else:
            cell_set(c[2], 'Не приступила' if fem else 'Не приступил', RED, True)
            cell_set(c[3], '—', LGREY); cell_set(c[4], '—', LGREY); cell_set(c[5], '—', LGREY)
        if p['self'] is not None:
            cell_set(c[6], pct(p['self']), COL[lvl(R(p['self']))], True)
        else:
            cell_set(c[6], '—', LGREY, False)
        if p['nps'] is not None and self.M['N'] < 15:
            v = p['nps']; role = 'промоутер' if v >= 9 else ('нейтрал' if v >= 7 else 'критик')
            cell_set(c[7], f'{v} · {role}', {'промоутер': GREEN, 'нейтрал': GREY, 'критик': RED}[role], True)
        else:
            cell_set(c[7], '—', LGREY, False)

    def nps(self):
        M = self.M; n = M['nps']
        if not n or n['n'] < MIN_METRIC_N:
            self.drop('nps'); return
        sl = self.S('nps')
        sc = ('+' if n['score'] > 0 else '') + str(n['score']).replace('-', '−')
        self.put(sl, 'title', self.t('nps', 'title') or f'NPS {sc}: курс готовы рекомендовать {n["pro"]} из {n["n"]}')
        self.put(sl, 'base_line', f'из {n["n"]} ответивших · {M["snap_txt"]}')
        replace_picture(sl, get(sl, 'chart_nps'), self.chart('chart_nps.png'))
        replace_picture(sl, get(sl, 'chart_nps_dist'), self.chart('chart_nps_dist.png'))
        for k in ('pro', 'pas', 'det'):
            self.put(sl, f'G03_{k}_pct', f'{n[k]} из {n["n"]}')
            tr = get(sl, f'G03_{k}_track'); b = get(sl, f'G03_{k}_bar')
            b.width = max(int(tr.width * n[k] / n['n']), C(0.2))
        if n['n'] < MIN_PERCENT_N:
            self.put(sl, 'title', f'Готовность рекомендовать курс: {n["pro"]} из {n["n"]} ответивших')
            self.put(sl, 'so_what', f'Промоутеры — {n["pro"]}, нейтралы — {n["pas"]}, критики — {n["det"]}.')
            for shape in list(sl.shapes):
                if shape.name.startswith('scale_') or shape.name in {
                    'static_555', 'static_557', 'static_558', 'static_559', 'static_561',
                    'static_562', 'static_563', 'static_566', 'static_567', 'static_568',
                    'static_570', 'static_571', 'static_572',
                }:
                    rm(shape)
            self.foot(sl, 'число ответивших по каждой категории')
            return
        # строка шкалы с текущим NPS: обводка переносится, отметка ставится в нее
        row = 1 if n['score'] >= 71 else (2 if n['score'] >= 31 else (3 if n['score'] >= 1 else 4))
        cur = [i for i in (1, 2, 3, 4) if get(sl, f'scale_row{i}')._element.spPr.find('a:ln/a:solidFill', NS) is not None]
        if cur and cur[0] != row:
            a_, b_ = get(sl, f'scale_row{cur[0]}')._element.spPr, get(sl, f'scale_row{row}')._element.spPr
            la, lb = a_.find('a:ln', NS), b_.find('a:ln', NS)
            ca, cb = copy.deepcopy(la), copy.deepcopy(lb)
            la.getparent().replace(la, cb); lb.getparent().replace(lb, ca)
            fa = [e for e in a_ if e.tag in (f'{{{A}}}solidFill', f'{{{A}}}noFill')]
            fb = [e for e in b_ if e.tag in (f'{{{A}}}solidFill', f'{{{A}}}noFill')]
            if fa and fb:
                ea, eb = copy.deepcopy(fa[0]), copy.deepcopy(fb[0])
                a_.replace(fa[0], eb); b_.replace(fb[0], ea)
        mk = get(sl, 'scale_mark'); r_ = get(sl, f'scale_row{row}')
        mk.top = r_.top + (r_.height - mk.height) // 2
        self.put(sl, 'scale_mark', sc)
        self.put(sl, 'so_what', self.t('nps', 'so_what'))
        if n['old'] and n['new']:
            sc_note = f'Шкала: у {n["old"]} ответивших — 10, 9, 7 или 6, у {n["new"]} — от 0 до 10 (вопрос изменили в сентябре).'
        elif n['old']:
            sc_note = 'Шкала: все ответившие выбирали из оценок 10, 9, 7 или 6 (вопрос изменили в сентябре, после прохождения курса группой).'
        else:
            sc_note = 'Шкала ответа — от 0 до 10.'
        set_text(get(sl, 'foot'), sc_note + (' Поименно — на слайде {s:results}.' if M['N'] < 15 and self.named_people else ''))

    def test(self):
        M = self.M
        if M['test_n'] < MIN_METRIC_N or M['test_avg'] is None:
            for k in ('test', 'test_tools', 'zones', 'hard', 'matrix'):
                self.drop(k)
            return
        if M.get('tool_test_n', 0) < MIN_METRIC_N or not M.get('tool_test'):
            for key in ('test_tools', 'zones', 'hard', 'matrix'):
                self.drop(key)
        sl = self.S('test'); c = M['cert']; n = M['test_n']
        avg = comma(M['test_avg']) + '%'
        title = f'Финальный тест: средний балл {avg}'
        if n == M['done'] and c['gold'] + c['std'] == n:
            title += ', сертификат у всех'
        self.put(sl, 'title', self.t('test', 'title') or title)
        self.put(sl, 'base_line', f'по {n} {plural(n, "участнику", "участникам", "участникам")}, выполнившим финальный тест · {M["snap_txt"]}')
        replace_picture(sl, get(sl, 'chart_gauge'), self.chart('chart_gauge.png'))
        self.put(sl, 'gauge_value', avg); run_color(get(sl, 'gauge_value'), COL[lvl(M['test_avg'], 'group')])
        self.put(sl, 'so_what', self.t('test', 'so_what'))
        for k, v in (('ge80', c['gold']), ('40_79', c['std']), ('lt40', c['retake'])):
            self.put(sl, f'F04_{k}_value', f'{v} из {n} чел.')

    def tools_bars(self, key, vals, code):
        sl = self.S(key)
        order = sorted(range(10), key=lambda i: (-vals[i], i))
        for k, i in enumerate(order, 1):
            v = R(vals[i]); L = lvl(v)
            self.put(sl, f'row{k:02d}_name', self.TOOLS[i])
            self.put(sl, f'row{k:02d}_value', f'{v}%'); run_color(get(sl, f'row{k:02d}_value'), RED if L == 'r' else INK)
            b = get(sl, f'row{k:02d}_bar'); tr = get(sl, f'row{k:02d}_track')
            fill(b, COL[L]); b.width = max(int(tr.width * v / 100), C(0.3))
        return sl, order

    def test_tools(self):
        M = self.M
        if not self.slides('test_tools'):
            return
        TT = M['tool_test']
        sl, order = self.tools_bars('test_tools', TT, 'S04')
        T = self.TOOLS
        strong = self.t('test_tools', 'strong') or ', '.join(f'{T[i].lower() if k else T[i]} — {R(TT[i])}%' for k, i in enumerate(order[:2]))
        weak = self.t('test_tools', 'weak') or ', '.join(f'{T[i].lower() if k else T[i]} — {R(TT[i])}%' for k, i in enumerate(order[::-1][:3]))
        self.put(sl, 'S04_strong', strong); self.put(sl, 'S04_weak', weak)
        self.put(sl, 'sub', self.t('test_tools', 'sub') or 'Результаты по подтвержденным работам'); self.put(sl, 'so_what', self.t('test_tools', 'so_what'))
        place(get(sl, 'so_what'), h=18.9 - cm(get(sl, 'so_what').top))
        self.foot(sl, f'база — {M["tool_test_n"]} {plural(M["tool_test_n"], "участник", "участника", "участников")}, выполнивших тест. '
                      'Балл по инструменту — доля набранных баллов в 3 кейсах и 1 алгоритме этого инструмента. '
                      'Цвет: зеленый — от 80%, желтый — 65–79%, красный — ниже 65%.')

    def self_slide(self):
        M = self.M
        if M['self_n'] < MIN_METRIC_N or not M['tool_self'] or any(
            sum(bool(p.get('self_t')) and p['self_t'][i] is not None for p in self.people) < MIN_METRIC_N
            for i in range(len(self.TOOLS))
        ):
            for k in ('self', 'zones', 'selfq'):
                self.drop(k)
            return
        sl, order = self.tools_bars('self', M['tool_self'], 'I04')
        self.put(sl, 'T23_value', f'{M["self_n"]} из {M["done"]}')
        self.put(sl, 'T23_label', 'завершивших прошли опрос' if M['self_n'] < M['done'] else 'участников прошли опрос — все, кто завершил курс')
        self.put(sl, 'sub', self.t('self', 'sub')); self.put(sl, 'so_what', self.t('self', 'so_what'))
        place(get(sl, 'so_what'), h=18.9 - cm(get(sl, 'so_what').top))
        self.foot(sl, f'база — {M["self_n"]} {plural(M["self_n"], "участник", "участника", "участников")}, прошедших опрос; '
                      'пропущенные вопросы не учитываются. Цвет: зеленый — от 80%, желтый — 65–79%, красный — ниже 65%. '
                      'Вопросы — на слайдах {r:selfq}.')

    def zones(self):
        M = self.M
        if not self.slides('zones'):
            return
        paired = [person for person in self.people if person.get('tool_test') and person.get('self_t')]
        if any(sum(person['self_t'][i] is not None for person in paired) < MIN_METRIC_N
               for i in range(len(self.TOOLS))):
            self.drop('zones')
            return
        sl = self.S('zones'); T = self.TOOLS
        bases = [[p for p in paired if p['self_t'][i] is not None] for i in range(len(T))]
        paired_test = [st.mean(p['tool_test'][i] for p in base) for i, base in enumerate(bases)]
        paired_self = [st.mean(p['self_t'][i] for p in base) for i, base in enumerate(bases)]
        TT = [R(x) for x in paired_test]; SS = [R(x) for x in paired_self]
        order = sorted(range(10), key=lambda i: (-paired_test[i], i))
        strong, mid, weak = order[:5], order[5:7], order[7:]
        tm = [0, 1, 2, 2, 2, 2, 2, 1, 2, 2, 1, 2, 2, 2]
        names = ['Инструмент', 'Устойчивые зоны'] + [T[i] for i in strong] + ['Средний уровень'] + [T[i] for i in mid] + \
                ['Приоритеты развития'] + [T[i] for i in weak]
        set_text(get(sl, 'col_name'), names, tm)
        idx = strong + mid + weak; pos = [2, 3, 4, 5, 6, 8, 9, 11, 12, 13]

        def col(slot, vals, header, colored):
            seq = [header, ''] + vals[0:5] + [''] + vals[5:7] + [''] + vals[7:10]
            set_text(get(sl, slot), seq, tm)
            s_ = get(sl, slot)
            for k, pi in enumerate(pos):
                run_size(s_, 14, para=pi)
                if colored:
                    run_color(s_, COL[lvl(colored[k])], para=pi, bold=True)
                else:
                    run_color(s_, INK, para=pi, bold=True)
            run_size(s_, 12, para=0)
        col('col_test', [f'{TT[i]}%' for i in idx], 'Тест', [TT[i] for i in idx])
        col('col_self', [f'{SS[i]}%' for i in idx], 'Самооценка', [SS[i] for i in idx])
        col('col_diff', [signed(SS[i] - TT[i]) for i in idx], 'Разница', None)
        good = [i for i in range(10) if abs(SS[i] - TT[i]) <= 10]
        bad = [i for i in range(10) if SS[i] - TT[i] < -10]
        over = [i for i in range(10) if SS[i] - TT[i] > 10]
        SHORT_T = ['цели', 'делегирование', 'развитие', 'обратная связь', 'планирование', 'отклонения', 'улучшения', 'совещания',
                   'визуальное управление', 'итоги']
        fmt = lambda L: ' · '.join(f'{SHORT_T[i]} {signed(SS[i] - TT[i])}' for i in sorted(L, key=lambda i: SS[i] - TT[i])) or 'нет'
        paras = [['Как читать разницу'],
                 ['Близкие значения:', ' от −10 до +10 п. п.'], [fmt(good)], ['Разница между шкалами невелика'],
                 ['Самооценка ниже:', ' более чем на 10 п. п.'], [fmt(bad)], ['Стоит уточнить, что мешает применять инструмент'],
                 ['Самооценка выше более чем на 10 п. п.'], [fmt(over)], ['Стоит разобрать ошибки в заданиях теста']]
        lg = get(sl, 'legend')
        tmpl_runs = lg.text_frame._txBody.findall('a:p', NS)
        # абзацы-образцы: 0 заголовок, 1 «Хорошо», 2 серый список, 3 текст, 4 «Плохо», 7 «выше»
        set_text(lg, [[p[0]] if len(p) == 1 else p for p in paras], [0, 1, 2, 3, 4, 2, 3, 7, 2, 3])
        for pi in (1, 4):
            run_color(lg, GREEN if pi == 1 else RED, para=pi, run=0, bold=True)
            run_color(lg, INK, para=pi, run=1, bold=True)
        hl = shape_text_height(lg)
        place(lg, h=hl + 0.1)
        if M.get('weak3'):
            n = M['tool_test_n']
            lines = [f'{c} из {n} — {T[i].lower()}' for i, c in M['weak3'][:3]]
            w3 = get(sl, 'weak3')
            set_text(w3, ['Чаще всего в тройке слабейших по итогам финального теста:'] + lines, [0, 1, 1, 1])
            hw = shape_text_height(w3)
            y = max(cm(lg.top) + hl + 0.5, 18.9 - hw)
            place(w3, y=y, h=hw + 0.05)
            if cm(lg.top) + hl + 0.5 + hw > 19.0:
                WARN.append('Сопоставление: блок «Как читать разницу» не помещается вместе с тройкой слабейших')
        self.put(sl, 'sub', self.t('zones', 'sub'))
        self.foot(sl, f'По каждому инструменту сопоставлены результаты одних и тех же участников. База: '
                      f'{min(map(len, bases))}–{max(map(len, bases))} чел.  Устойчивые зоны — пять инструментов с наибольшим баллом теста, приоритеты — три с наименьшим. '
                      'Разница — самооценка минус тест, п. п. Тест измеряет ответы на задания, самооценка — сообщенные изменения в работе.')

    def practice(self):
        M = self.M; sl = self.S('practice')
        self.put(sl, 'sub', self.t('practice', 'sub') or 'Открытия упражнений и начало диалогов')
        for t, x in enumerate(M['prac'], 1):
            b = x['base']
            self.put(sl, f'row{t:02d}_name', self.TOOLS[t - 1])
            self.put(sl, f'row{t:02d}_ai_open', f'{x["ai_open"]} из {b}')
            self.put(sl, f'row{t:02d}_ai_started', f'{x["ai_started"]} из {b}')
            self.put(sl, f'row{t:02d}_game', f'{x["game"]} из {b}')
            g_ = x['gtime'] if x.get('gtime_n', 0) >= MIN_METRIC_N else None
            self.put(sl, f'row{t:02d}_gtime', '—' if g_ is None else ('30+ мин' if g_ >= 29.99 else f'{R(g_)} мин'))
        self.put(sl, 'K06_note', self.t('practice', 'K06_note') or
                 f'Ответы участников есть в {M["ai_answered"]} из {M["ai_opens"]} открытий ИИ-упражнений')
        self.foot(sl, 'открыли — открыт хотя бы один урок этого типа в модуле, база — дошедшие до модуля; начали диалог — есть '
                      'реплика участника. Тренажеры: открытие и время (медиана; 30+ — 30 мин и дольше).')

    def ai(self):
        tpl = self.S('ai_ex')
        bases = {(row['lesson'], row['block']): row['n'] for row in self.M.get('ai_exercise_bases', [])}
        exs = [ex for ex in self.T.get('ai_exercises', [])
               if bases.get((ex.get('lesson'), ex.get('block')), 0) >= MIN_METRIC_N
               and ex.get('coding_complete') is True
               and ex.get('rows')
               and all(row.get('respondent_n', 0) >= MIN_METRIC_N for row in ex['rows'])]
        if not exs:
            self.drop('ai_ex'); return
        slides_ = [tpl]
        for _ in exs[1:]:
            slides_.append(dup_slide(self.prs, tpl, after=slides_[-1]))
        for s_, ex in zip(slides_, exs):
            if self.has_anonymous:
                ex = copy.deepcopy(ex)
                for question in ex.get('rows', []):
                    for item in question.get('a', []):
                        if isinstance(item, dict):
                            item.pop('who', None)
            WARN.extend(AI.build(s_, ex, f'{self.DATA} · {ex.get("foot", "один диалог на участника; учитываем только слова участника, цитаты дословные, исправлены явные опечатки.")}'))

    def barriers(self):
        B = self.T.get('slides', {}).get('barriers')
        if not B or not B.get('rows') or B.get('respondent_n', 0) < MIN_METRIC_N:
            self.drop('barriers'); return
        sl = self.S('barriers')
        self.put(sl, 'sub', B.get('sub'))
        rows = B['rows']
        for i in range(1, 4):
            if i > len(rows):
                for part in ('box', 'name', 'q24', 'ai', 'total', 'quote'):
                    rm(get(sl, f'row{i}_{part}'))
                continue
            r = rows[i - 1]
            self.put(sl, f'row{i}_name', [r['name'], r.get('desc', '')])
            for k in ('q24', 'ai', 'total'):
                v = r.get(k)
                self.put(sl, f'row{i}_{k}', '—' if v in (None, 0, '') else str(v))
            self.put(sl, f'row{i}_quote', [f'«{r["quote"].strip("«»")}»', '' if self.has_anonymous else r.get('who', '')])
        self.put(sl, 'recs_text', B.get('recs'))
        self.put(sl, 'note', B.get('note'))
        # высоты строк по тексту: трудность с пояснением и цитата
        y = 4.8
        for i in range(1, min(3, len(rows)) + 1):
            nm, qt = get(sl, f'row{i}_name'), get(sl, f'row{i}_quote')
            h = max(3.05, shape_text_height(nm) + 0.35, shape_text_height(qt) + 0.45)
            dy = C(y) - get(sl, f'row{i}_box').top
            for part in ('box', 'name', 'q24', 'ai', 'total', 'quote'):
                get(sl, f'row{i}_{part}').top += dy
            place(get(sl, f'row{i}_box'), h=h); place(nm, h=h - 0.3); place(qt, h=h - 0.3)
            for part in ('q24', 'ai', 'total'):
                sh_ = get(sl, f'row{i}_{part}'); sh_.top = C(y + h / 2) - sh_.height // 2
            y += h + 0.25
        rt = get(sl, 'recs_text'); hr = max(1.6, shape_text_height(rt))
        place(get(sl, 'recs_box'), y=y, h=hr + 0.65); place(get(sl, 'recs_head'), y=y + 0.32); place(rt, y=y + 0.25, h=hr + 0.1)
        y += hr + 0.65 + 0.25
        nt = get(sl, 'note'); hn = shape_text_height(nt); place(nt, y=max(y, 19.0 - hn - 0.15), h=hn + 0.05)
        if y + hn > 19.3:
            WARN.append(f'Трудности: таблица не помещается на {y + hn - 19.3:.1f} см — сократить пояснения или цитаты')
        self.foot(sl, B.get('foot', ''))

    def voices(self):
        V = self.T.get('slides', {}).get('voices')
        authors = sum(bool(p.get('open', {}).get('22') or p.get('open', {}).get(22)
                           or p.get('open', {}).get('23') or p.get('open', {}).get(23))
                      for p in self.people)
        if authors < MIN_METRIC_N or not V or not V.get('cards'):
            self.drop('voices'); return
        sl = self.S('voices')
        self.put(sl, 'sub', V.get('sub'))
        cards = V['cards']
        for i in range(1, 5):
            if i > len(cards):
                for part in ('box', 'label', 'quote', 'sub', 'count'):
                    rm(get(sl, f'voice{i}_{part}'))
                continue
            c = cards[i - 1]
            self.put(sl, f'voice{i}_label', c['label']); self.put(sl, f'voice{i}_count', c['count'])
            self.put(sl, f'voice{i}_quote', f'«{c["quote"].strip("«»")}»'); self.put(sl, f'voice{i}_sub', '' if self.has_anonymous else c['who'])
        self.put(sl, 'so_what', V.get('so_what'))
        self.foot(sl, V.get('foot', ''))

    def recs(self):
        if self.T.get('report_kind') == 'interim':
            self.drop('recs')
            return
        Rr = self.T.get('slides', {}).get('recs', {})
        sl = self.S('recs')
        self.put(sl, 'sub', Rr.get('sub') or '')
        rows = Rr.get('rows', [])
        # высоты строк — по объему текста решения (12 pt), общая высота 4,5–19,4 см
        y0, y1, gap = 4.5, 19.35, 0.4
        need = []
        for r in rows:
            hb = text_height([P_(r['title'], 14, True), P_(r['body'], 12, False, INK, 4)], 18.5) + 0.45
            hl = text_height([P_(r['theme'], 14, True), P_(r['ref'], 12), P_(r['why'], 12)], 6.9) + 0.75
            need.append(max(hb, hl))
        avail = y1 - y0 - gap * (len(rows) - 1)
        if sum(need) > avail:
            WARN.append(f'Рекомендации: текст на {sum(need) - avail:.1f} см больше места — сократить решения')
        extra = max(0, avail - sum(need)) / max(1, len(rows))
        y = y0
        for i in range(1, 4):
            parts = ('lbox', 'rbox', 'theme', 'ref', 'why', 'title', 'body')
            if i > len(rows):
                for part in parts:
                    rm(get(sl, f'rec{i}_{part}'))
                continue
            r = rows[i - 1]; h = need[i - 1] + extra
            place(get(sl, f'rec{i}_lbox'), 1.3, y, 7.56, h); place(get(sl, f'rec{i}_rbox'), 9.2, y, 19.2, h)
            th = text_height([P_(r['theme'], 14, True)], 7.0)
            place(get(sl, f'rec{i}_theme'), 1.7, y + 0.17, 7.0, th + 0.05)
            place(get(sl, f'rec{i}_ref'), 1.7, y + 0.27 + th, 7.0, 0.5)
            place(get(sl, f'rec{i}_why'), 1.7, y + 0.82 + th, 6.9, h - 0.9 - th)
            place(get(sl, f'rec{i}_title'), 9.6, y + 0.17, 18.5, 0.7)
            hb_t = text_height([P_(r['title'], 14, True)], 18.5)
            place(get(sl, f'rec{i}_body'), 9.6, y + 0.17 + hb_t + 0.15, 18.5, h - hb_t - 0.4)
            self.put(sl, f'rec{i}_theme', r['theme']); self.put(sl, f'rec{i}_ref', r['ref'])
            self.put(sl, f'rec{i}_why', r['why']); self.put(sl, f'rec{i}_title', r['title']); self.put(sl, f'rec{i}_body', r['body'])
            for part, sz in (('why', 12), ('body', 12), ('ref', 12)):
                run_size(get(sl, f'rec{i}_{part}'), sz)
            y += h + gap
        self.foot(sl, 'каждая рекомендация опирается на данные слайдов отчета, указанных слева')
        place(get(sl, 'foot'), 1.3, 19.6, 25.5, 0.8)

    def matrix(self):
        M = self.M
        if not self.slides('matrix'):
            return
        if self.has_anonymous and not self.named_people:
            self.drop('matrix')
            return
        sl = self.S('matrix')
        self.put(sl, 'sub', self.t('matrix', 'sub'))

        def mcell(c, v, bold=False):
            if v is None:
                cell_set(c, '—', INK2, bold, fillc='')
            else:
                cell_set(c, str(R(v)), INK, bold, fillc=FILL[lvl(R(v))])

        def row(c, p):
            cell_set(c[0], str(p['no']), INK, True); cell_set(c[1], short_name(p['name']), INK, False)
            for t in range(10):
                mcell(c[2 + 2 * t], p['tool_test'][t] if p['tool_test'] else None)
                mcell(c[3 + 2 * t], p['self_t'][t] if p['self_t'] else None)
            mcell(c[22], p['pct'], True); mcell(c[23], p['self'], True)

        def group(c):
            cell_set(c[0], '', INK); cell_set(c[1], 'Группа', INK, True)
            for t in range(10):
                mcell(c[2 + 2 * t], M['tool_test'][t], True)
                mcell(c[3 + 2 * t], M['tool_self'][t] if M['tool_self'] else None, True)
            mcell(c[22], M['test_avg'], True); mcell(c[23], M['self_avg'], True)
        self.paged_table(sl, 'matrix_table', self.named_people, 12, row, header_rows=2, extra_rows=[group])
        for s_ in self.slides('matrix'):
            if self.has_anonymous:
                self.put(s_, 'sub', f'Именные участники — {len(self.named_people)} из {M["N"]}')
            self.foot_set(s_, f'тест — {M["tool_test_n"]} {plural(M["tool_test_n"], "участник", "участника", "участников")}, '
                              f'самооценка — {M["self_n"]}. Тест — доля набранных баллов в 3 кейсах и 1 алгоритме инструмента; '
                              'сам. — индекс самооценки по 2 вопросам инструмента (слайды {r:selfq}). Итог: тест — балл, засчитанный '
                              'платформой; сам. — индекс по всем 20 вопросам. Прочерк — участник не выполнил тест или не прошел опрос.')

    def foot_set(self, sl, text):
        set_text(get(sl, 'foot'), f'{self.DATA} · {text}')

    def hard(self):
        M = self.M
        if not self.slides('hard'):
            return
        sl = self.S('hard'); n = M['tool_test_n']
        excl = {(x[0], x[1]) for x in self.t('hard', 'exclude', [])}
        cs = [c for c in M['cases'] if (c['tool'], c['case']) not in excl]
        hard = cs[:3]
        pick = self.t('hard', 'easy')
        easy_all = sorted(cs, key=lambda c: (-c['avg'], c['qi']))
        easy = [c for c in easy_all if (c['tool'], c['case']) in {tuple(x) for x in pick}] if pick else easy_all[:3]
        for i, c in enumerate(hard, 1):
            self.put(sl, f'hard{i}_topic', f'{c["tool"]} · кейс {c["case"]}')
            self.put(sl, f'hard{i}_value', f'{comma(c["avg"])} из 6 в среднем · полный балл у {c["full"]} из {n}')
        for i, c in enumerate(easy, 1):
            self.put(sl, f'easy{i}_topic', f'{c["tool"]} · кейс {c["case"]}')
            self.put(sl, f'easy{i}_value', f'{comma(c["avg"])} из 6 в среднем · полный балл у {c["full"]} из {n}')
        rest = [c for c in easy_all if c['full'] == n and c not in easy]
        topics = lambda cases: ', '.join(dict.fromkeys(c['tool'].lower() for c in cases))
        insight = (f'В отдельных кейсах выше баллы по темам: {topics(easy)}. '
                   f'Для разбора ошибок подойдут кейсы по темам: {topics(hard)}.'
                   if hard and easy and max(c['avg'] for c in easy) > min(c['avg'] for c in hard) else
                   'По выбранным кейсам выраженной разницы в баллах нет.' if hard and easy else '')
        self.put(sl, 'sub', self.t('hard', 'sub') or '')
        self.put(sl, 'so_what', self.t('hard', 'so_what') or insight)
        self.foot(sl, f'база — {n} {plural(n, "участник", "участника", "участников")}, выполнивших тест. Кейс — до 6 баллов: по 3 за верно '
                      'выбранное лучшее и худшее решение.' +
                      (' Полный балл у всех также: ' + ', '.join(f'{c["tool"].lower()} · кейс {c["case"]}' for c in rest) + '.' if rest else ''))

    def selfq(self):
        M = self.M
        sls = self.slides('selfq')
        if not sls:
            return
        sq = [100 * a / b if b >= 3 * MIN_METRIC_N else None for a, b in M['self_q']]
        ns = M['self_n']
        subs = [self.t('selfq', 'sub1'), self.t('selfq', 'sub2')]
        for s_, tools, sub in zip(sls, (range(0, 5), range(5, 10)), subs):
            self.put(s_, 'sub', sub)
            rows = list(get(s_, 'selfq_table').table.rows)
            for k, t in enumerate(tools):
                for j in range(2):
                    v = sq[2 * t + j]
                    cell_set(rows[1 + 2 * k + j].cells[2], pct(v) if v is not None else '—', COL[lvl(R(v))] if v is not None else LGREY)
                v = M['tool_self'][t]
                cell_set(rows[1 + 2 * k].cells[3], pct(v), COL[lvl(R(v))], True)
            ex_t = 1
            got = M['self_q'][2][0] + M['self_q'][3][0]; mx = M['self_q'][2][1] + M['self_q'][3][1]
            self.foot(s_, f'база — {ns} {plural(ns, "участник", "участника", "участников")}, прошедших опрос. Каждый ответ дает 0–3 балла '
                          '(3 — «значительно», 2 — «стало лучше», 1 — «скорее да», 0 — «без изменений»). Индекс = набранные баллы / максимум: '
                          'по вопросу — 3 за каждый ответ, по инструменту — сумма максимумов по двум вопросам. '
                          'Вопросы с базой менее 5 ответов не показаны.'
                          + (f' Пример: {got} из {mx} = {pct(100 * got / mx)}.' if mx else ''))

    # ---------------------------------------------------------- номера слайдов в текстах
    def resolve_refs(self):
        nums = {}
        for i, s in enumerate(self.prs.slides, 1):
            nums.setdefault(slide_key(s), []).append(i)

        token = r'\{([ser]):([a-z_0-9]+)\}'
        refs = re.compile(token)
        reference = r'\{[ser]:[a-z_0-9]+\}'
        sequence = rf'{reference}(?:[\s,–—-]+{reference})*'
        labeled = re.compile(
            rf'(?P<separator>\s*·\s*)?(?P<label>(?:см\.\s*)?(?:на\s+)?'
            rf'слайд(?:ы|ах|е)?\s+)(?P<sequence>{sequence})',
            re.IGNORECASE,
        )

        def number(match):
            kind, key = match.groups()
            values = nums.get(key)
            if not values:
                if key not in self.template_slide_keys:
                    WARN.append(f'Ссылка на неизвестный слайд {key}')
                return ''
            if kind == 's':
                return str(values[0])
            if kind == 'e':
                return str(values[-1])
            return str(values[0]) if len(values) == 1 else f'{values[0]}–{values[-1]}'

        def resolve_label(match):
            original = match['sequence']
            fragments = []
            for group in re.split(r'\s*,\s*', original):
                values = list(dict.fromkeys(filter(None, map(number, refs.finditer(group)))))
                if values:
                    fragments.append('–'.join(values))
            if not fragments:
                return ''
            label = match['label']
            if len(fragments) == 1 and fragments[0].isdigit():
                label = re.sub(r'слайды', lambda m: m[0][:-1], label, flags=re.IGNORECASE)
                label = re.sub(r'слайдах', lambda m: m[0][:-2] + 'е', label, flags=re.IGNORECASE)
            return (match['separator'] or '') + label + ', '.join(fragments)

        slides = list(self.prs.slides)
        slide_reference = re.compile(r'(?:см\.\s*)?слайд\s+(\d+)(?![\d–—-])', re.IGNORECASE)
        visible_parts = {slide.part for slide in slides}
        for slide in self.prs.slides:
            for node in slide._element.iter(f'{{{A}}}t'):
                if node.text and '{' in node.text:
                    original = node.text
                    node.text = refs.sub(number, labeled.sub(resolve_label, original))
                    run = node.getparent()
                    if run.tag != f'{{{A}}}r':
                        continue
                    targets = {int(number(ref)) for ref in refs.finditer(original) if number(ref).isdigit()}
                    matches = [m for m in slide_reference.finditer(node.text) if int(m[1]) in targets]
                    if not matches:
                        continue
                    end = 0
                    for match in matches:
                        self.copy_reference_run(run, node.text[end:match.start()])
                        target = slides[int(match[1]) - 1]
                        copy_run = self.copy_reference_run(run, match[0])
                        properties = copy_run.get_or_add_rPr()
                        properties.set('u', 'none')
                        link = properties.add_hlinkClick(slide.part.relate_to(target.part, RT.SLIDE))
                        link.set('action', 'ppaction://hlinksldjump')
                        end = match.end()
                    self.copy_reference_run(run, node.text[end:])
                    run.getparent().remove(run)
            # Remove click targets to slides deleted by the report's eligibility rules.
            removed = set()
            for link in list(slide._element.iter(f'{{{A}}}hlinkClick', f'{{{A}}}hlinkMouseOver')):
                rel_id = link.get(f'{{{R_NS}}}id')
                rel = slide.part.rels.get(rel_id) if rel_id else None
                if rel and not rel.is_external and rel.reltype.endswith('/slide') and rel.target_part not in visible_parts:
                    link.getparent().remove(link)
                    removed.add(rel_id)
            for rel_id in removed:
                slide.part.drop_rel(rel_id)

    @staticmethod
    def copy_reference_run(run, text):
        if not text:
            return None
        result = copy.deepcopy(run)
        result.find('a:t', NS).text = text
        properties = result.get_or_add_rPr()
        for link in properties.findall('a:hlinkClick', NS):
            properties.remove(link)
        if properties.find('a:solidFill', NS) is None:
            properties.get_or_change_to_solidFill().get_or_change_to_srgbClr().set('val', INK)
        run.addprevious(result)
        return result

    # ---------------------------------------------------------- проверки
    def qc(self):
        bad = ('Фамилия И', 'дословная цитата', 'Вывод:', 'Рекомендация 1', 'Ромашка', 'Категория по ответам', 'N из M', 'см. слайды …')
        for i, s in enumerate(self.prs.slides, 1):
            for sh in s.shapes:
                if not sh.has_text_frame:
                    continue
                txt = text_of(sh)
                for b in bad:
                    if b in txt:
                        WARN.append(f'Слайд {i} ({slide_key(s)}): не заполнен слот {sh.name}: «{txt[:60]}»')
                        break
                if sh.name.startswith('static_') or not txt.strip() or sh.name in ('page',):
                    continue
                if sh.name == 'sub' and n_lines([(typo(txt), 16, False)], cm(sh.width) - 0.05) > 1 and slide_key(s) != 'ai_ex':
                    WARN.append(f'Слайд {i} ({slide_key(s)}): подзаголовок в две строки — сократить до одной: «{txt[:70]}»')
                    continue
                paras = []
                for p in sh.text_frame.paragraphs:
                    runs = [(r.text, (r.font.size.pt if r.font.size else 14), bool(r.font.bold), INK) for r in p.runs if r.text]
                    sb = p.space_before.pt if p.space_before is not None else 0
                    paras.append((runs, sb))
                need = text_height(paras, cm(sh.width) - 0.05) if sh.width else 0
                if sh.name in ('foot', 'note'):
                    if cm(sh.top) + need > 20.9:
                        WARN.append(f'Слайд {i} ({slide_key(s)}): сноска не помещается внизу слайда — сократить')
                    continue
                if need > cm(sh.height) + 0.35 and sh.name not in ('panel_text',):
                    WARN.append(f'Слайд {i} ({slide_key(s)}): текст в {sh.name} ~{need:.1f} см при высоте {cm(sh.height):.1f} см')

    def run(self, charts_dir):
        self.charts_dir = charts_dir
        for f in (self.title, self.main, self.passport, self.people_slide, self.status, self.funnel, self.pace,
                  self.time, self.results, self.nps, self.test, self.test_tools, self.self_slide, self.zones, self.practice,
                  self.ai, self.barriers, self.voices, self.recs, self.matrix, self.hard, self.selfq):
            f()
        self.measure()
        self.resolve_refs()
        normalize_presentation_text(self.prs)
        self.qc()


def normalize_presentation_text(prs):
    # Text runs also live in tables, groups, layouts, masters and notes.
    for part in prs.part.package.iter_parts():
        if isinstance(part, XmlPart):
            for node in part._element.iter(f'{{{A}}}t'):
                if node.text:
                    node.text = normalize_yo(node.text)
    properties = prs.core_properties
    for name in ('title', 'subject', 'keywords', 'comments', 'category'):
        setattr(properties, name, normalize_yo(getattr(properties, name)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('template'); ap.add_argument('metrics'); ap.add_argument('texts'); ap.add_argument('out')
    ap.add_argument('--charts', default=None)
    a = ap.parse_args()
    M = json.load(open(a.metrics, encoding='utf-8')); T = json.load(open(a.texts, encoding='utf-8'))
    charts = a.charts or os.path.join(os.path.dirname(os.path.abspath(a.out)), 'charts')
    info = CH.build_all(M, charts)
    prs = Presentation(a.template)
    rep = Report(prs, M, T, info)
    prs.core_properties.title = f'Отчет СПР для {T["client"]}'
    rep.run(charts)
    renumber_parts(prs)
    prs.save(a.out)
    print('saved', a.out, len(prs.slides), 'слайдов')
    if WARN:
        print('\nПРОВЕРИТЬ:')
        for w in WARN:
            print(' -', w)


if __name__ == '__main__':
    main()
