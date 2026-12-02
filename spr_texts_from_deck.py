#!/usr/bin/env python3
"""
Вытащить тексты (texts.json) из готового отчета СПР в формате v5 — например, из отчета, который
отредактировали в Google Slides (Файл → Скачать → PPTX). Нужен, чтобы перенести ручные правки текста
в пересборку отчета по свежим данным или проверить пайплайн на уже сданном отчете.

  python3 spr_texts_from_deck.py report.pptx texts.json --client "«Пример»"

Слайды находятся по заголовкам, фигуры — по положению на слайде (как в шаблоне v5).
Результат нужно просмотреть: поля, которых нет в отчете, остаются пустыми.
"""
import argparse
import json
import re
import sys

from pptx import Presentation

NB = ' '


def T(sh):
    return sh.text_frame.text.replace(NB, ' ').replace('\x0b', ' ').strip()


def paras(sh):
    return [p.text.replace(NB, ' ').replace('\x0b', ' ') for p in sh.text_frame.paragraphs]


def at(sl, x, y, tol=0.35):
    out = []
    for sh in sl.shapes:
        if sh.has_text_frame and T(sh) and abs(sh.left / 360000 - x) < tol and abs(sh.top / 360000 - y) < tol:
            out.append(sh)
    return out[0] if out else None


def texts_at(sl, xmin=0, xmax=99, ymin=0, ymax=99):
    out = []
    for sh in sl.shapes:
        if sh.has_text_frame and T(sh) and T(sh) != '‹#›':
            x, y = sh.left / 360000, sh.top / 360000
            if xmin <= x < xmax and ymin <= y < ymax:
                out.append(sh)
    return sorted(out, key=lambda s: (round(s.top / 360000, 1), s.left))


def sub_of(sl):
    """Подзаголовок-вывод: строка под заголовком (2,2–2,9 см)."""
    c = [s for s in texts_at(sl, ymin=2.1, ymax=3.0) if s.width / 360000 > 15]
    return T(c[0]) if c else None


def answer_items(sh):
    items = []
    for p in sh.text_frame.paragraphs:
        runs = [(r.text.replace(NB, ' '), bool(r.font.bold)) for r in p.runs if r.text]
        if not runs:
            continue
        txt = ''.join(t for t, _ in runs).strip()
        if all(b for _, b in runs):
            items.append({'h': txt}); continue
        m = re.match(r'^(.*?)(«.*»)\s*[—–-]\s*([А-ЯЁ][а-яё-]+\s[А-ЯЁ]\.\s?[А-ЯЁ]\.)\s*$', txt)
        if m:
            it = {'quote': m.group(2), 'who': m.group(3)}
            if m.group(1).strip():
                it['lead'] = m.group(1).strip()
            items.append(it); continue
        items.append(txt)
    return items


def ai_slide(sl):
    title = T([s for s in texts_at(sl, xmin=10, ymin=0.5, ymax=1.5)][0])
    m = re.match(r'(.+): упражнение (\d+) из (\d+)', title)
    left = [s for s in texts_at(sl, xmax=9.5) if s.height / 360000 > 10][0]
    P = left.text_frame.paragraphs
    lines = [p.text.replace(NB, ' ').replace('\x0b', ' ') for p in P]
    D = dict(tool=m.group(1), k=int(m.group(2)), n=int(m.group(3)))
    D['module'] = int(re.search(r'модуль (\d+)', lines[0], re.I).group(1))
    D['test_note'] = lines[1]
    i_how = next(i for i, l in enumerate(lines) if l.startswith('Как устроено'))
    i_chk = next(i for i, l in enumerate(lines) if l.startswith('Что проверяет'))
    D['how'] = lines[i_how + 1]
    D['checks'] = lines[i_chk + 1]
    terms, good = [], None
    for p in P[i_chk + 2:]:
        t = p.text.replace(NB, ' ')
        if t.startswith('Хороший ответ:'):
            good = t.split(':', 1)[1].strip()
        elif ' — ' in t and p.runs and p.runs[0].font.bold:
            a, b = t.split(' — ', 1); terms.append([a.strip(), b.strip()])
    D['terms'] = terms; D['good'] = good
    D['sub'] = sub_of(sl)
    head = [s for s in texts_at(sl, xmin=10, ymin=3.0, ymax=4.2)][0]
    hm = re.match(r'(.+?)\s*·\s*(\d+)', T(head))
    D['head'], D['dialogs'] = hm.group(1).strip(), int(hm.group(2))
    colq = [s for s in texts_at(sl, xmin=10, xmax=16, ymin=4.2, ymax=4.8)]
    D['col_q'] = paras(colq[0])[0].strip() if colq else 'Вопрос ИИ'
    qs = sorted([s for s in texts_at(sl, xmin=10, xmax=16, ymin=4.9) if s.top / 360000 < 18 and not T(s).startswith('Что это значит')],
                key=lambda s: s.top)
    ans = sorted([s for s in texts_at(sl, xmin=16, ymin=4.9) if s.top / 360000 < 18], key=lambda s: s.top)
    D['rows'] = [{'q': T(q), 'a': answer_items(a)} for q, a in zip(qs, ans)]
    mean = [s for s in texts_at(sl, xmin=10) if T(s).startswith('Что это значит')][0]
    D['meaning'] = ' '.join(paras(mean)[1:]).strip()
    return D


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('deck'); ap.add_argument('out'); ap.add_argument('--client', required=True)
    a = ap.parse_args()
    prs = Presentation(a.deck)
    S = {}
    ai = []
    for sl in prs.slides:
        hs = [T(s) for s in texts_at(sl, ymax=1.6)]
        h = ' '.join(hs)
        if re.search(r'упражнение \d+ из \d+', h):
            ai.append(ai_slide(sl)); continue
        for key, pat in (('main', 'Итоги обучения'), ('passport', 'Паспорт проекта'), ('people', 'Участники обучения'),
                         ('status', 'Курс завершили'), ('funnel', 'Прохождение курса по'), ('pace', 'Темп прохождения'),
                         ('time', 'Время на обучение'), ('results', 'Сводная таблица'), ('nps', 'NPS '), ('test', 'Финальный тест:'),
                         ('test_tools', 'финального теста по инструментам'), ('self', 'Самооценка изменений'),
                         ('zones', 'Сопоставление'), ('practice', 'Практика с ИИ'), ('barriers', 'Трудности'),
                         ('voices', 'Отзывы'), ('recs', 'Рекомендации'), ('matrix', 'каждый участник'),
                         ('hard', 'по кейсам'), ('selfq', 'Результаты самооценки')):
            if pat in h and key not in S or (key == 'selfq' and pat in h):
                S.setdefault(key, []).append(sl)
                break
    X = {}
    g = lambda k: S[k][0]
    # главный слайд
    sl = g('main')
    fs = [s for s in texts_at(sl, xmin=2, xmax=17.5, ymin=10.5, ymax=19) if len(paras(s)) >= 2]
    acts = [s for s in texts_at(sl, xmin=18, ymin=10.5, ymax=19.3)]
    X['main'] = dict(sub=sub_of(sl),
                     findings=[dict(head=paras(s)[0], text=paras(s)[1]) for s in fs],
                     actions=[dict(text=' '.join(paras(s)[:-1]).strip(), ref=paras(s)[-1].strip()) for s in acts])
    a04 = at(sl, 1.9, 6.5)
    if a04 and 'приступили' not in T(a04):
        X['main']['A04_base'] = T(a04)
    sl = g('passport')
    aud = at(sl, 20.0, 7.1)
    sl5 = g('people')
    X['status'] = dict(so_what=T(at(g('status'), 2.0, 15.5)))
    sl = g('funnel'); X['funnel'] = dict(sub=sub_of(sl), so_what=T(at(sl, 21.9, 13.8)))
    sl = g('pace'); X['pace'] = dict(sub=sub_of(sl), so_what=T(at(sl, 2.4, 15.5)),
                                     C02=paras(at(sl, 2.0, 6.5)), C03=paras(at(sl, 2.0, 9.2)), C04=paras(at(sl, 2.0, 11.8)))
    sl = g('time'); X['time'] = dict(sub=sub_of(sl), so_what=paras(at(sl, 2.0, 6.4)), D01_iqr=T(at(sl, 12.6, 7.1)))
    X['results'] = dict(sub=sub_of(g('results')))
    sl = g('nps'); X['nps'] = dict(so_what=T([s for s in texts_at(sl, xmin=12, ymin=17.6, ymax=18.5)][0]))
    sl = g('test'); X['test'] = dict(so_what=T(at(sl, 2.0, 12.6)))
    sl = g('test_tools'); X['test_tools'] = dict(sub=sub_of(sl), strong=T(at(sl, 20.8, 5.2)), weak=T(at(sl, 20.8, 8.8)),
                                                 so_what=T(at(sl, 20.8, 12.4)))
    sl = g('self'); X['self'] = dict(sub=sub_of(sl), so_what=T(at(sl, 20.8, 12.8)))
    X['zones'] = dict(sub=sub_of(g('zones')))
    X['practice'] = dict(sub=sub_of(g('practice')))
    sl = g('barriers')
    rows = []
    for y in (5.0, 8.3, 11.6):
        nm = at(sl, 1.8, y, 0.4)
        if not nm:
            continue
        vals = [T(s) for s in sorted(texts_at(sl, xmin=9, xmax=17, ymin=y, ymax=y + 2), key=lambda s: s.left)]
        q = at(sl, 17.2, y + 0.1, 0.5) or [s for s in texts_at(sl, xmin=17, ymin=y - 0.2, ymax=y + 2)][0]
        qp = paras(q)
        num = lambda v: None if v in ('—', '-', '') else int(v)
        rows.append(dict(name=paras(nm)[0], desc=' '.join(paras(nm)[1:]).strip(), q24=num(vals[0]), ai=num(vals[1]), total=num(vals[2]),
                         quote=qp[0], who=' '.join(qp[1:]).strip()))
    note = [s for s in texts_at(sl, ymin=17.5, ymax=19) if T(s).startswith('*')]
    foot = [s for s in texts_at(sl, ymin=19.2) if T(s).startswith('Данные')]
    X['barriers'] = dict(sub=sub_of(sl), rows=rows, recs=T([s for s in texts_at(sl, xmin=8, ymin=14.5, ymax=15.5)][0]),
                         note=T(note[0]) if note else None, foot=T(foot[0]).split(' · ', 1)[1] if foot else '')
    sl = g('voices')
    cards = []
    for x, y in ((1.8, 5.1), (15.6, 5.1), (1.8, 11.4), (15.6, 11.4)):
        lab = at(sl, x, y, 0.4)
        if not lab:
            continue
        qt = [s for s in texts_at(sl, xmin=x - 0.2, xmax=x + 13, ymin=y + 0.5, ymax=y + 3)]
        who = [s for s in texts_at(sl, xmin=x - 0.2, xmax=x + 13, ymin=y + 3, ymax=y + 5.5)]
        cnt = [s for s in texts_at(sl, xmin=x + 9, xmax=x + 13, ymin=y - 0.3, ymax=y + 0.4) if ' из ' in T(s)]
        cards.append(dict(label=T(lab), count=T(cnt[0]) if cnt else '', quote=T(qt[0]), who=T(who[0]) if who else ''))
    foot = [s for s in texts_at(sl, ymin=19.2) if T(s).startswith('Данные')]
    X['voices'] = dict(sub=sub_of(sl), cards=cards, so_what=T([s for s in texts_at(sl, xmin=8, ymin=17.4, ymax=18.5)][0]),
                       foot=T(foot[0]).split(' · ', 1)[1] if foot else '')
    sl = g('recs')
    rr = []
    lefts = sorted([s for s in texts_at(sl, xmax=9, ymin=4) if s.width / 360000 > 6 and s.height / 360000 < 1.0
                    and not T(s).startswith('слайд') and not T(s).startswith('Данные')], key=lambda s: s.top)
    for th in lefts:
        y = th.top / 360000
        ref = [s for s in texts_at(sl, xmax=9, ymin=y + 0.4, ymax=y + 1.3) if T(s).startswith('слайд')][0]
        why = [s for s in texts_at(sl, xmax=9, ymin=y + 0.9, ymax=y + 2) if not T(s).startswith('слайд')][0]
        rt = [s for s in texts_at(sl, xmin=9, ymin=y - 0.3, ymax=y + 0.4)][0]
        rb = [s for s in texts_at(sl, xmin=9, ymin=y + 0.4, ymax=y + 1.5)][0]
        rr.append(dict(theme=T(th), ref=T(ref), why=T(why), title=T(rt), body=T(rb)))
    X['recs'] = dict(sub=sub_of(sl), rows=rr)
    X['matrix'] = dict(sub=sub_of(g('matrix')))
    sl = g('hard')
    X['hard'] = dict(sub=sub_of(sl), so_what=T([s for s in texts_at(sl, xmin=8, ymin=13, ymax=14.5)][0]))
    sq = S.get('selfq', [])
    X['selfq'] = dict(sub1=T([s for s in texts_at(sq[0], ymin=2.2, ymax=3)][0]) if sq else None,
                      sub2=T([s for s in texts_at(sq[1], ymin=2.2, ymax=3)][0]) if len(sq) > 1 else None)
    out = dict(client=a.client, report_kind='final',
               audience_gen=T(aud) if aud else '', audience=T(at(sl5, 2.0, 8.6)) if at(sl5, 2.0, 8.6) else '',
               group_gen=re.sub(r'^Участники обучения:\s*\d+\s*', '', T(texts_at(sl5, ymax=1.6)[0])),
               slides=X, ai_exercises=ai)
    json.dump(out, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('saved', a.out, 'ИИ-упражнений:', len(ai))


if __name__ == '__main__':
    main()
