#!/usr/bin/env python3
"""
Метрики отчета СПР по выгрузке samolov.com — для любой организации.

  python3 spr_metrics.py RAW_DIR --snap 2026-10-19T15:00+03:00 [--exclude "Фамилия"] [--overrides overrides.json]
                         --out metrics.json --dialogs dialogs.json

RAW_DIR (сохраняются из инструментов samolov.com, см. spr-pipeline.md):
  course.json       get_course_structure(course_id)
  engagement.json   get_engagement_report_data(org_id)
  assign.json       list_assignments(org_id)                 — все назначения, включая «new» (не приступившие)
  lp_<aid>.json     list_lesson_progress(assignment_id)      — ответы опроса, NPS, переписка ИИ; если файла нет,
                                                               берутся отметки уроков из engagement.json (без ответов)
  exam_scores.json  {"scores": {aid: [40 баллов в порядке final_exam.questions]}} из get_exam_score

Правила (единый словарь метрик, решения 07–16.10.2026):
  * балл теста и сертификат — exam_score_percent из list_assignments (то, что видит участник); баллы по заданиям — get_exam_score;
  * события позже среза не учитываются;
  * доходимость — от назначенных; наблюдатели (--exclude) исключаются из всех метрик;
  * самооценка: 0–3 балла за ответ, индекс = сумма / (3 × число отвеченных вопросов);
  * NPS: до 18.09.2026 11:27 UTC вопрос имел шкалу 10, 9, 7, 6; после — 0–10;
  * время урока = последнее действие − открытие, не больше 30 мин; меньше 15 с — «пролистал».
"""
import argparse
import collections
import datetime as dt
import json
import os
import statistics as st

TOOLS = ['Диалог о целях', 'Делегирование', 'Развитие подчиненных', 'Обратная связь', 'Личное планирование',
         'Работа с отклонениями', 'Непрерывные улучшения', 'Эффективное совещание', 'Визуальное управление',
         'Диалог о результатах']
SURVEY_LESSON = '4O3hN8sWpQ'
SURV_Q = ['gmQYF9dixp', 'Dqb2TMY9IK', 'J2Xd1fOOm5', 'tXxWrmkbPf', 'X3C_3OBMs2', 'rDRSMmKkix', 'RvLffh7zes', 'XGGZ_OoZVV',
          '6xs5DdtLZX', 'eIapFoVMcM', 'Y-2LMvekh3', 'Sic59b7xE-', 'KLi8RlhyVw', 'dwFm0Y76Dz', '-ctuvFEPMG', 'x7XNS14C7q',
          'JCmh6DDeRg', 'n4JVyc-cs6', 'Y5C3EIxIeY', '2wVgh2opjk']
SELF_QUESTIONS = [
    'Насколько более структурированным стал процесс постановки целей в вашей работе?',
    'В какой степени вам стало проще формулировать измеримые и понятные цели (SMART, OKR)?',
    'Насколько чаще вы стали делегировать задачи?',
    'Стали ли вы ставить более ясные задачи перед подчиненными?',
    'Насколько системным стал ваш подход к развитию сотрудников через рабочие задачи?',
    'В какой степени вы стали чаще использовать инструменты развития (постановка задач для профессионального рост, поддержка обучения)?',
    'Как изменилась регулярность предоставления вами конструктивной обратной связи сотрудникам?',
    'В какой степени вам стало проще давать развивающую обратную связь?',
    'Насколько повысилась ваша личная эффективность в управлении задачами и временем?',
    'В какой степени вам стало проще расставлять приоритеты?',
    'Насколько более системным стал подход к выявлению и анализу отклонений?',
    'В какой степени вам стало проще находить причины проблем и устранять их?',
    'Заметили ли вы улучшения в результатах или рабочем процессе после оптимизации?',
    'В какой степени повысилось внимание к оптимизации процессов в вашей работе?',
    'Насколько более структурированными стали проводимые вами совещания?',
    'В какой степени повысилась результативность совещаний?',
    'Насколько чаще вы стали использовать инструменты визуального управления (доски, канбан и др.)?',
    'В какой степени визуализация помогла упростить контроль и понимание рабочих процессов?',
    'Насколько более системным стал процесс подведения итогов работы и анализа результатов?',
    'В какой степени вам стало проще выявлять зоны для дальнейшего развития?']
NPS_Q = '95cutmFm1T'
NPS_CUT = dt.datetime(2026, 9, 18, 11, 27, tzinfo=dt.timezone.utc)
NPS_OLD = [10, 9, 7, 6]
OPEN_Q = {22: 'gguv0lcHJZ', 23: '5J9GajOVqV', 24: 'Qfby1YQbko'}
CAP, SKIM = 1800, 15
MSK = dt.timezone(dt.timedelta(hours=3))


def P(s):
    if not s:
        return None
    value = dt.datetime.fromisoformat(s.replace('Z', '+00:00'))
    return value if value.tzinfo is not None else value.replace(tzinfo=dt.timezone.utc)


def progress_at_cutoff(row, snap, historical):
    """Keep first-open evidence and discard activity that cannot be dated to the cut."""
    row = dict(row)
    updated = P(row.get('updated_at'))
    if updated is not None and updated > snap:
        row['status'] = 'started'
    histories = {}
    for block, messages in (row.get('ai_exercise_histories') or {}).items():
        confirmed = []
        for message in messages or []:
            sent = P(message.get('sent_at'))
            if (sent is not None and sent <= snap) or (
                sent is None and not historical and updated is not None and updated <= snap
            ):
                confirmed.append(message)
        if confirmed:
            histories[block] = confirmed
    row['ai_exercise_histories'] = histories
    return row


def load(p):
    return json.load(open(p, encoding='utf-8'))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('raw')
    ap.add_argument('--snap', required=True, help='момент среза, ISO с часовым поясом')
    ap.add_argument('--exclude', action='append', default=[], help='наблюдатель: часть ФИО или e-mail')
    ap.add_argument('--overrides', help='JSON: {"pct": {"ФИО": 81.0}, "position": {"ФИО": "должность"}}')
    ap.add_argument('--out', required=True)
    ap.add_argument('--dialogs')
    ap.add_argument('--historical', action='store_true',
                    help='не использовать текущие баллы, сертификаты и разбивку теста для исторического среза')
    a = ap.parse_args()
    raw = a.raw
    snap = dt.datetime.fromisoformat(a.snap)
    if snap.tzinfo is None:
        ap.error('--snap должен содержать часовой пояс')
    ov = load(a.overrides) if a.overrides else {}

    course = load(os.path.join(raw, 'course.json'))
    eng = load(os.path.join(raw, 'engagement.json'))
    asg = load(os.path.join(raw, 'assign.json'))['assignments']
    exam = load(os.path.join(raw, 'exam_scores.json'))['scores'] if os.path.exists(os.path.join(raw, 'exam_scores.json')) else {}
    users = {u['id']: u for u in eng['users']}
    eng_lessons = {x['id']: x['lessons'] for x in eng['assignments']}
    mods = course['modules']
    ltype, lmod, ltitle = {}, {}, {}
    for mi, m in enumerate(mods):
        for l in m['lessons']:
            lmod[l['id']] = mi; ltitle[l['id']] = l['title']
            ltype[l['id']] = 'game' if l['type'] == 'game' else ('ai' if l['title'].startswith('ИИ-') else 'theory')
    tool_mods = [mi for mi, m in enumerate(mods) if m['title'] in TOOLS]
    survey_mod = [mi for mi, m in enumerate(mods) if any(l['id'] == SURVEY_LESSON for l in m['lessons'])][0]

    people = []
    unknown_ai_lessons = collections.Counter()
    lessons_updated_after_cutoff = 0
    undated_survey_answers_excluded = 0
    for x in asg:
        if x['status'] == 'canceled' or (x.get('created_at') and P(x['created_at']) > snap):
            continue
        u = users.get(x['user_id'], {'name': f'user {x["user_id"]}', 'email': ''})
        name = ' '.join(u['name'].replace(' ', ' ').split())
        if any(e.lower() in (name + ' ' + (u.get('email') or '')).lower() for e in a.exclude):
            continue
        lp = os.path.join(raw, f'lp_{x["id"]}.json')
        prog = load(lp)['progress'] if os.path.exists(lp) else eng_lessons.get(x['id'], [])
        prog = [p for p in prog if P(p['created_at']) <= snap]
        late_lessons = [p for p in prog if P(p['updated_at']) > snap]
        lessons_updated_after_cutoff += len(late_lessons)
        late_completed = {p['lesson_id'] for p in late_lessons if p['status'] == 'completed'}
        prog = [progress_at_cutoff(p, snap, a.historical) for p in prog]
        byl = {p['lesson_id']: p for p in prog}
        unknown_ai_lessons.update(
            row['lesson_id'] for row in byl.values()
            if row['lesson_id'] not in ltype and row.get('ai_exercise_histories')
        )
        done_at = P(x.get('completed_at'))
        completed = x['status'] == 'completed' and done_at and done_at <= snap
        status = 'completed' if completed else ('in_progress' if prog else 'not_started')
        moddone = [bool(m['lessons']) and all(byl.get(l['id'], {}).get('status') == 'completed' for l in m['lessons']) for m in mods]
        possible_lessons = late_completed | {lid for lid, row in byl.items() if row['status'] == 'completed'}
        mod_uncertain = [
            not confirmed and bool(module['lessons'])
            and all(lesson['id'] in possible_lessons for lesson in module['lessons'])
            for module, confirmed in zip(mods, moddone)
        ]
        pct_ = ov.get('pct', {}).get(name, x.get('exam_score_percent')) if completed and not a.historical else None
        p = dict(aid=x['id'], anonymous=x['user_id'] == 0, name=name, email=u.get('email'), status=status,
                 position=ov.get('position', {}).get(name, ''),
                 first=min((p_['created_at'] for p_ in prog), key=P, default=None),
                 last=max((p_['updated_at'] for p_ in prog if P(p_['updated_at']) <= snap), key=P, default=None),
                 completed_at=x.get('completed_at') if completed else None,
                 deadline=x.get('deadline_at'), pct=pct_, cert=x.get('certificate_number') if completed and not a.historical else None,
                 tools_done=sum(moddone[mi] for mi in tool_mods), survey_done=moddone[survey_mod],
                 last_module=None, self=None, self_pts=None, self_t=None, nps=None, nps_old=None, open={},
                 tool_test=None, q=None, times=[])
        # последний полностью пройденный модуль-инструмент
        k = 0
        for i, mi in enumerate(tool_mods):
            if moddone[mi]:
                k = i + 1
            else:
                break
        p['last_module'] = k
        for p_ in prog:
            updated = P(p_['updated_at'])
            if updated > snap:
                continue
            d = (updated - P(p_['created_at'])).total_seconds()
            p['times'].append((p_['lesson_id'], d))
        sv = byl.get(SURVEY_LESSON) or {}
        ans = {}
        for key, answer in (sv.get('answers') or {}).items():
            answered_at = P(answer.get('answered_at'))
            if answered_at is None:
                if a.historical or key == NPS_Q or P(sv['updated_at']) > snap:
                    undated_survey_answers_excluded += 1
                    continue
            elif answered_at > snap:
                continue
            ans[key] = answer
        if ans:
            pts = [(3 - ans[q]['selected_indexes'][0]) if q in ans and ans[q].get('selected_indexes') else None for q in SURV_Q]
            got = [v for v in pts if v is not None]
            if got:
                p['self_pts'] = pts
                p['self'] = 100 * sum(got) / (3 * len(got))
                p['self_t'] = []
                for i in range(10):
                    v = [z for z in pts[2 * i:2 * i + 2] if z is not None]
                    p['self_t'].append(100 * sum(v) / (3 * len(v)) if v else None)
            if NPS_Q in ans and ans[NPS_Q].get('selected_indexes'):
                idx = ans[NPS_Q]['selected_indexes'][0]; when = P(ans[NPS_Q]['answered_at'])
                p['nps_old'] = when < NPS_CUT
                p['nps'] = NPS_OLD[idx] if p['nps_old'] else 10 - idx
            for k_, q in OPEN_Q.items():
                if q in ans and (ans[q].get('text') or '').strip():
                    p['open'][k_] = ans[q]['text'].strip()
        if completed and not a.historical and x['id'] in exam:
            q = exam[x['id']]
            p['q'] = q
            p['tool_test'] = [100 * sum(q[4 * i:4 * i + 4]) / 23 for i in range(10)]
        # ИИ-переписка
        p['_byl'] = byl
        p['_possible_tools_done'] = p['tools_done'] + sum(mod_uncertain[mi] for mi in tool_mods)
        p['_survey_uncertain'] = mod_uncertain[survey_mod]
        people.append(p)

    people.sort(key=lambda z: z['name'])
    for i, p in enumerate(people, 1):
        p['no'] = i

    M = dict(org=eng['organization']['name'], course=course['title'], snap=snap.isoformat(),
             snap_txt=snap.astimezone(MSK).strftime('%d.%m.%Y, %H:%M') + (':%02d' % snap.second if snap.second else '') + ' МСК',
             tools=TOOLS, self_questions=SELF_QUESTIONS)
    M['qa'] = {
        'exam_source': 'unavailable_for_historical_cutoff' if a.historical else 'provided_export',
        'unknown_ai_lesson_progress_counts': dict(unknown_ai_lessons),
        'lessons_updated_after_cutoff': lessons_updated_after_cutoff,
        'undated_survey_answers_excluded': undated_survey_answers_excluded,
    }
    N = len(people)
    done = [p for p in people if p['status'] == 'completed']
    started = [p for p in people if p['status'] != 'not_started']
    M.update(N=N, started=len(started), done=len(done),
             in_progress=[p['no'] for p in people if p['status'] == 'in_progress'],
             not_started=[p['no'] for p in people if p['status'] == 'not_started'])
    # даты проекта
    firsts = sorted((p['first'] for p in started if p['first']), key=P)
    dl = [p['deadline'] for p in people if p['deadline']]
    M['start'] = firsts[0] if firsts else None
    M['deadline'] = max(dl) if dl else None
    # шаги курса (от приступивших): 10 инструментов, оценка обучения, финальный тест
    fun = []
    for i in range(10):
        fun.append(sum(1 for p in started if p['tools_done'] > i))
    fun.append(sum(1 for p in started if p['survey_done']))
    fun.append(len(done))
    M['funnel'] = fun
    M['funnel_minimum'] = [
        any(p['tools_done'] <= i < p['_possible_tools_done'] for p in started)
        for i in range(10)
    ] + [any(p['_survey_uncertain'] for p in started), False]
    # тест
    tt = [p for p in done if p['tool_test']]
    M['test_n'] = len([p for p in done if p['pct'] is not None])
    M['test_completed_n'] = None if a.historical else M['test_n']
    M['test_avg'] = st.mean(p['pct'] for p in done if p['pct'] is not None) if M['test_n'] else None
    M['cert'] = dict(gold=sum(1 for p in done if p['pct'] is not None and p['pct'] >= 80),
                     std=sum(1 for p in done if p['pct'] is not None and 40 <= p['pct'] < 80),
                     retake=sum(1 for p in done if p['pct'] is not None and p['pct'] < 40))
    M['tool_test'] = [st.mean(p['tool_test'][i] for p in tt) for i in range(10)] if tt else None
    M['tool_test_n'] = len(tt)
    # самооценка: объединенные баллы
    ss = [p for p in people if p['self'] is not None]
    M['self_n'] = len(ss)
    if ss:
        def pooled(ix):
            got = [p['self_pts'][j] for p in ss for j in ix if p['self_pts'][j] is not None]
            return 100 * sum(got) / (3 * len(got)) if got else None
        M['tool_self'] = [pooled([2 * i, 2 * i + 1]) for i in range(10)]
        M['self_avg'] = pooled(range(20))
        M['self_q'] = [[sum(p['self_pts'][j] for p in ss if p['self_pts'][j] is not None),
                        3 * sum(1 for p in ss if p['self_pts'][j] is not None)] for j in range(20)]
    else:
        M['tool_self'] = M['self_avg'] = M['self_q'] = None
    # NPS
    nps = [p['nps'] for p in people if p['nps'] is not None]
    if nps:
        pro = sum(v >= 9 for v in nps); det = sum(v <= 6 for v in nps)
        M['nps'] = dict(n=len(nps), pro=pro, pas=len(nps) - pro - det, det=det, score=round(100 * (pro - det) / len(nps)),
                        dist={str(k): v for k, v in collections.Counter(nps).items()},
                        old=sum(1 for p in people if p['nps_old']), new=sum(1 for p in people if p['nps_old'] is False))
    else:
        M['nps'] = None
    # кейсы и алгоритмы
    if tt:
        cases = []
        for qi in range(40):
            if qi % 4 == 3:
                continue
            v = [p['q'][qi] for p in tt]
            cases.append(dict(tool=TOOLS[qi // 4], case=qi % 4 + 1, avg=st.mean(v), full=sum(x == 6 for x in v), qi=qi))
        M['cases'] = sorted(cases, key=lambda c: (c['avg'], c['qi']))
        # три слабейших инструмента у каждого участника
        cnt = collections.Counter()
        for p in tt:
            for i in sorted(range(10), key=lambda i: (p['tool_test'][i], i))[:3]:
                cnt[i] += 1
        M['weak3'] = sorted(([i, c] for i, c in cnt.items()), key=lambda z: (-z[1], z[0]))
    # время
    M['time_total'] = sorted(sum(min(d, CAP) for _, d in p['times']) / 3600 for p in done if p['times'])
    def med_type(tp):
        v, sk, n, participants = [], 0, 0, set()
        for p in done:
            for l, d in p['times']:
                if ltype.get(l) != tp:
                    continue
                n += 1
                if d < SKIM:
                    sk += 1; continue
                v.append(min(d, CAP))
                participants.add(p['aid'])
        M[f't_{tp}_n'] = len(participants)
        return [st.median(v) / 60 if v else None, sk, n]
    M['t_theory'], M['t_ai'], M['t_game'] = med_type('theory'), med_type('ai'), med_type('game')
    M['n_theory_lessons'] = sum(1 for t in ltype.values() if t == 'theory')
    ex_t = []          # время теста: от последнего действия в уроках до завершения курса (тест — последний шаг)
    for p in done:
        c = P(p['completed_at'])
        before = [P(p_['updated_at']) for p_ in p['_byl'].values() if P(p_['updated_at']) <= c]
        if before:
            d = (c - max(before)).total_seconds() / 60
            if 3 <= d <= 180:
                ex_t.append(d)
    M['t_exam'] = st.median(ex_t) if ex_t else None
    M['t_exam_n'] = len(ex_t)
    # темп
    M['first_dates'] = firsts
    M['done_dates'] = sorted((p['completed_at'] for p in done), key=P)
    M['dur_weeks'] = [(P(p['completed_at']) - P(p['first'])).days / 7 for p in done if p['first']]
    # практика по инструментам (база — дошедшие до модуля)
    prac, dialogs = [], []
    ai_opens = ai_ans = 0
    for t, mi in enumerate(tool_mods):
        ls = [l['id'] for l in mods[mi]['lessons']]
        ai = [l for l in ls if ltype[l] == 'ai']; gm = [l for l in ls if ltype[l] == 'game']
        base = [p for p in people if any(l in p['_byl'] for l in ls)]
        def started_ai(p):
            return any(any(m_['role'] == 'user' for h in (p['_byl'].get(l, {}).get('ai_exercise_histories') or {}).values() for m_ in h)
                       for l in ai)
        game_intervals = [(p['aid'], min((P(p['_byl'][l]['updated_at']) - P(p['_byl'][l]['created_at'])).total_seconds(), CAP))
              for p in base for l in gm if l in p['_byl'] and P(p['_byl'][l]['updated_at']) <= snap]
        gt = [duration for _, duration in game_intervals if duration >= SKIM]
        gtime_n = len({aid for aid, duration in game_intervals if duration >= SKIM})
        prac.append(dict(base=len(base), ai_open=sum(1 for p in base if any(l in p['_byl'] for l in ai)),
                         ai_started=sum(1 for p in base if started_ai(p)),
                         game=sum(1 for p in base if any(l in p['_byl'] for l in gm)),
                         gtime=st.median(gt) / 60 if gt else None, gtime_n=gtime_n))
        for ex_i, l in enumerate(ai, 1):
            for p in base:
                if l not in p['_byl']:
                    continue
                ai_opens += 1
                h = p['_byl'][l].get('ai_exercise_histories') or {}
                if any(m_['role'] == 'user' for msgs in h.values() for m_ in msgs):
                    ai_ans += 1
                for b, msgs in h.items():
                    dialogs.append(dict(no=p['no'], name=p['name'], tool=TOOLS[t], module=t + 1, exercise=ex_i, of=len(ai),
                                        lesson=l, block=b, msgs=[[m_['role'], m_['content']] for m_ in msgs]))
    exercise_people = collections.defaultdict(set)
    for dialog in dialogs:
        if any(role == 'user' for role, _ in dialog['msgs']):
            exercise_people[dialog['lesson'], dialog['block']].add(dialog['no'])
    M['ai_exercise_bases'] = [
        {'lesson': lesson, 'block': block, 'n': len(participants)}
        for (lesson, block), participants in sorted(exercise_people.items())
    ]
    M['prac'] = prac; M['ai_opens'] = ai_opens; M['ai_answered'] = ai_ans
    M['ai_exercises_per_tool'] = [sum(1 for l in m['lessons'] if ltype[l['id']] == 'ai') for m in (mods[i] for i in tool_mods)]
    # участники (без служебных полей)
    out = []
    for p in people:
        q = {k: v for k, v in p.items() if not k.startswith('_') and k != 'times'}
        q['time_h'] = sum(min(d, CAP) for _, d in p['times']) / 3600
        q['skim_share'] = (sum(1 for _, d in p['times'] if d < SKIM) / len(p['times'])) if p['times'] else None
        out.append(q)
    M['people'] = out
    json.dump(M, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if a.dialogs:
        json.dump(dialogs, open(a.dialogs, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if unknown_ai_lessons:
        print('ПРОВЕРИТЬ: записи ИИ вне структуры курса:', sum(unknown_ai_lessons.values()))
    print(f"{M['org']}: назначено {N}, приступили {len(started)}, завершили {len(done)}; тест {M['test_avg']}; "
          f"самооценка {M['self_avg']} ({M['self_n']}); NPS {M['nps']}; диалогов {len(dialogs)}")


if __name__ == '__main__':
    main()
