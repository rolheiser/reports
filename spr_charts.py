"""Графики отчета СПР v5 (PNG 300 dpi, прямые углы, палитра КК + желтый).

Размеры картинок совпадают с размерами фигур в шаблоне v5:
  chart_pace 16,4 × 12,9 см · chart_nps 5,8 × 5,8 · chart_nps_dist 13,6 × 4,6 · chart_gauge 7,4 × 4,4
"""
import datetime as dt
import os

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.patches import Rectangle, Wedge

from spr_metrics import MSK, P

CM = 1 / 2.54
DPI = 300
ORANGE, BLUE, INK, INK2, GRID = '#FE9204', '#1A659E', '#121212', '#555555', '#D6DDE6'
GREEN, MID, LO, NEUTRAL, GAUGE_TRACK = '#67AD41', '#F3BF20', '#E05D4F', '#D5D9DF', '#FFFFFF'
MONTHS = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь']

for d in (os.path.expanduser('~/.fonts'), '/root/.fonts'):
    if os.path.isdir(d):
        for p in os.listdir(d):
            if p.lower().endswith(('.ttf', '.otf')):
                fm.fontManager.addfont(os.path.join(d, p))
plt.rcParams.update({'font.family': 'Commissioner', 'font.size': 12, 'axes.edgecolor': GRID,
                     'xtick.color': INK2, 'ytick.color': INK2})


def _save(fig, path, **kw):
    fig.savefig(path, transparent=True, **kw)
    plt.close(fig)


def pace_bins(done_dates, start, snap):
    """Правило шага (решение 08.10.2026): если от старта до последнего завершения больше 4 недель — недели,
    иначе — дни. Подпись — дата начала периода. Возвращает (labels, counts, unit)."""
    s0 = P(start).astimezone(MSK).date()
    dates = [P(value).astimezone(MSK).date() for value in done_dates]
    last = max(dates + [s0])
    span = (last - s0).days
    unit = 'week' if span > 28 else 'day'
    if unit == 'week':
        s0 = s0 - dt.timedelta(days=s0.weekday())
        n = (last - s0).days // 7 + 1
        starts = [s0 + dt.timedelta(days=7 * i) for i in range(n)]
        counts = [sum(1 for day in dates if s <= day < s + dt.timedelta(days=7)) for s in starts]
    else:
        n = span + 1
        starts = [s0 + dt.timedelta(days=i) for i in range(n)]
        counts = [dates.count(s) for s in starts]
    return [s.strftime('%d.%m') for s in starts], counts, unit, starts


def months_span(starts):
    a, b = starts[0].month, starts[-1].month
    return MONTHS[a - 1] if a == b else f'{MONTHS[a - 1]}–{MONTHS[b - 1]}'


def bars(labels, vals, path, size=(16.4, 12.9), colors=None, max_labels=10):
    w, h = size
    fig, ax = plt.subplots(figsize=(w * CM, h * CM), dpi=DPI)
    xs = range(len(vals)); top = max(vals) or 1
    for x, v, c in zip(xs, vals, colors or [BLUE] * len(vals)):
        if v:
            ax.add_patch(Rectangle((x - 0.31, 0), 0.62, v, fc=c, ec='none', zorder=3))
            ax.text(x, v + top * 0.02, str(v), ha='center', va='bottom', fontsize=12, fontweight='bold', color=INK)
    every = max(1, -(-len(vals) // max_labels))
    ax.set_xlim(-0.6, len(vals) - 0.4); ax.set_ylim(0, top * 1.15)
    ax.set_xticks(list(xs))
    ax.set_xticklabels([l if i % every == 0 else '' for i, l in enumerate(labels)], fontsize=12)
    ax.yaxis.grid(True, color=GRID, lw=0.8, zorder=0); ax.set_yticks(range(0, int(top) + 1))
    ax.tick_params(axis='y', length=0, labelleft=False)
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.tick_params(axis='x', length=0, pad=4)
    fig.subplots_adjust(left=0.02, right=0.99, top=0.97, bottom=0.11)
    _save(fig, path)


def gauge(v, path, size=(7.4, 4.4)):
    col = GREEN if v > 60 else (MID if v >= 40 else LO)
    w, h = size
    fig, ax = plt.subplots(figsize=(w * CM, h * CM), dpi=DPI)
    ax.add_patch(Wedge((0, 0), 1.1, 0, 180, width=0.2, color=GAUGE_TRACK, lw=0))
    ax.add_patch(Wedge((0, 0), 1.1, 180 - 180 * v / 100, 180, width=0.2, color=col, lw=0))
    ax.set_xlim(-1.18, 1.18); ax.set_ylim(-0.15, 1.18); ax.set_aspect('equal'); ax.axis('off')
    fig.subplots_adjust(0, 0, 1, 1)
    _save(fig, path)


def nps_ring(pro, pas, det, path, size=(5.8, 5.8)):
    n = pro + pas + det
    nps = round(100 * (pro - det) / n)
    w, h = size
    fig, ax = plt.subplots(figsize=(w * CM, h * CM), dpi=DPI)
    gap, a = 4, 90
    for k, c in ((pro, GREEN), (pas, NEUTRAL), (det, ORANGE)):
        if not k:
            continue
        span = 360 * k / n
        g = gap if k < n else 0
        ax.add_patch(Wedge((0, 0), 1.08, a - span + g / 2, a - g / 2, width=0.17, color=c, lw=0)); a -= span
    ax.text(0, 0, f'+{nps}' if nps > 0 else f'{nps}'.replace('-', '−'), ha='center', va='center', fontsize=36,
            fontweight='bold', color=GREEN if nps > 0 else ORANGE)
    ax.set_xlim(-1.15, 1.15); ax.set_ylim(-1.15, 1.15); ax.set_aspect('equal'); ax.axis('off')
    fig.subplots_adjust(0, 0, 1, 1)
    _save(fig, path)


def nps_dist(counts, path, size=(13.6, 4.6)):
    xs = list(range(11)); vals = [counts.get(str(x), counts.get(x, 0)) for x in xs]; top = max(vals) or 1
    w, h = size
    fig, ax = plt.subplots(figsize=(w * CM, h * CM), dpi=DPI)
    for x, v in zip(xs, vals):
        c = GREEN if x >= 9 else (NEUTRAL if x >= 7 else ORANGE)
        if v:
            ax.add_patch(Rectangle((x - 0.33, 0), 0.66, v, fc=c, ec='none', zorder=3))
            ax.text(x, v + top * 0.03, str(v), ha='center', va='bottom', fontsize=12, fontweight='bold', color=INK)
    ax.set_xlim(-0.6, 10.6); ax.set_ylim(0, top * 1.3); ax.set_xticks(xs)
    ax.set_xticklabels([str(x) for x in xs], fontsize=12); ax.set_yticks([])
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.tick_params(axis='x', length=0, pad=3)
    fig.subplots_adjust(left=0.01, right=0.99, top=0.98, bottom=0.2)
    _save(fig, path)


def build_all(M, outdir):
    """Все картинки отчета по metrics.json. Возвращает подписи для слайда темпа."""
    os.makedirs(outdir, exist_ok=True)
    info = {}
    if M['done_dates']:
        labels, counts, unit, starts = pace_bins(M['done_dates'], M['start'], M['snap'])
        bars(labels, counts, os.path.join(outdir, 'chart_pace.png'))
        info['pace_unit'] = unit
        info['pace_months'] = months_span(starts)
    if M.get('nps'):
        n = M['nps']
        nps_ring(n['pro'], n['pas'], n['det'], os.path.join(outdir, 'chart_nps.png'))
        nps_dist(n['dist'], os.path.join(outdir, 'chart_nps_dist.png'))
    if M.get('test_avg') is not None:
        gauge(M['test_avg'], os.path.join(outdir, 'chart_gauge.png'))
    return info
