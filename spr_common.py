"""Общие функции пайплайна отчета СПР (v5): цвета, уровни, типографика, работа с PPTX, измерение текста.

Используется скриптами build_template_v5.py, spr_fill.py и spr_ai_slides.py.
"""
import copy
import os
import re

from lxml import etree
from pptx.util import Emu, Pt

A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS = {'a': A, 'p': P_NS, 'r': R_NS}
CM = 360000
NB = ' '
MIN_METRIC_N = 5
MIN_PERCENT_N = 15

# ---------------------------------------------------------------- палитра (шаблон КК v4_2 + желтый, решение 12.10.2026)
GREEN, YELLOW, RED = '67AD41', 'F3BF20', 'E05D4F'
FILL_G, FILL_Y, FILL_R = 'E6F4DD', 'FEF8C3', 'F9E0DD'
ORANGE, BLUE, NAVY = 'FE9204', '1A659E', '1D4E9E'
INK, INK2, GREY, LGREY = '121212', '555555', '6B7280', 'B0B8C4'
F_OR, F_ORL, F_ORM = 'FFF0DC', 'FFF8F0', 'FFE4BF'      # оранжевые подложки: панель, светлая, «Что это значит» на ИИ-слайдах
F_BL, F_BLL, F_BLC, F_BLK = 'E8F1FD', 'F3F8FF', 'EAF3FC', 'E2EFFD'
F_GR = 'E6F4DD'
FONT = 'Commissioner'

COL = {'g': GREEN, 'y': YELLOW, 'r': RED}
FILL = {'g': FILL_G, 'y': FILL_Y, 'r': FILL_R}


def lvl(v, kind='pct'):
    """Уровень результата.
    pct   — проценты по инструменту, самооценка, доли: от 80 зеленый, 65–79 желтый, ниже 65 красный;
    cert  — балл теста участника по сертификату: от 80 золотой, 40–79 стандартный, ниже 40 пересдача;
    group — средние по потоку (средний балл теста, средняя самооценка): выше 60 зеленый, 40–60 желтый, ниже 40 красный.
    """
    if v is None:
        return None
    if kind == 'pct':
        return 'g' if v >= 80 else ('y' if v >= 65 else 'r')
    if kind == 'cert':
        return 'g' if v >= 80 else ('y' if v >= 40 else 'r')
    if kind == 'group':
        return 'g' if v > 60 else ('y' if v >= 40 else 'r')
    raise ValueError(kind)


def R(x):
    """Округление «как в школе» (0,5 вверх), а не банковское."""
    import math
    return int(math.floor(x + 0.5))


def pct(v):
    return f'{R(v)}%'


def comma(v, d=1):
    return f'{v:.{d}f}'.replace('.', ',')


def signed(d):
    return ('+' if d > 0 else ('−' if d < 0 else '')) + str(abs(d))


# ---------------------------------------------------------------- типографика
# Правило: без висячих предлогов, союзов и частиц (неразрывный пробел после них), «ё» → «е».
SHORT = ('в во и а но на не ни с со к ко о об обо от до по за из у для без при под над про что как или '
         'же ли бы то чем где кто все это мы вы я он она они том тот так уже еще раз да нет их его ее').split()
_rx = re.compile(r'(?<![\w-])(' + '|'.join(sorted(map(re.escape, SHORT), key=len, reverse=True)) + r') ', re.I)


def normalize_yo(text):
    return text.replace('ё', 'е').replace('Ё', 'Е')


def typo(s):
    if s is None:
        return s
    s = normalize_yo(s)
    for _ in range(2):
        s = _rx.sub(lambda m: m.group(1) + NB, s)
    s = re.sub(r' (—|–|−)(?= )', NB + r'\1', s)
    s = re.sub(r'(\d) (из|ч\b|мин\b|чел\.|%|недел|участник|вопрос|упражнен|кейс|алгоритм|балл|модул|инструмент|дн|слайд|ответ|урок|тренажер|задани|диалог|знак|открыт|п\. п\.)',
               lambda m: m.group(1) + NB + m.group(2), s)
    s = re.sub(r'\b(из|слайд|слайды|слайдах|кейс|модуле|модуль|см\.|№) (\d)', lambda m: m.group(1) + NB + m.group(2), s)
    s = re.sub(r'([А-ЯЁA-Z]\.) ([А-ЯЁA-Z]\.)', r'\1' + NB + r'\2', s)
    s = re.sub(r'([А-ЯЁ][а-яё]+) ([А-ЯЁ]\.' + NB + r'?[А-ЯЁ]\.)', r'\1' + NB + r'\2', s)
    return s


def short_name(full):
    """«Фамилия Имя Отчество» → «Фамилия И. О.»"""
    p = full.split()
    if len(p) < 2:
        return full
    return p[0] + ' ' + ' '.join(x[0] + '.' for x in p[1:3])


def is_fem(full):
    p = full.split()
    return len(p) >= 3 and p[2].endswith(('на', 'зы'))


# ---------------------------------------------------------------- измерение текста (Commissioner)
_F = {}


def _font_path(bold):
    for d in (os.path.expanduser('~/.fonts'), '/root/.fonts', '/usr/share/fonts/truetype/commissioner'):
        p = os.path.join(d, 'Commissioner-%s.ttf' % ('Bold' if bold else 'Regular'))
        if os.path.exists(p):
            return p
    raise FileNotFoundError('Нет шрифта Commissioner-*.ttf в ~/.fonts — см. spr-pipeline.md, раздел «Окружение»')


def _font(size, bold):
    from PIL import ImageFont
    k = (size, bold)
    if k not in _F:
        _F[k] = ImageFont.truetype(_font_path(bold), int(size * 10))
    return _F[k]


def width_cm(text, size, bold=False):
    return _font(size, bold).getlength(text) / 10 / 72 * 2.54 * 0.99


def n_lines(runs, wcm):
    """runs: [(text, size, bold)]; перенос по пробелам (неразрывный пробел держит слова вместе)."""
    words = []
    for text, size, bold in runs:
        for line_i, line in enumerate(text.split('\n')):
            if line_i:
                words.append(('\n', size, bold))
            parts = line.split(' ')
            for i, p in enumerate(parts):
                words.append((p + (' ' if i < len(parts) - 1 else ''), size, bold))
    n, cur = 1, 0.0
    for w, size, bold in words:
        if w == '\n':
            n += 1; cur = 0; continue
        ww = width_cm(w, size, bold)
        if cur + width_cm(w.rstrip(' '), size, bold) > wcm and cur > 0:
            n += 1; cur = ww
        else:
            cur += ww
    return n


def text_height(paras, wcm, k=1.2):
    """paras: [(runs[(text,size,bold,color)], space_before_pt)] → высота в см."""
    h = 0
    for runs, before in paras:
        if not runs:
            h += 12 * k / 72 * 2.54 + before / 72 * 2.54
            continue
        sz = max(r[1] for r in runs)
        n = n_lines([(typo(r[0]), r[1], r[2]) for r in runs], wcm)
        h += n * sz * k / 72 * 2.54 + before / 72 * 2.54
    return h


def shape_text_height(sh, width=None):
    """Высота текста фигуры (см) по ее прогонам; кегль без явного размера считается 14."""
    paras = []
    for p in sh.text_frame.paragraphs:
        runs = [(r.text, (r.font.size.pt if r.font.size else 14), bool(r.font.bold), INK) for r in p.runs if r.text]
        sb = p.space_before.pt if p.space_before is not None else 0
        paras.append((runs, sb))
    return text_height(paras, (width if width is not None else sh.width / CM) - 0.05)


# ---------------------------------------------------------------- доступ к фигурам
def C(v):
    return Emu(int(round(v * CM)))


def cm(emu):
    return emu / CM


def by_name(slide):
    return {sh.name: sh for sh in slide.shapes}


def get(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(f'нет фигуры {name} на слайде {slide_key(slide)}')


def has(slide, name):
    return any(sh.name == name for sh in slide.shapes)


def slide_key(slide):
    return slide._element.cSld.get('name')


def rm(sh):
    sh._element.getparent().remove(sh._element)


def place(sh, x=None, y=None, w=None, h=None):
    if x is not None: sh.left = C(x)
    if y is not None: sh.top = C(y)
    if w is not None: sh.width = C(w)
    if h is not None: sh.height = C(h)


# ---------------------------------------------------------------- текст
def _set_run_text(r, text):
    t = r.find('a:t', NS)
    if t is None:
        t = etree.SubElement(r, f'{{{A}}}t')
    t.text = text


def _set_para(p, val):
    """val: str — весь абзац одним прогоном; list — по прогонам (формат прогонов берется из шаблона)."""
    for br in p.findall('a:br', NS):
        p.remove(br)
    runs = p.findall('a:r', NS)
    if not runs:
        r = etree.SubElement(p, f'{{{A}}}r')
        end = p.find('a:endParaRPr', NS)
        if end is not None:
            rpr = copy.deepcopy(end); rpr.tag = f'{{{A}}}rPr'
            r.insert(0, rpr)
            p.remove(end); p.append(r); p.append(end)
        runs = [r]
    if isinstance(val, str):
        val = [val]
    for i, r in enumerate(runs):
        if i < len(val):
            _set_run_text(r, typo(val[i]))
        else:
            p.remove(r)
    if len(val) > len(runs):
        last = runs[-1]
        for extra in val[len(runs):]:
            nr = copy.deepcopy(last); _set_run_text(nr, typo(extra))
            last.addnext(nr); last = nr


def set_text(shp, paras, tmpl=None):
    """paras: str | [абзац]; абзац: str | [прогон]. tmpl: для каждого нового абзаца — индекс абзаца-образца."""
    txb = shp.text_frame._txBody if hasattr(shp, 'text_frame') else shp
    old = txb.findall('a:p', NS)
    olds = [copy.deepcopy(p) for p in old]
    for p in old:
        txb.remove(p)
    if isinstance(paras, str):
        paras = [paras]
    for i, val in enumerate(paras):
        ti = tmpl[i] if tmpl else min(i, len(olds) - 1)
        p = copy.deepcopy(olds[ti])
        if val == '' or val == []:
            for r in p.findall('a:r', NS):
                p.remove(r)
        else:
            _set_para(p, val)
        txb.append(p)


def _rpr(r):
    rpr = r.find('a:rPr', NS)
    if rpr is None:
        rpr = etree.Element(f'{{{A}}}rPr'); r.insert(0, rpr)
    return rpr


def run_color(shp, color, para=None, run=None, bold=None):
    el = shp._element if hasattr(shp, '_element') else shp
    for pi, p in enumerate(el.iter(f'{{{A}}}p')):
        if para is not None and pi != para:
            continue
        for ri, r in enumerate(p.findall('a:r', NS)):
            if run is not None and ri != run:
                continue
            rpr = _rpr(r)
            for sf in rpr.findall('a:solidFill', NS):
                rpr.remove(sf)
            sf = etree.Element(f'{{{A}}}solidFill'); etree.SubElement(sf, f'{{{A}}}srgbClr', val=color)
            first = None
            for tag in ('effectLst', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick'):
                first = rpr.find(f'a:{tag}', NS)
                if first is not None:
                    break
            if rpr.find('a:ln', NS) is not None and first is None:
                rpr.find('a:ln', NS).addnext(sf)
            elif first is not None:
                first.addprevious(sf)
            else:
                rpr.append(sf)
            if bold is not None:
                rpr.set('b', '1' if bold else '0')


def run_size(shp, pt, para=None):
    el = shp._element if hasattr(shp, '_element') else shp
    for pi, p in enumerate(el.iter(f'{{{A}}}p')):
        if para is not None and pi != para:
            continue
        for r in p.findall('a:r', NS):
            _rpr(r).set('sz', str(int(pt * 100)))
        e = p.find('a:endParaRPr', NS)
        if e is not None:
            e.set('sz', str(int(pt * 100)))


def fill(shp, color):
    spPr = shp._element.spPr
    sfs = spPr.findall('a:solidFill', NS)
    if sfs:
        for sf in sfs:
            for c in list(sf):
                sf.remove(c)
            etree.SubElement(sf, f'{{{A}}}srgbClr', val=color)
    else:
        for nf in spPr.findall('a:noFill', NS):
            spPr.remove(nf)
        sf = etree.Element(f'{{{A}}}solidFill'); etree.SubElement(sf, f'{{{A}}}srgbClr', val=color)
        geom = spPr.find('a:prstGeom', NS)
        (geom.addnext(sf) if geom is not None else spPr.append(sf))


def text_of(shp):
    if hasattr(shp, 'has_text_frame') and not shp.has_text_frame:
        return ''
    return shp.text_frame.text.replace(NB, ' ')


# ---------------------------------------------------------------- новые фигуры (прямоугольники без скруглений)
def box(sl, x, y, w, h, color, name=None):
    from pptx.enum.shapes import MSO_SHAPE
    s_ = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, C(x), C(y), C(w), C(h))
    s_.fill.solid(); s_.fill.fore_color.rgb = __import__('pptx').dml.color.RGBColor.from_string(color)
    s_.line.fill.background()
    st_ = s_._element.find(f'{{{P_NS}}}style')
    if st_ is not None:
        s_._element.remove(st_)
    s_.text_frame.text = ''
    if name:
        s_.name = name
    return s_


def tb(sl, x, y, w, h, paras, anchor='t', name=None, align=None):
    """paras: [(runs, space_before_pt)]; runs: [(text, size, bold, color)]"""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    s_ = sl.shapes.add_textbox(C(x), C(y), C(w), C(h))
    tf = s_.text_frame; tf.word_wrap = True
    for side in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, side, 0)
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    bodyPr = tf._txBody.find('a:bodyPr', NS)
    for k in list(bodyPr):
        bodyPr.remove(k)
    first = True
    for runs, before in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph(); first = False
        p.space_before = Pt(before); p.line_spacing = 1.0
        if align:
            p.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[align]
        for text, size, bold, color in runs:
            r = p.add_run(); r.text = typo(text)
            f = r.font; f.size = Pt(size); f.bold = bold; f.name = FONT
            f.color.rgb = RGBColor.from_string(color)
    if name:
        s_.name = name
    return s_


def P_(text, size=12, bold=False, color=INK, before=0):
    return ([(text, size, bold, color)], before)


# ---------------------------------------------------------------- таблицы
def cell_set(cell, text, color=None, bold=None, fillc=None, size=None):
    tc = cell._tc
    txb = tc.find('a:txBody', NS)
    ps = txb.findall('a:p', NS)
    for p in ps[1:]:
        txb.remove(p)
    _set_para(ps[0], text if text != '' else ' ')
    if text == '':
        _set_run_text(ps[0].find('a:r', NS), '')
    if color or bold is not None:
        run_color(tc, color or INK, bold=bold)
    if size:
        for r in ps[0].findall('a:r', NS):
            _rpr(r).set('sz', str(int(size * 100)))
    if fillc is not None:
        tcPr = tc.find('a:tcPr', NS)
        if tcPr is None:
            tcPr = etree.SubElement(tc, f'{{{A}}}tcPr')
        for sf in tcPr.findall('a:solidFill', NS) + tcPr.findall('a:noFill', NS):
            tcPr.remove(sf)
        if fillc:
            sf = etree.Element(f'{{{A}}}solidFill'); etree.SubElement(sf, f'{{{A}}}srgbClr', val=fillc)
        else:
            sf = etree.Element(f'{{{A}}}noFill')
        tcPr.append(sf)


def table_rows(tbl_shape, n_body, header_rows=1, template_row=None):
    """Строк тела ровно n_body: лишние удаляются, недостающие копируются с образца."""
    tbl = tbl_shape._element.graphic.graphicData.tbl
    trs = tbl.findall('a:tr', NS)
    body = trs[header_rows:]
    tmpl = copy.deepcopy(trs[template_row] if template_row is not None else body[0])
    while len(body) > n_body:
        tbl.remove(body[-1]); body = body[:-1]
    last = body[-1] if body else trs[header_rows - 1]
    while len(body) < n_body:
        nr = copy.deepcopy(tmpl); last.addnext(nr); last = nr; body.append(nr)
    h = sum(int(tr.get('h')) for tr in tbl.findall('a:tr', NS))
    tbl_shape.height = Emu(h)


# ---------------------------------------------------------------- слайды
def slide_index(prs, slide):
    for i, s in enumerate(prs.slides):
        if s._element is slide._element:
            return i
    raise KeyError


def dup_slide(prs, src, after=None):
    """Копия слайда (с картинками) сразу после after (по умолчанию — после src)."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    new = prs.slides.add_slide(src.slide_layout)
    for shp in list(new.shapes):
        rm(shp)
    relmap = {}
    for rid, rel in src.part.rels.items():
        if rel.reltype == RT.IMAGE:
            relmap[rid] = new.part.relate_to(rel.target_part, RT.IMAGE)
    for el in src.shapes._spTree:
        if el.tag in (f'{{{P_NS}}}nvGrpSpPr', f'{{{P_NS}}}grpSpPr'):
            continue
        e = copy.deepcopy(el)
        for node in e.iter():
            for k, v in list(node.attrib.items()):
                if k.startswith('{%s}' % R_NS) and v in relmap:
                    node.set(k, relmap[v])
        new.shapes._spTree.append(e)
    new._element.cSld.set('name', slide_key(src))
    if src._element.get('show') == '0':
        new._element.set('show', '0')
    lst = prs.slides._sldIdLst
    el_new = list(lst)[-1]; lst.remove(el_new)
    list(lst)[slide_index(prs, after or src)].addnext(el_new)
    return new


def delete_slide(prs, slide):
    i = slide_index(prs, slide)
    lst = prs.slides._sldIdLst
    el = list(lst)[i]
    prs.part.drop_rel(el.get(f'{{{R_NS}}}id'))
    lst.remove(el)


def replace_picture(slide, pic, png_path):
    _, rId = slide.part.get_or_add_image_part(png_path)
    pic._element.blipFill.find('a:blip', NS).set(f'{{{R_NS}}}embed', rId)


def square_corners(prs):
    """Прямые углы вместо скруглений (правка руководителя 16.10.2026)."""
    for sl in prs.slides:
        for el in sl._element.iter(f'{{{A}}}prstGeom'):
            if el.get('prst') in ('roundRect', 'round2SameRect', 'snipRoundRect', 'round1Rect', 'round2DiagRect'):
                el.set('prst', 'rect')
                av = el.find('a:avLst', NS)
                if av is not None:
                    for gd in list(av):
                        av.remove(gd)


def renumber_parts(prs):
    """Имена частей slideN.xml по порядку: после удаления и копирования слайдов python-pptx может выдать
    повторяющееся имя части, и такой файл не открывается."""
    from pptx.opc.packuri import PackURI
    slides = list(prs.slides)
    for i, s in enumerate(slides, 1):
        s.part.partname = PackURI(f'/ppt/slides/tmp_slide{i}.xml')
    for i, s in enumerate(slides, 1):
        s.part.partname = PackURI(f'/ppt/slides/slide{i}.xml')
