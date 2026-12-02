#!/usr/bin/env python3
"""Проверка: подходит ли PPTX-выгрузка эталонного отчета к карте слотов build_template_v5.py.

  python3 spr_check_ids.py etalon.pptx

Google Slides при выгрузке нумерует фигуры заново; если эталон правили, номера сдвигаются и шаблон
соберется с неназванными слотами. Скрипт печатает отсутствующие фигуры и завершается с кодом 1.
"""
import sys

from pptx import Presentation

sys.path.insert(0, __import__('os').path.dirname(__file__))
import build_template_v5 as B


def main(path):
    slides = list(Presentation(path).slides)
    if len(slides) != 38:
        print(f'ОШИБКА: в эталоне {len(slides)} слайдов, ожидается 38'); sys.exit(1)
    miss = []
    for n, slots in B.SLOTS.items():
        have = {sh.shape_id for sh in slides[n - 1].shapes}
        miss += [(n, sid, name) for sid, name in slots.items() if sid not in have]
    for n, (first, step, cnt, fields, _) in B.ROWS.items():
        have = {sh.shape_id for sh in slides[n - 1].shapes}
        miss += [(n, first + k, 'строка') for k in range(step * cnt) if first + k not in have]
    if miss:
        print('ОШИБКА: нет фигур (слайд, id, слот):')
        for m in miss:
            print(' ', m)
        sys.exit(1)
    print('OK: все слоты на месте')


if __name__ == '__main__':
    main(sys.argv[1])
