#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Генератор ТОНВ «Монтаж насыщения» по формату «Пример оформления и структуры».

Карты берутся:
  • из сборочного норматива (пример оформления) — фундаменты, вварные листы, рымы,
    протекторы, стаканы, патрубки, крышки горловин, скоб-трапы, трапы, разметка контура вырезов;
  • из норматива на монтаж люковых закрытий — люки, дверцы, створки;
  • из норматива на монтаж изделий достроечной номенклатуры — шпильки.
Примечания — из примера (пункты 12 (1.4.10), 13 (1.4.11), 14 (1.4.12), «Таблица 1»).
"""

import re

from docx import Document

from tonv_lib import (add_agreement, add_approval_block, add_cards_table, add_nomenclature,
                      add_normativs, add_notes, add_table1_marker, clean_cell_text,
                      new_document)

EXAMPLE = 'Пример оформления и структуры (1).docx'
LUKOVYE = 'ТОНВ на выполнение работ по монтажу люковых закрытий, рулевых, подруливающих и якорно-швартовных устройств.docx'
IZDELIYA = 'ТОНВ  на выполнение работ по монтажу изделий достроечной номенклатуры.docx'
OUT = 'ТОНВ на выполнение работ по монтажу насыщения.docx'

CARDS_EXAMPLE = [6, 7, 8, 9, 29, 30, 35, 37, 39, 40, 41, 42, 43, 53, 55]
CARDS_LUKOVYE = [5, 16, 17, 18, 19, 20, 22, 23, 24]
CARDS_IZDELIYA = [31, 38, 44, 70, 78]

NOMENCLATURE = ('Номенклатурный перечень карт, применяемых при нормировании работ по нормативу '
                '«Типовые отраслевые нормы времени на выполнение работ по монтажу насыщения»')

NORMATIVS = [
    '-Типовые отраслевые нормы времени на выполнение работ по узловой и секционной сборке '
    'корпусных конструкций (единичное и мелкосерийное производство) №32',
    '-Типовые отраслевые нормы времени на выполнение работ по монтажу люковых закрытий, рулевых, '
    'подруливающих и якорно-швартовных устройств',
    '-Типовые отраслевые нормы времени на выполнение работ по монтажу изделий достроечной '
    'номенклатуры (единичное и мелкосерийное производство)',
    '-Норматив на монтаж насыщения цеха № 4 ПСП',
]

TABLE_HEADER = ('Типовые отраслевые нормы времени на выполнение работ\nпо монтажу насыщения\n'
                '(единичное и мелкосерийное производство)')


def card_number(text):
    m = re.search(r'Карта\s*№\s*(\d+)', text)
    return int(m.group(1)) if m else None


def read_cards(path, wanted, source_label=None):
    doc = Document(path)
    table = doc.tables[0]
    out = []
    for row in table.rows:
        cells = [c.text.strip() for c in row.cells]
        if not cells or not cells[0].startswith('Карта'):
            continue
        num = card_number(cells[0])
        if num not in wanted:
            continue
        lines = [ln.rstrip() for ln in cells[1].split('\n')]
        title = lines[0].strip() if lines else ''
        work_lines = lines[1:]
        while work_lines and not work_lines[0].strip():
            work_lines.pop(0)
        params = clean_cell_text(cells[2]) if len(cells) > 2 else ''
        conditions = clean_cell_text(cells[3]) if len(cells) > 3 else ''
        known = {ln.strip().lower() for ln in params.split('\n') if ln.strip()}
        cond_lines = [ln for ln in conditions.split('\n') if ln.strip().lower() not in known]
        conditions = re.sub(r'\n{2,}', '\n', '\n'.join(cond_lines)).strip()
        out.append({
            'card': f'Карта №{num}' + (f'\n({source_label})' if source_label else ''),
            'title': title,
            'work': '\n'.join(work_lines).strip(),
            'params': params,
            'conditions': conditions,
        })
    return out


def read_example_notes():
    """Примечания из примера: пункты 12 (1.4.10) — 14 (1.4.12)."""
    doc = Document(EXAMPLE)
    notes, current = [], None
    started = False
    for p in doc.paragraphs:
        text = p.text.rstrip()
        stripped = text.strip()
        if not stripped:
            continue
        m = re.match(r'^(\d+)\s*\((1\.4\.\d+)\)\s*(.*)$', stripped)
        if m:
            started = True
            current = {'num': m.group(1), 'sub': m.group(2), 'lines': [m.group(3)]}
            notes.append(current)
            continue
        if not started:
            continue
        if stripped.startswith('Таблица 1'):
            continue
        if stripped.startswith('СОГЛАСУЮЩИЕ'):
            break
        current['lines'].append(text.replace('\t', ' ').strip('\n'))
    return notes


def main():
    cards = (read_cards(EXAMPLE, CARDS_EXAMPLE)
             + read_cards(LUKOVYE, CARDS_LUKOVYE, 'монтаж люковых закрытий')
             + read_cards(IZDELIYA, CARDS_IZDELIYA, 'монтаж изделий'))

    doc = new_document()
    add_approval_block(doc)
    add_nomenclature(doc, NOMENCLATURE)
    add_normativs(doc, NORMATIVS)
    add_cards_table(doc, cards, TABLE_HEADER)
    add_notes(doc, read_example_notes())
    add_table1_marker(doc)
    add_agreement(doc)
    doc.save(OUT)
    print(f'Сохранено: {OUT}; карт {len(cards)}')
    for c in cards:
        print('  ', c['card'].replace('\n', ' '), '—', c['title'][:70])


if __name__ == '__main__':
    main()
