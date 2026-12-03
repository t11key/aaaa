#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Приведение 6 ТОНВ к формату «Пример оформления и структуры (1).docx».

Что делается:
  • таблица карт переводится в 3 колонки (колонка «Коэффициенты карты» убирается);
  • числовые значения коэффициентов не приводятся — условия описаны словами;
  • примечания в конце документа нумеруются 12 (1.4.10), 13 (1.4.11) … и оформляются
    списками а), б), в), г) как в эталоне; где есть ссылка — «Таблица 1»;
  • блок «СОГЛАСУЮЩИЕ СТОРОНЫ» сохраняется в оформлении эталона;
  • альбомная ориентация, Times New Roman, шапка таблицы как в эталоне.
"""

import os
import re

from docx import Document
from docx.text.paragraph import Paragraph

import notes_data
from tonv_lib import (add_agreement, add_approval_block, add_cards_table, add_nomenclature,
                      add_normativs, add_notes, add_table1_marker, clean_cell_text,
                      new_document)

OUT_DIR = 'По примеру'

NORMATIV_HEADER = ('Типовые отраслевые нормы времени на выполнение работ\n'
                   'по {theme}\n(единичное и мелкосерийное производство)')


def read_source(path):
    """Читает шапку и карты исходного документа."""
    doc = Document(path)

    header, table = [], None
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}tbl'):
            table = child
            break
        text = (Paragraph(child, doc).text or '').strip()
        if text and not text.startswith('_') and text != 'Утверждающая подпись:':
            header.append(text)

    nomenclature = header[0]
    normativs = [h for h in header[1:] if h != 'Применяемый норматив:']

    cards = []
    for row in doc.tables[0].rows:
        cells = [c.text.strip() for c in row.cells]
        if len(cells) < 4 or not cells[0].startswith('Карта'):
            continue
        lines = [ln.rstrip() for ln in cells[1].split('\n')]
        title = lines[0].strip() if lines else ''
        work_lines = lines[1:]
        while work_lines and not work_lines[0].strip():
            work_lines.pop(0)
        work = '\n'.join(work_lines).strip()

        params = clean_cell_text(cells[2]) if cells[2] else ''
        conditions = clean_cell_text(cells[3]) if cells[3] else ''
        # убираем повторы: строки колонки коэффициентов, уже вошедшие в параметры
        known = {ln.strip().lower() for ln in params.split('\n') if ln.strip()}
        cond_lines = []
        for ln in conditions.split('\n'):
            key = ln.strip().lower()
            if key and key in known:
                continue
            cond_lines.append(ln)
        conditions = re.sub(r'\n{2,}', '\n', '\n'.join(cond_lines)).strip()
        cards.append({
            'card': cells[0].split('\n')[0].strip(),
            'title': title,
            'work': work,
            'params': params,
            'conditions': conditions,
        })
    return nomenclature, normativs, cards


def build(src_path, out_path):
    nomenclature, normativs, cards = read_source(src_path)
    notes = notes_data.BY_FILE[os.path.basename(src_path)]

    # тема норматива для шапки таблицы
    theme = nomenclature.replace('Номенклатурный перечень карт, применяемых при нормировании работ по ', '')
    theme = re.sub(r' в цехе № 4 ПСП предприятия\.?$', '', theme).strip()

    doc = new_document()
    add_approval_block(doc)
    add_nomenclature(doc, nomenclature)
    add_normativs(doc, normativs)
    add_cards_table(doc, cards, NORMATIV_HEADER.format(theme=theme))
    add_notes(doc, notes)
    if os.path.basename(src_path) in notes_data.WITH_TABLE1:
        add_table1_marker(doc)
    add_agreement(doc)
    doc.save(out_path)
    return len(cards), len(notes)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    for name in notes_data.BY_FILE:
        out = os.path.join(OUT_DIR, name)
        n_cards, n_notes = build(name, out)
        print(f'{name}\n   -> {out}: карт {n_cards}, примечаний {n_notes}')


if __name__ == '__main__':
    main()
