#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сборка четырёх новых ТОНВ по формату «Пример оформления и структуры»."""

import os
import re

from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from pypdf import PdfReader

import notes_new
from tonv_lib import (add_agreement, add_approval_block, add_cards_table, add_nomenclature,
                      add_normativs, add_notes, add_table1_marker, clean_cell_text,
                      new_document)

OSNASTKA = '20 Типовые отраслевые нормы времени на выполнение работ по изготовлению, сборке и монтажу оснастки .docx'
PEREMESHCHENIE = 'Перемещение, подъем и спуск на воду кораблей, судов и плавучих конструкций (1).docx'
GKLI = 'Проверочно разметочные работы ГКЛИ.3520-119-2019.pdf'

RE_KARTA = re.compile(r'^Карта\s*(\d+)\s*$')
RE_TABLICA = re.compile(r'\(?\s*таблиц[аы]\s*№?\s*[\d,\s–-]+\s*\)?', re.I)


# ------------------------------------------------------------------ общие утилиты

def nominative(title):
    """«Сборку ферм…» -> «Сборка ферм…»."""
    words = title.split(' ', 1)
    if not words:
        return title
    first = words[0]
    low = first.lower()
    if low.endswith('ку'):
        first = first[:-1] + 'а'
    rest = words[1] if len(words) > 1 else ''
    rest = re.sub(r'\bи\s+(\w+?)ку\b', lambda m: 'и ' + m.group(1) + 'ка', rest)
    return ' '.join([first] + ([rest] if rest else []))

def is_operation_title(text):
    t = text.strip()
    if RE_TABLICA.search(t):
        return True
    return not t.endswith('.') and len(t) < 130 and t[:1].isupper()


def params_from_tables(tables):
    """Имена параметров из шапок таблиц."""
    names = []
    for tb in tables:
        for row in tb.rows[:2]:
            for cell in row.cells:
                txt = cell.text.strip().replace('\n', ' ')
                txt = re.sub(r'\s{2,}', ' ', txt)
                if not txt or 'норма времени' in txt.lower():
                    continue
                if not re.search(r'[А-Яа-яЁё]', txt):
                    continue
                low = txt.lower()
                if low.startswith(('содержание операции', 'содержание работы', 'наименование операции',
                                   'наименование набора', 'тип узла')):
                    if low != 'тип узла':
                        continue
                if re.match(r'^\d+\s*[хx×]\s*\d+', txt):
                    continue
                if re.match(r'^(Проверка|Установка|Сборка|Разметка|Нанесение|Сдача|Восстановление|'
                            r'Зачистка|Правка|Изготовление|Монтаж|Демонтаж)\b', txt):
                    continue
                if txt not in names:
                    names.append(txt)
    return names[:8]


def clean_condition(text):
    text = clean_cell_text(text)
    text = re.sub(r'\n+', '\n', text).strip()
    return text


# ------------------------------------------------------------------ разбор docx-нормативов

def read_docx_cards(path):
    doc = Document(path)
    blocks, current = [], None
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}tbl'):
            if current is not None:
                current['tables'].append(Table(child, doc))
            continue
        if not child.tag.endswith('}p'):
            continue
        text = (Paragraph(child, doc).text or '').strip()
        m = RE_KARTA.match(text)
        if m:
            current = {'num': int(m.group(1)), 'paras': [], 'tables': []}
            blocks.append(current)
        elif current is not None and text:
            current['paras'].append(text)
    return blocks


def card_from_block(block):
    paras = block['paras']
    title = paras[0] if paras else ''
    title = re.sub(r'^Нормы времени\s+(на|по)\s+', '', title).strip()
    title = title[:1].upper() + title[1:] if title else title
    title = nominative(title)

    RE_COND = re.compile(r'коэффициент|применя|устанавливается в размере|устанавливается равной|добавляется|'
                         r'определяется по карте|при работе|при сборке .*применя', re.I)

    ops, conditions = [], []
    in_ops = False
    op_name = None
    for p in paras[1:]:
        if p.startswith('Перечень выполняемых операций'):
            in_ops = True
            continue
        low = p.lower()
        if low.startswith('таблица'):
            in_ops = False
            continue
        if low.startswith(('расчётная формула', 'расчетная формула', 'где:')) \
           or re.match(r'^[tтTТ]\s*=', p) or re.match(r'^[A-ZА-ЯЁ]\s*[–-]\s+[^.]*,\s*\S+\.?;?$', p):
            continue
        if RE_COND.search(p) or re.match(r'^\s*\d+[.,]?\d*\s*[–—-]\s', p) or p.count(' – ') >= 2:
            if op_name:
                ops.append(op_name)
                op_name = None
            conditions.append(p)
            continue
        if not in_ops:
            continue
        if low.startswith('сдача работы'):
            if op_name:
                ops.append(op_name)
                op_name = None
            ops.append('Сдача работы.')
            continue
        if is_operation_title(p):
            if op_name:
                ops.append(op_name)
            op_name = RE_TABLICA.sub('', p).strip()
        else:
            op_name = f'{op_name} {p}'.strip() if op_name else p
    if op_name:
        ops.append(op_name)

    work_lines = []
    ops = [clean_cell_text(o) for o in ops]
    for op in ops:
        op = re.sub(r'\s{2,}', ' ', op).strip()
        if not op:
            continue
        work_lines.append(op if op.endswith('.') else op + '.')

    params = params_from_tables(block['tables'])
    params_text = '\n'.join('• ' + p for p in params)
    cond_lines = []
    for ln in '\n'.join(conditions).split('\n'):
        if re.match(r'^[A-Za-zА-ЯЁ]\s*[–-]\s+[^.]*,\s*\S+\.?;?$', ln.strip()):
            continue
        cond_lines.append(ln)
    cond_text = clean_condition('\n'.join(cond_lines))

    return {
        'card': f"Карта №{block['num']}",
        'title': title,
        'work': '\n'.join(work_lines),
        'params': params_text,
        'conditions': cond_text,
    }


# ------------------------------------------------------------------ разбор PDF ГКЛИ

def read_gkli():
    reader = PdfReader(GKLI)
    full = '\n'.join((pg.extract_text() or '') for pg in reader.pages)
    lines = [ln.strip() for ln in full.split('\n')]

    titles = {}
    for ln in lines:
        m = re.match(r'^Карта\s+(\d+)\s+(.+?)\s*…', ln)
        if m:
            titles.setdefault(int(m.group(1)), m.group(2).strip(' .'))

    cards, current, started = [], None, False
    for ln in lines:
        if ln.startswith('2. Нормативная часть'):
            started = True
            continue
        if not started:
            continue
        m = RE_KARTA.match(ln)
        if m:
            current = {'num': int(m.group(1)), 'body': []}
            cards.append(current)
            continue
        if current is not None:
            current['body'].append(ln)

    result = []
    for c in cards:
        body = [b for b in c['body'] if b]
        title = titles.get(c['num'], '')
        if not title:
            for b in body[:3]:
                if re.search(r'[А-Яа-яЁё]{4,}', b) and not re.match(r'^\d', b):
                    title = b.strip(' .')
                    break

        # перечень выполняемых операций
        ops = []
        for i, b in enumerate(body):
            m = re.match(r'^\d+\.\s*(?:\d+\.\s*)?([А-ЯЁ][А-Яа-яЁё\s\-]*?)\s*$', b)
            if not m:
                continue
            name = m.group(1).strip()
            j = i + 1
            while j < len(body) and body[j][:1].islower():
                name = f'{name} {body[j].strip()}'
                j += 1
            name = re.sub(r'\s{2,}', ' ', name).strip(' .,')
            if len(name) > 4 and name not in ops:
                ops.append(name)

        # примечания
        idx = next((i for i, b in enumerate(body) if b.lower().startswith('примечани')), None)
        conditions = []
        if idx is not None:
            raw = ' '.join(body[idx:])
            raw = re.sub(r'^Примечания?\s*:?\s*', '', raw)
            raw = raw.replace('\u0336', '\n')
            raw = re.sub(r'(?<=[.;:])\s*(\d+)\.?\s+(?=[А-ЯЁ])', lambda m: chr(10) + m.group(1) + ' ', raw)
            for chunk in raw.split('\n'):
                chunk = re.sub(r'^\s*\d+(?![\d,.])\.?\s*', '', chunk.strip())
                if not chunk:
                    continue
                cleaned = clean_cell_text(chunk)
                if cleaned:
                    conditions.append(cleaned)

        units = []
        for b in body:
            low = b.lower()
            for u in ('точка', 'один метр', 'шпангоут', 'деталь', 'секция', 'блок', 'корпус', 'стык',
                      'паз', 'помещение', 'цистерна'):
                if low.startswith(u) and u not in units:
                    units.append(u)

        params = '\n'.join('• Единица измерения: ' + u for u in units)
        result.append({
            'card': f"Карта №{c['num']}",
            'title': title,
            'work': '\n'.join('– ' + o + ';' for o in ops),
            'params': params,
            'conditions': clean_condition('\n'.join(conditions)),
        })
    return result


# ------------------------------------------------------------------ сборка документов

def build(name, nomenclature, normativs, cards, notes, table1=False, theme=''):
    doc = new_document()
    add_approval_block(doc)
    add_nomenclature(doc, nomenclature)
    add_normativs(doc, normativs)
    add_cards_table(doc, cards, theme or nomenclature)
    add_notes(doc, notes)
    if table1:
        add_table1_marker(doc)
    add_agreement(doc)
    doc.save(name)
    print(f'{name}: карт {len(cards)}')


def main():
    # 1. Оснастка
    cards = [card_from_block(b) for b in read_docx_cards(OSNASTKA)]
    build(
        'ТОНВ на изготовление, сборку и монтаж оснастки (по примеру).docx',
        'Номенклатурный перечень карт, применяемых при нормировании работ по изготовлению, сборке '
        'и монтажу оснастки в цехе № 4 ПСП предприятия',
        ['Типовые отраслевые нормы времени на выполнение работ по изготовлению, сборке и монтажу оснастки '
         '(единичное и мелкосерийное производство)'],
        cards, notes_new.OSNASTKA_NOTES, table1=True,
        theme='Типовые отраслевые нормы времени на выполнение работ\nпо изготовлению, сборке '
              'и монтажу оснастки\n(единичное и мелкосерийное производство)')

    # 2. Перемещение, подъём и спуск на воду
    cards = [card_from_block(b) for b in read_docx_cards(PEREMESHCHENIE)]
    build(
        'ТОНВ на перемещение, подъем и спуск на воду (по примеру).docx',
        'Номенклатурный перечень карт, применяемых при нормировании работ по перемещению, подъёму '
        'и спуску на воду кораблей, судов и плавучих конструкций в цехе № 4 ПСП предприятия',
        ['Типовые отраслевые нормы времени на выполнение работ по перемещению, подъёму и спуску на воду '
         'кораблей, судов и плавучих конструкций (единичное и мелкосерийное производство)'],
        cards, notes_new.PEREMESHCHENIE_NOTES,
        theme='Типовые отраслевые нормы времени на выполнение работ\nпо перемещению, подъёму и спуску на воду\n'
              'кораблей, судов и плавучих конструкций\n(единичное и мелкосерийное производство)')

    # 3. Проверочно-разметочные работы (ГКЛИ)
    cards = read_gkli()
    build(
        'ТОНВ на проверочно-разметочные работы (по примеру).docx',
        'Номенклатурный перечень карт, применяемых при нормировании проверочно-разметочных работ '
        'при формировании объёмных секций, блоков и корпусов судов в цехе № 4 ПСП предприятия',
        ['Проверочно-разметочные работы при формировании объёмных секций, блоков и корпусов судов. '
         'Укрупнённые нормативы времени. ГКЛИ.3520-119-2019 (единичное и мелкосерийное производство)'],
        cards, notes_new.GKLI_NOTES,
        theme='Укрупнённые нормативы времени\nГКЛИ.3520-119-2019\n(единичное и мелкосерийное производство)')

    # 4. Правка корпусных конструкций (ЛГКИ-3401-188-90)
    cards = [{'card': c[0], 'title': c[1], 'work': c[2], 'params': c[3], 'conditions': c[4]}
             for c in notes_new.PRAVKA_CARDS]
    build(
        'ТОНВ на правку корпусных конструкций (по примеру).docx',
        'Номенклатурный перечень карт, применяемых при нормировании работ по правке корпусных '
        'конструкций в цехе № 4 ПСП предприятия',
        ['Правка корпусных конструкций. Укрупнённые нормативы времени. ЛГКИ-3401-188-90 '
         '(единичное и мелкосерийное производство)'],
        cards, notes_new.PRAVKA_NOTES, table1=True,
        theme='Укрупнённые нормативы времени\nЛГКИ-3401-188-90\n(единичное и мелкосерийное производство)')


if __name__ == '__main__':
    main()
