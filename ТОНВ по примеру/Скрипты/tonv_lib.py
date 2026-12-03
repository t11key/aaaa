#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Библиотека форматирования ТОНВ по образцу «Пример оформления и структуры (1).docx».

Структура документа (порядок как в эталоне):
  1) Утверждающая подпись (3 строки, по правому краю)
  2) Номенклатурный перечень карт (по центру)
  3) Применяемые нормативы (список)
  4) Таблица карт: № карты | Наименование операций (Содержание работы) | Параметры, влияющие на нормирование
  5) Примечания: пункты 12 (1.4.10), 13 (1.4.11) ... со списками коэффициентов а), б), в), г)
  6) «Таблица 1»
  7) СОГЛАСУЮЩИЕ СТОРОНЫ
"""

import re

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Twips

FONT = 'Times New Roman'
TABLE_WIDTHS = (2100, 8360, 4050)  # пропорции эталона, приведены к ширине полосы набора


# ----------------------------------------------------------------------------- утилиты

def _set_run(run, size=None, bold=None):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.append(rfonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rfonts.set(qn(attr), FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def _para(container, text='', size=12, bold=False, align=None, space_after=0,
          first_line_indent=None, keep_with_next=False):
    p = container.add_paragraph()
    if text:
        _set_run(p.add_run(text), size=size, bold=bold)
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.0
    if first_line_indent is not None:
        pf.first_line_indent = Cm(first_line_indent)
    if keep_with_next:
        pf.keep_with_next = True
    return p


def _shade(cell, color='D9D9D9'):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color)
    tcPr.append(shd)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement('w:tblHeader')
    el.set(qn('w:val'), 'true')
    trPr.append(el)


def _vmerge(cell, val):
    tcPr = cell._tc.get_or_add_tcPr()
    el = OxmlElement('w:vMerge')
    el.set(qn('w:val'), val)
    tcPr.append(el)


def _cell_text(cell, text, size=10, bold=False, align=None):
    """Записывает многострочный текст в ячейку, по строке на абзац."""
    cell.text = ''
    first = True
    for line in str(text).split('\n'):
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        if line.strip():
            _set_run(p.add_run(line.rstrip()), size=size, bold=bold)


# ----------------------------------------------------------------------------- документ

def new_document():
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = FONT
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(1.5)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    return doc


def add_approval_block(doc):
    _para(doc, 'Утверждающая подпись:', size=12, align=WD_ALIGN_PARAGRAPH.RIGHT)
    for _ in range(3):
        _para(doc, '__________________', size=12, align=WD_ALIGN_PARAGRAPH.RIGHT)


def add_nomenclature(doc, text):
    _para(doc, '', size=12)
    _para(doc, text, size=12, align=WD_ALIGN_PARAGRAPH.CENTER)


def add_normativs(doc, normativs):
    _para(doc, 'Применяемые нормативы:', size=12)
    for n in normativs:
        _para(doc, n, size=12)
    _para(doc, '', size=12)


def add_cards_table(doc, cards, normativ_title):
    """cards: список dict(card, title, work, params, conditions)."""
    table = doc.add_table(rows=2, cols=3)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    tblPr = table._tbl.tblPr
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), '12240')
    tblW.set(qn('w:type'), 'dxa')
    tblPr.append(tblW)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = Twips(TABLE_WIDTHS[idx])

    hdr0, hdr1 = table.rows[0], table.rows[1]
    _repeat_header(hdr0)
    _repeat_header(hdr1)

    _cell_text(hdr0.cells[0], '№ карты/\n№ норматив \n' + normativ_title, size=9, bold=True,
               align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_text(hdr0.cells[1], 'Наименование операций из типового технологического процесса, '
                             'применяемого на предприятии', size=10, bold=True,
               align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_text(hdr0.cells[2], 'Параметры влияющие на нормирование', size=10, bold=True,
               align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_text(hdr1.cells[1], 'Содержание работы', size=10, bold=True,
               align=WD_ALIGN_PARAGRAPH.CENTER)

    # вертикальное объединение первого и третьего столбцов шапки
    hdr0.cells[0].merge(hdr1.cells[0])
    hdr0.cells[2].merge(hdr1.cells[2])
    for cell in (hdr0.cells[0], hdr0.cells[2]):
        _shade(cell)

    for c in cards:
        row = table.add_row()
        for idx, cell in enumerate(row.cells):
            cell.width = Twips(TABLE_WIDTHS[idx])
        _cell_text(row.cells[0], c['card'], size=10)
        _cell_text(row.cells[1], (c['title'] + '\n' + c['work']).strip(), size=10)
        params = c['params'].strip()
        if c.get('conditions'):
            head = '' if params.lower().rstrip().endswith('условия применения нормы:') else 'Условия применения нормы:\n'
            params = (params + '\n\n' + head + c['conditions']).strip()
        _cell_text(row.cells[2], params, size=10)
    return table


def add_notes(doc, notes):
    """notes: список dict(num='12', sub='1.4.10', lines=[...]) — lines с отступами уже готовые."""
    _para(doc, '', size=12)
    for note in notes:
        head = f"{note['num']}" + (f" ({note['sub']})" if note.get('sub') else '')
        lines = note['lines']
        first = lines[0] if lines else ''
        p = _para(doc, '', size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        _set_run(p.add_run(f'{head} '), size=12)
        _set_run(p.add_run(first), size=12)
        for line in lines[1:]:
            _para(doc, line, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY)


def add_table1_marker(doc):
    _para(doc, 'Таблица 1', size=12)
    _para(doc, '', size=12)


def add_agreement(doc):
    _para(doc, '', size=12)
    _para(doc, '', size=12)
    _para(doc, 'СОГЛАСУЮЩИЕ СТОРОНЫ:\t\t\t\t\t\t\t\t\t\tДата:\t\t\t\tПодпись:', size=11)
    _para(doc, '', size=11)
    rows = [
        'Начальник цеха №___\t\t\t\t\t\t\t\t\t\t\t\t______\t\t\t\t____________',
        'Должность (Ответственный за нормирование на предприятии)\t\t\t\t\t\t______\t\t\t\t____________',
        'Должность (Ответственный за КТТП на предприятии)\t\t\t\t\t\t\t______\t\t\t\t\t____________',
        'Должность (Ответственный за внедрение автоматизации процессов на предприятии)\t\t\t______\t\t\t\t____________',
        'Должность (Ответственный за внедрение автоматизации процессов)\t\t\t\t\t______\t\t\t\t____________',
    ]
    for r in rows:
        _para(doc, r, size=11)
    _para(doc, '', size=11)


# ----------------------------------------------------------------------------- очистка коэффициентов

_NUM = r'\d+(?:[.,]\d+)?'
_DASH = r'[—–\-−]'

_RE_BULLET_NUM = re.compile(rf'^[\s•·\-–—]*{_NUM}\s*{_DASH}\s*')
_RE_PREFIX_NUM = re.compile(rf'([.;:]\s*){_NUM}\s*{_DASH}\s+')
_RE_KOEF_NUM = re.compile(rf'(коэффициент[а-яё]*)\s+(?:равный\s+)?{_NUM}(?=\s*(?:[.,;)]|$))', re.I)
_RE_V_RAZMERE = re.compile(rf'в размере\s+{_NUM}\s*ч', re.I)
_RE_PERCENT = re.compile(r'\d+(?:[.,]\d+)?\s*%')
_RE_MULT = re.compile(rf'{_NUM}\s*[x×]\s*{_NUM}', re.I)
_RE_INLINE_SKOB = re.compile(rf'\(\s*коэффициент[а-яё]*\s+{_NUM}\s*\)', re.I)
_RE_SKOB_KOEF = re.compile(rf'\(\s*{_NUM}\s*{_DASH}\s*', re.I)


_NUM_TOKEN = re.compile(r'(?<![\w,.])\d+(?:[.,]\d+)?(?![\w,.])')
_RE_NORM_CH = re.compile(rf'\b(добавляют|добавляется|добавлять|добавляются|принимается|принимают)\s+{_NUM}\s*ч')
_RE_RAVNOY_CH = re.compile(rf'(устанавливается\s+)?равной\s+{_NUM}\s*ч', re.I)
_RE_V_RAZMERE_CH = re.compile(
    rf'(устанавливается\s+в\s+размере|принимается\s+в\s+размере)\s*[–—-]?\s*{_NUM}\s*ч', re.I)
_RE_ANY_CH = re.compile(rf'(?:[–—-]\s*)?{_NUM}\s*ч\b')
_RE_BULLET_CH = re.compile(rf'^[\s•·]*{_NUM}\s*ч\s*[–—]\s*')
_RE_SOSTAVIT_CH = re.compile(rf'составит\s+{_NUM}\s*ч')
_RE_TABLE_ROW = re.compile(r'^\s*[•·]?\s*\S+\s+(?:\S+\s+)?(?:\d+[.,]?\d*\s+){3,}')


_RE_KOEF_HEAD = re.compile(r'^\s*(?:•?\s*)?(к\s+норме\s+времени|к\s+расч[её]тной\s+формуле|'
                           r'коэффициенты(?:\s+к\s+расч[её]тной\s+формуле)?)\s*:?\s*$', re.I)


def clean_cell_text(text):
    """Убирает из текста карты числовые коэффициенты и табличные числовые ряды."""
    out, seen = [], set()
    text = str(text).replace('\r', '')
    # «1,30 – …; 1,15 – …» -> по одному пункту в строке
    text = re.sub(r'(?<=;)\s+(?=\d+[.,]?\d*\s*[–—-]\s)', '\n', text)
    text = re.sub(r'(?<=:)\s+(?=\d+[.,]?\d*\s*[–—-]\s)', '\n', text)
    # склеиваем жёсткий перенос строки (продолжение предложения со строчной буквы)
    text = re.sub(r'\n(?=[а-яё0-9(])', ' ', text)
    for raw in text.split('\n'):
        line = raw.strip()
        if not line:
            out.append('')
            continue
        if _RE_TABLE_ROW.match(raw):
            continue
        if len(_NUM_TOKEN.findall(line)) >= 4:
            continue

        # тип маркера сохраняем: «•» — параметр, «–» — условие/коэффициент
        had_bullet = line.startswith('•') or line.startswith('·')
        bulleted_num = bool(re.match(rf'^\s*[•·]?\s*{_NUM}\s*{_DASH}\s+', line))
        if bulleted_num:
            line = re.sub(rf'^\s*[•·]?\s*{_NUM}\s*{_DASH}\s+', '', line)
            prefix = '– '
        elif had_bullet:
            line = line.lstrip('•· \t')
            prefix = '• '
        else:
            prefix = ''

        if re.match(rf'^\s*[•·]?\s*{_NUM}\s*ч\s*[–—]\s+', line):
            line = re.sub(rf'^\s*[•·]?\s*{_NUM}\s*ч\s*[–—]\s+', '', line)
            prefix = '– '

        if line.lower().startswith('– '):
            prefix, line = '– ', line[2:]

        line = _RE_KOEF_HEAD.sub('Условия применения нормы:', prefix + line) if prefix == '' else line
        line = _RE_BULLET_CH.sub('', line)
        line = _RE_V_RAZMERE_CH.sub(lambda m: f'{m.group(1)} по нормативу', line)
        line = _RE_NORM_CH.sub(lambda m: f'{m.group(1)} время, установленное нормативом,', line)
        line = _RE_RAVNOY_CH.sub('устанавливается по нормативу', line)
        line = _RE_SOSTAVIT_CH.sub('составит величину, установленную нормативом', line)
        line = re.sub(rf'\bбрать\s+{_NUM}\s*ч', 'брать по нормативу', line)
        line = _RE_ANY_CH.sub('', line)
        line = re.sub(r'^\s*[а-яё]\s*[–—]\s+', '– ', line)
        line = re.sub(r'\s*,\s*,', ',', line)
        line = re.sub(r'\s+([,.;:])', r'\1', line)
        line = re.sub(r',\s*\.', '.', line)
        line = re.sub(r'(?<=[.!;])\s+\d{1,2}$', '', line)
        line = re.sub(r'\b(до|свыше|более|менее|от)\s*([;,.]|$)', r'\2', line)
        line = re.sub(r'\s{2,}', ' ', line).strip()
        if not line:
            continue
        full = prefix + line if prefix else line
        key = re.sub(r'\s+', ' ', full.lower())
        if key in seen and len(key) > 20:
            continue
        seen.add(key)
        out.append(full)

    text = strip_coefficients('\n'.join(out))
    # расчётные формулы и числовые значения норм в описательной части не приводим
    text = re.sub(r'Расч[её]тная формула[^.]*\.', '', text)
    text = re.sub(r'Расч[её]тные формулы[^.]*\.', '', text)
    text = re.sub(r'\b[TТ]\s*=\s*[^.;]+[.;]?', '', text)
    text = re.sub(r'[^\S\n]{2,}', ' ', text)
    text = re.sub(r'\n{3,}', '\n\n', text)
    text = re.sub(r'\n\s*[.;,]', '', text)
    return text.strip()


def strip_coefficients(text, keep_percent=True):
    """Убирает числовые значения коэффициентов, оставляя их описание.

    «• 0,90 — закладных;» -> «– закладных;»
    «применяется коэффициент 1,20.» -> «применяется коэффициент.»
    «в размере 5,4 ч» -> «в размере, установленном нормативом»
    """
    out_lines = []
    for raw in str(text).replace('\r', '').split('\n'):
        line = raw.strip()
        if not line:
            out_lines.append('')
            continue
        bullet = line.lstrip('•·-–— \t').startswith('') and (line.startswith('•') or line.startswith('·')
                                                             or re.match(rf'^{_NUM}\s*{_DASH}', line))
        # «1,20 – текст» / «• 1,2 — текст» -> «– текст»
        if re.match(rf'^\s*[•·]?\s*{_NUM}\s*{_DASH}\s+', line):
            line = re.sub(rf'^\s*[•·]?\s*{_NUM}\s*{_DASH}\s+', '– ', line)
        elif line.startswith('•') or line.startswith('·'):
            line = '– ' + line.lstrip('•· \t')
        # числа после точки с запятой внутри строки: «; 1,2 – при ...»
        line = _RE_PREFIX_NUM.sub(lambda m: f'{m.group(1)} – ', line)
        line = _RE_INLINE_SKOB.sub('', line)
        line = _RE_KOEF_NUM.sub(lambda m: m.group(1), line)
        line = _RE_V_RAZMERE.sub('в размере, установленном нормативом', line)
        line = re.sub(rf'\s*{_DASH}\s*{_NUM}\s*{_DASH}\s*', ' ', line)
        line = re.sub(r'\s{2,}', ' ', line).strip()
        out_lines.append(line)
    text = '\n'.join(out_lines)
    text = re.sub(r'\n{3,}', '\n\n', text)
    return text.strip()
