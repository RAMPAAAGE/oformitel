import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from layout import table_paragraphs
from punctuation import apply_edits, get_nodes
from word_helpers import (
    break_before, clean, has_picture, has_sect, is_heading_style, page_breaks,
    starts_with_break,
)

# Список литературы: источники должны идти по алфавиту -
# сначала русские, потом иностранные. Номера в тексте ("[11]") меняем вслед за списком.

BIBLIO_NAMES = [
    "список литературы", "список использованных источников", "список использованной литературы",
    "список источников", "литература", "список использованной литературы и источников",
]
TYPED_NUMBER = re.compile(r"^\s*\[?\d{1,3}\s*[.)\]]\s*")  # "1. ", "2) ", "[3] " в начале строки
REFERENCE = re.compile(r"\[(\d{1,3}(?:\s*[,;–—-]\s*\d{1,3})*)([^\[\]]{0,40})\]")  # [11], [2, 5], [3-4, с. 7]


def find_biblio(doc, layout):
    # находит заголовок списка литературы и строки источников под ним
    paragraphs = doc.paragraphs
    start = None
    for i, p in enumerate(paragraphs):
        if p._p in layout["toc_el"] or p._p in layout["title_el"]:
            continue
        if clean(p.text) in BIBLIO_NAMES:
            start = i  # берём последний такой заголовок
    if start is None:
        return None, []

    # идём по абзацам сразу после заголовка, пока список не кончится:
    # таблица, картинка, новая страница или следующий раздел («Приложение 1»)
    heading = paragraphs[start]
    entries = []
    for element in heading._p.itersiblings():
        if element.tag != qn("w:p"):
            break  # таблица или конец раздела документа
        p = Paragraph(element, heading._parent)
        text = p.text.strip()
        if p._p in layout["theme_el"] or is_heading_style(p) or has_picture(p):
            break
        if break_before(p) or starts_with_break(p) or clean(text).startswith("приложени"):
            break
        if text != "":
            entries.append(p)
        if page_breaks(p._p) or has_sect(p._p):
            break  # после этой строки начинается новая страница
    return heading, entries


def can_sort(entries):
    # если список разбит на части ("Книги:", "Интернет-ресурсы:") - порядок не трогаем
    if len(entries) < 2:
        return False
    for p in entries:
        text = p.text.strip()
        if text.endswith(":") or len(text) < 15:
            return False
    return True


def typed_numbers(entries):
    # номера набраны руками ("1. Иванов...")? - тогда их надо будет переписать
    for p in entries:
        if not TYPED_NUMBER.match(p.text):
            return False
    return True


def sort_key(text):
    text = TYPED_NUMBER.sub("", text, count=1).strip().lower().replace("ё", "е")
    while text and not text[0].isalnum():
        text = text[1:]  # кавычки и скобки в начале не считаем
    first = text[:1]
    if "а" <= first <= "я":
        group = 0  # сначала русские источники
    elif "a" <= first <= "z":
        group = 1  # потом иностранные
    else:
        group = 2  # всё остальное (цифры и т.п.) - в конце
    return (group, text)


def check_biblio(doc, layout):
    heading, entries = find_biblio(doc, layout)
    if not can_sort(entries):
        return True
    keys = [sort_key(p.text) for p in entries]
    return keys == sorted(keys)


def renumber_references(doc, layout, heading, new_numbers):
    # [11] -> [3]: номера источников в тексте до списка литературы
    paragraphs = []
    for p in doc.paragraphs:
        if p._p is heading._p:
            break
        if p._p not in layout["title_el"]:
            paragraphs.append(p)
    for table in doc.tables:
        paragraphs += table_paragraphs(table)

    for p in paragraphs:
        nodes, text = get_nodes(p)
        edits = []
        for match in REFERENCE.finditer(text):
            numbers = []
            for part in re.split(r"\s*[,;]\s*", match.group(1)):
                ends = re.split(r"\s*[–—-]\s*", part)
                if len(ends) == 2:
                    numbers += list(range(int(ends[0]), int(ends[1]) + 1))  # "3-5" -> 3, 4, 5
                else:
                    numbers.append(int(ends[0]))
            if any(n not in new_numbers for n in numbers):
                continue  # ссылка не на этот список - не трогаем
            changed = sorted(set(new_numbers[n] for n in numbers))
            new_text = ", ".join(str(n) for n in changed)
            if new_text != match.group(1):
                edits.append((match.start(1), match.end(1), new_text))
        if edits:
            apply_edits(nodes, edits)


def sort_biblio(doc, layout):
    heading, entries = find_biblio(doc, layout)
    if not can_sort(entries):
        return False
    numbered_by_hand = typed_numbers(entries)

    order = sorted(range(len(entries)), key=lambda i: sort_key(entries[i].text))
    if order == list(range(len(entries))):
        return False

    # новый номер каждого источника: был 11-м, стал 3-м
    new_numbers = {}
    for new_place, old_place in enumerate(order):
        new_numbers[old_place + 1] = new_place + 1
    renumber_references(doc, layout, heading, new_numbers)

    # переставляем абзацы: ставим метки на места строк, потом кладём на метки строки в новом порядке
    marks = []
    for p in entries:
        mark = OxmlElement("w:p")
        p._p.addprevious(mark)
        marks.append(mark)
    for mark, old_place in zip(marks, order):
        mark.addprevious(entries[old_place]._p)
        mark.getparent().remove(mark)

    if numbered_by_hand:
        for new_place, old_place in enumerate(order):
            p = entries[old_place]
            nodes, text = get_nodes(p)
            found = TYPED_NUMBER.match(text)
            apply_edits(nodes, [(found.start(), found.end(), str(new_place + 1) + ". ")])
    return True
