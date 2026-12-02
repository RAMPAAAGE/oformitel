import copy
import math

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

from checks import has_leader
from word_helpers import break_before, clean, has_picture, has_sect, is_heading_style, page_breaks, split_toc

# Заголовки делаем как у человека: обычный абзац, жирный, по центру.
# Оглавление - обычный текст: без полей, без ссылок, номера страниц считаем сами.
# Тогда Word ничего не пересчитывает и после «Разрешить редактирование» всё остаётся как было.

FIELDS_TO_REMOVE = ("TOC", "PAGEREF", "HYPERLINK")
CHAR_WIDTH = 0.47  # средняя ширина буквы Times New Roman в долях размера шрифта
LINE_HEIGHT = 1.15  # высота строки при одинарном интервале в долях размера шрифта


def style_value(style, name):
    # ищем настройку в стиле и в стилях, на которых он основан
    while style is not None:
        value = getattr(style.paragraph_format, name)
        if value is not None:
            return value
        style = style.base_style
    return None


def style_numbering(style):
    while style is not None:
        settings = style.element.pPr
        if settings is not None and settings.find(qn("w:numPr")) is not None:
            return settings.find(qn("w:numPr"))
        style = style.base_style
    return None


def make_plain_heading(p, doc, profile):
    old_style = p.style
    page_break = style_value(old_style, "page_break_before") if old_style is not None else None
    numbering = style_numbering(old_style) if old_style is not None else None
    if is_heading_style(p):
        p.style = doc.styles["Normal"]
    settings = p._p.get_or_add_pPr()
    for element in settings.findall(qn("w:outlineLvl")):
        settings.remove(element)
    if numbering is not None and settings.find(qn("w:numPr")) is None:
        # номер главы был в стиле - переносим его в сам абзац (на правильное место, Word следит за порядком)
        place = settings.get_or_add_numPr()
        for child in numbering:
            place.append(copy.deepcopy(child))

    text = p.text.strip()
    if text == "" or len(text) > 150:
        return
    if page_break and not break_before(p):
        p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        if run.text.strip():
            run.font.bold = True
            run.font.name = profile["font_name"]
            run.font.size = Pt(profile["font_size_pt"])


def make_plain_headings(doc, layout, profile):
    themes = set(layout["theme_el"])
    for p in doc.paragraphs:
        has_level = p._p.pPr is not None and p._p.pPr.find(qn("w:outlineLvl")) is not None
        if p._p in themes or is_heading_style(p) or has_level:
            make_plain_heading(p, doc, profile)


def field_name(text):
    words = text.split()
    return words[0].upper() if words else ""


def remove_fields(doc):
    # убираем поля оглавления и номеров страниц, оставляя их текст
    body = doc.element.body
    runs = list(body.iter(qn("w:r")))
    opened = []  # для каждого открытого поля: [код, служебные части]
    to_remove = []
    for run in runs:
        mark = run.find(qn("w:fldChar"))
        code = run.find(qn("w:instrText"))
        if mark is not None:
            kind = mark.get(qn("w:fldCharType"))
            if kind == "begin":
                opened.append(["", [run]])
            elif opened:
                opened[-1][1].append(run)
                if kind == "end":
                    name, parts = opened.pop()
                    if field_name(name) in FIELDS_TO_REMOVE:
                        to_remove.extend(parts)
        elif code is not None and opened:
            opened[-1][0] += code.text or ""
            opened[-1][1].append(run)
    for run in to_remove:
        if run.getparent() is not None:
            run.getparent().remove(run)

    for simple in list(body.iter(qn("w:fldSimple"))):
        if field_name(simple.get(qn("w:instr")) or "") in FIELDS_TO_REMOVE:
            for child in list(simple):
                simple.addprevious(child)
            simple.getparent().remove(simple)

    # ссылки внутри документа (на заголовки) убираем, ссылки на сайты оставляем
    for link in list(body.iter(qn("w:hyperlink"))):
        if link.get(qn("w:anchor")) is not None and link.get(qn("r:id")) is None:
            for child in list(link):
                link.addprevious(child)
            link.getparent().remove(link)

    settings = doc.settings.element
    for element in settings.findall(qn("w:updateFields")):
        settings.remove(element)


def picture_height(element):
    biggest = 0
    for extent in element.iter(qn("wp:extent")):
        height = extent.get("cy")
        if height is not None and height.isdigit():
            biggest = max(biggest, int(height) / 12700)  # EMU -> пункты
    return biggest


def line_height(p, profile):
    # высота строки абзаца: его собственный интервал, иначе интервал из профиля
    size = profile["font_size_pt"]
    spacing = p.paragraph_format.line_spacing
    if spacing is None and p.style is not None:
        spacing = style_value(p.style, "line_spacing")
    if spacing is None:
        spacing = profile["line_spacing"]
    if isinstance(spacing, float) and spacing < 5:
        return size * LINE_HEIGHT * spacing
    return max(size, spacing.pt)


def count_pages(doc, profile):
    # примерно раскладываем текст по страницам, как это сделает Word
    section = doc.sections[0]
    width = (section.page_width - section.left_margin - section.right_margin) / 12700
    height = (section.page_height - section.top_margin - section.bottom_margin) / 12700
    size = profile["font_size_pt"]
    small_line = size * LINE_HEIGHT
    letters_in_line = max(10, int(width / (size * CHAR_WIDTH)))

    pages = {}
    page = 1
    used = 0.0

    def new_page():
        nonlocal page, used
        if used > 0:
            page += 1
            used = 0.0

    def add(amount, whole):
        # whole - картинку и строку таблицы не разрываем
        nonlocal page, used
        if used + amount <= height + 4:  # Word разрешает строке чуть-чуть залезть на поле
            used += amount
            return
        if whole or used == 0:
            if used > 0:
                page += 1
            used = min(amount, height)
            return
        amount -= height - used
        page += 1
        while amount > height:
            amount -= height
            page += 1
        used = amount

    for element in doc.element.body:
        if element.tag == qn("w:p"):
            p = Paragraph(element, doc._body)
            if break_before(p):
                new_page()
            text = p.text.strip()
            first_break = page_breaks(element)
            if first_break and text == "":
                new_page()
                pages[element] = page
                continue
            pages[element] = page
            line = line_height(p, profile)
            if has_picture(p):
                add(picture_height(element) + 8, True)
            else:
                lines = max(1, math.ceil(len(text) / letters_in_line))
                add(lines * line, False)
            if first_break or has_sect(element):
                new_page()
        elif element.tag == qn("w:tbl"):
            for row in element.iter(qn("w:tr")):
                cells = row.findall(qn("w:tc")) or [row]
                cell_letters = max(5, letters_in_line // len(cells))
                rows = 1
                for cell in cells:
                    for par in cell.iter(qn("w:p")):
                        text = "".join(t.text or "" for t in par.iter(qn("w:t")))
                        rows = max(rows, math.ceil(len(text) / cell_letters))
                add(rows * small_line + 4, True)
    return pages


def set_toc_entry(p, title, page, width):
    runs = p.runs
    if not runs:
        return
    runs[0].text = title + "\t" + str(page)
    for run in runs[1:]:
        run._r.getparent().remove(run._r)
    if not has_leader(p):
        p.paragraph_format.tab_stops.add_tab_stop(Cm(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)


def find_theme(title, themes, used):
    name = clean(title)
    for p in themes:
        if p._p not in used and clean(p.text) == name:
            return p
    for p in themes:
        # «1. Введение» в оглавлении и «Введение» в тексте
        if p._p not in used and (clean(p.text) in name or name in clean(p.text)) and clean(p.text) != "":
            return p
    return None


def write_toc_pages(doc, layout, profile):
    entries = [p for p in layout["toc"] if p.text.strip() != ""]
    if not entries:
        return False
    toc_set = set(p._p for p in entries)
    themes = [p for p in layout["themes"] if p._p not in toc_set and clean(p.text) not in ("оглавление", "содержание")]
    pages = count_pages(doc, profile)
    section = doc.sections[0]
    width = section.page_width.cm - section.left_margin.cm - section.right_margin.cm
    used = set()
    written = False
    for p in entries:
        title = split_toc(p.text)[0]
        theme = find_theme(title, themes, used)
        if theme is None or theme._p not in pages:
            continue
        used.add(theme._p)
        set_toc_entry(p, title, pages[theme._p], width)
        written = True
    return written


def finish_headings_and_toc(doc, layout, profile):
    # layout считаем до замены стилей: заголовки ищутся в том числе по стилю
    remove_fields(doc)
    make_plain_headings(doc, layout, profile)
    return write_toc_pages(doc, layout, profile)


def check_plain_headings(doc):
    # критерий 16: заголовки - обычный текст (без сворачивания), оглавление - без полей и ссылок
    for p in doc.paragraphs:
        if is_heading_style(p):
            return False
        if p._p.pPr is not None and p._p.pPr.find(qn("w:outlineLvl")) is not None:
            return False
    body = doc.element.body
    for code in body.iter(qn("w:instrText")):
        if field_name(code.text or "") in FIELDS_TO_REMOVE:
            return False
    for simple in body.iter(qn("w:fldSimple")):
        if field_name(simple.get(qn("w:instr")) or "") in FIELDS_TO_REMOVE:
            return False
    return doc.settings.element.find(qn("w:updateFields")) is None
