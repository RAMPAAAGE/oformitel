import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from layout import all_paragraphs, analyze_layout, get_role
from profiles import DOCUMENT_TYPES
from punctuation import BIBLIO, apply_edits, find_edits, get_nodes, heading_edit, make_changes, spell_words
from word_helpers import (
    before, break_before, clean, get_alignment, get_space, has_decoration, has_tag, get_bold, get_font, get_indent, get_runs, get_size, get_spacing,
    has_num, has_picture, has_sect, is_caption, is_table_caption, page_breaks, prev_par, section_number,
    split_dots, split_space_page, starts_with_break,
)

SPACING_ROLES = ["body", "heading", "list", "center", "caption"]
JUSTIFY_ROLES = ["body", "list"]  # по ширине весь текст, а заголовки - по центру
LONG_HEADING = 150  # длинный "заголовок" - это обычный текст, которому дали стиль заголовка
ZERO_SPACE_ROLES = ["body", "list", "heading", "caption"]
# один и тот же раздел в разных работах называют по-разному
OTHER_NAMES = {
    "список литературы": ["список использованных источников", "список использованной литературы",
                          "список источников", "литература", "источники"],
}


def is_a4(section):
    # A4 - 21 × 29,7 см; альбомные страницы (широкие таблицы) тоже подходят
    try:
        sizes = sorted([section.page_width.cm, section.page_height.cm])
    except (ValueError, TypeError, AttributeError):
        return False
    return abs(sizes[0] - 21) < 0.1 and abs(sizes[1] - 29.7) < 0.1


def check_margins(doc, profile):
    want = [profile["margin_top_cm"], profile["margin_bottom_cm"],
            profile["margin_left_cm"], profile["margin_right_cm"]]
    for section in doc.sections:
        if not is_a4(section):
            return False
        try:
            got = [section.top_margin.cm, section.bottom_margin.cm,
                   section.left_margin.cm, section.right_margin.cm]
        except (ValueError, TypeError, AttributeError):
            return False
        for real, needed in zip(got, want):
            if abs(real - needed) > 0.05:  # допуск полмиллиметра
                return False
    return True


def check_font(doc, profile, layout):
    for p in all_paragraphs(doc, layout, True):
        for run in get_runs(p):
            if run.text.strip() and get_font(run, p) != profile["font_name"]:
                return False
    return True


def check_size(doc, profile, layout):
    # титульный лист не проверяем: там по правилам бывают крупные буквы
    for p in all_paragraphs(doc, layout, False):
        for run in get_runs(p):
            if run.text.strip():
                size = get_size(run, p)
                if size is None or abs(size - profile["font_size_pt"]) > 0.5:
                    return False
    return True


def check_spacing(doc, profile, layout):
    for p in doc.paragraphs:
        if get_role(p, layout) in SPACING_ROLES:
            spacing = get_spacing(p)
            if spacing is None or abs(spacing - profile["line_spacing"]) > 0.05:
                return False
    return True


def needed_alignment(p, role):
    # как должен быть выровнен абзац: заголовки - по центру, текст - по ширине
    if role == "heading" and len(p.text.strip()) <= LONG_HEADING:
        return WD_ALIGN_PARAGRAPH.CENTER
    if role in JUSTIFY_ROLES or role == "heading":
        return WD_ALIGN_PARAGRAPH.JUSTIFY
    return None  # подписи, картинки и строки по центру не трогаем


def check_alignment(doc, layout):
    for p in doc.paragraphs:
        needed = needed_alignment(p, get_role(p, layout))
        if needed is not None and get_alignment(p) != needed:
            return False
    return True


def check_paragraph_spaces(doc, layout):
    # интервалы перед и после абзаца - 0; отступы слева и справа - 0 (у списков отступ делает сам Word)
    for p in doc.paragraphs:
        role = get_role(p, layout)
        if role not in ZERO_SPACE_ROLES:
            continue
        names = ["space_before", "space_after"]
        if role != "list":
            names += ["left_indent", "right_indent"]
        for name in names:
            value = get_space(p, name)
            if name.startswith("space") and value is None:
                return False
            if value is not None and abs(value) > 0.5:
                return False
    return True


def check_decoration(doc, layout):
    for p in all_paragraphs(doc, layout, True):
        for run in get_runs(p):
            if run.text.strip() and has_decoration(run, p):
                return False
    return True


def check_indent(doc, profile, layout):
    for p in doc.paragraphs:
        if get_role(p, layout) == "body":
            if abs(get_indent(p) - profile["first_line_indent_cm"]) > 0.1:
                return False
    return True


# Правильно: на титульном листе и в оглавлении номера нет, со введения - есть.

def is_typed_num(p):
    # абзац, в котором руками набран только номер страницы: "7"
    text = p.text.strip()
    if text == "" or has_num(p):
        return False
    return text.isdigit() and text.isascii() and len(text) <= 3


def has_trailing_num(p):
    # номер страницы набран руками в конце абзаца: "...текст.<Enter><табы>7"
    if is_typed_num(p):
        return False
    text = p.text.rstrip()
    if "\n" not in text:
        return False
    last = text.split("\n")[-1].strip()
    return last.isdigit() and last.isascii() and len(last) <= 3


def find_typed_nums(doc, layout):
    result = []
    for p in doc.paragraphs:
        if p._p in layout["title_el"]:
            continue
        if is_typed_num(p) or has_trailing_num(p):
            result.append(p)
    return result


def is_page_code(text):
    # код поля "номер страницы" в Word начинается со слова PAGE
    words = (text or "").split()
    return len(words) > 0 and words[0] == "PAGE"


def has_page_field(sections, i):
    # Колонтитул "как в предыдущем разделе" - тогда смотрим предыдущий раздел
    while i > 0 and sections[i].footer.is_linked_to_previous:
        i -= 1
    footer = sections[i].footer
    if footer.is_linked_to_previous:
        return False
    for code in footer._element.iter(qn("w:instrText")):
        if is_page_code(code.text):
            return True
    for field in footer._element.iter(qn("w:fldSimple")):
        if is_page_code(field.get(qn("w:instr"))):
            return True
    return False


def check_numbers(doc, layout):
    sections = doc.sections
    intro = layout["first_section"]
    if find_typed_nums(doc, layout):
        return False  # номера набраны руками - после нумерации будет два номера

    if intro is None:
        for i in range(len(sections)):
            if not has_page_field(sections, i):
                return False
        return True

    if intro._p.getprevious() is None:
        first = 0  # введение в самом начале документа
    else:
        prev = prev_par(intro)
        if prev is None or not has_sect(prev):
            return False  # перед введением нет разрыва раздела
        first = section_number(intro)

    for i, section in enumerate(sections):
        has_number = has_page_field(sections, i)
        if i < first and has_number:
            return False  # номер стоит на титульном листе или в оглавлении
        if i >= first:
            if not has_number or section.different_first_page_header_footer:
                return False
            if section._sectPr.find(qn("w:pgNumType")) is not None:
                return False  # нумерация начинается заново
    return True


# Правильно: между названием и номером стоит табуляция с точками (её делает сам Word),
# а не точки, набранные руками.

def has_leader(p):
    if 'w:leader="dot"' in p._p.xml:
        return True
    return p.style is not None and 'w:leader="dot"' in p.style.element.xml


def check_toc(doc, layout):
    for p in layout["toc"]:
        text = p.text.strip()
        if text == "":
            continue
        if split_dots(text) is not None:
            return False  # точки набраны руками
        if "\t" not in text and split_space_page(text) is not None:
            return False  # номер страницы отделён пробелом, а не табуляцией
        if "\t" in text and not has_leader(p):
            return False
    return True


def caption_below(p):
    for element in p._p.itersiblings(qn("w:p")):
        next_p = Paragraph(element, p._parent)
        if next_p.text.strip() != "":
            return is_caption(next_p.text)
        if has_picture(next_p):
            return False
    return False


def has_caption(p):
    # подпись может быть строкой внутри абзаца с картинкой или в следующем абзаце
    for line in p.text.split("\n"):
        if is_caption(line):
            return True
    return caption_below(p) or is_table_picture(p)


def is_table_picture(p):
    # таблица, вставленная картинкой: подпись "Таблица 1" в том же абзаце или строкой выше
    for line in p.text.split("\n"):
        if is_table_caption(line):
            return True
    element = prev_par(p)
    while element is not None:
        previous = Paragraph(element, p._parent)
        if previous.text.strip() != "":
            return is_table_caption(previous.text)
        if has_picture(previous):
            return False
        element = prev_par(previous)
    return False


def check_captions(doc, layout):
    for p in doc.paragraphs:
        if p._p in layout["title_el"]:
            continue
        if has_picture(p) and not has_caption(p):
            return False
    return True


def text_tables(doc, layout):
    # таблицы основного текста: таблицу на титульном листе (её делают для разметки) не считаем
    title = set(layout["title_el"])
    result = []
    for table in doc.tables:
        on_title = False
        for element in table._tbl.itersiblings():
            if element in title:
                on_title = True
                break
        if not on_title:
            result.append(table)
    return result


def has_table_caption(table):
    # подпись над таблицей: "Таблица 1 - Название" или "Таблица 1" и название строкой ниже
    found = 0
    for element in table._tbl.itersiblings(preceding=True):
        if element.tag != qn("w:p"):
            return False
        text = Paragraph(element, table._parent).text.strip()
        if text == "":
            continue
        if is_table_caption(text):
            return True
        found += 1
        if found == 2:
            return False
    return False


def check_table_captions(doc, layout):
    for table in text_tables(doc, layout):
        if not has_table_caption(table):
            return False
    return True


def new_page(p):
    if break_before(p) or starts_with_break(p):
        return True
    for element in reversed(before(p)):
        if has_sect(element) or page_breaks(element):
            return True
        prev = Paragraph(element, p._parent)
        if prev.text.strip() != "" or has_picture(prev):
            return False
    return True  # перед абзацем ничего нет - это первая страница


def title_runs(p):
    # если в абзаце после названия идёт текст, берём куски до первого переноса строки
    runs = get_runs(p)
    if "\n" not in p.text:
        return runs
    result = []
    for run in runs:
        result.append(run)
        if run._r.find(qn("w:br")) is not None:
            break
    return result


def title_is_bold(p):
    for run in title_runs(p):
        if run.text.strip() and not get_bold(run, p):
            return False
    return True


def check_themes(layout):
    for p in layout["themes"]:
        if not new_page(p) or not title_is_bold(p):
            return False
    return True


def punct_work(doc, layout, apply=False):
    # apply=True - сразу вносит правки. Возвращает список «было -> стало»
    changes = []
    biblio = False  # список литературы оформляется по своим правилам, его не трогаем
    prev_dot = None
    for p in doc.paragraphs:
        if p._p in layout["theme_el"] and clean(p.text.split("\n")[0]) in BIBLIO:
            biblio = True
        if biblio or is_typed_num(p):
            continue
        role = get_role(p, layout)
        nodes, text = get_nodes(p)
        long_heading = role == "heading" and len(text.strip()) > 100  # текст, которому дали стиль заголовка
        if role in ("body", "list") or long_heading:
            edits, prev_dot = find_edits(text, role == "list", not has_picture(p), prev_dot)
        elif p._p in layout["theme_el"]:
            edits = heading_edit(text)
            prev_dot = None
        else:
            edits = []
            prev_dot = None
        if apply:
            apply_edits(nodes, edits)
        changes += make_changes(text, edits)
    return changes


def check_punct(doc, layout):
    return punct_work(doc, layout) == []


def cm_text(value):
    # 2.0 -> "2", 1.5 -> "1,5"
    return ("%g" % round(value, 2)).replace(".", ",")


def margins_description(doc, profile):
    # например: "левое 2 → 3 см, правое 2 → 1,5 см"
    section = doc.sections[0]
    sides = [
        ("верхнее", section.top_margin, profile["margin_top_cm"]),
        ("нижнее", section.bottom_margin, profile["margin_bottom_cm"]),
        ("левое", section.left_margin, profile["margin_left_cm"]),
        ("правое", section.right_margin, profile["margin_right_cm"]),
    ]
    parts = []
    if not is_a4(section):
        parts.append("формат листа → A4")
    for name, real, needed in sides:
        if real is None:
            continue
        if abs(real.cm - needed) > 0.05:
            parts.append(name + " " + cm_text(real.cm) + " → " + cm_text(needed) + " см")
    return ", ".join(parts)


def structure_warnings(doc, profile):
    document_type = profile.get("document_type", "free")
    rules = profile.get("structure") or DOCUMENT_TYPES.get(document_type, DOCUMENT_TYPES["free"])
    layout = analyze_layout(doc)
    warnings = []

    if rules.get("title_page") and not layout["title"]:
        warnings.append("Не найден обязательный титульный лист. Создайте его на вкладке «Титульный лист».")
    if rules.get("toc") and not layout["toc"]:
        warnings.append("В документе не найдено обязательное оглавление.")

    headings = set()
    for p in layout["themes"]:
        if p.text.strip():
            headings.add(clean(p.text))
    for section in rules.get("sections", []):
        names = [section] + OTHER_NAMES.get(section, [])
        if not headings.intersection(names):
            warnings.append("Не найден обязательный раздел «" + section.capitalize() + "».")
    return warnings


def spell_warning(doc):
    words = []
    for word in spell_words(doc):
        if word not in words:
            words.append(word)
    if not words:
        return []
    shown = ", ".join("«" + word + "»" for word in words[:10])
    more = ""
    if len(words) > 10:
        more = " и ещё " + str(len(words) - 10)
    return ["Word подчеркнул красной линией слова: " + shown + more + ". Проверьте их правописание вручную."]


def referenced_numbers(text, word_start):
    # номера после "рис." / "рисунке" / "табл." и т.п.: "рис. 2", "рис. 1, 2 и 4", "рис. 3–5"
    numbers = set()
    pattern = word_start + r"[а-яё]*\.?\s*(\d+(?:\s*(?:,|и|–|—|-)\s*\d+)*)"
    for match in re.finditer(pattern, text):
        parts = re.split(r"\s*(,|и)\s*", match.group(1))
        for part in parts:
            ends = re.split(r"\s*[–—-]\s*", part)
            if ends[0].isdigit() and ends[-1].isdigit():
                for n in range(int(ends[0]), int(ends[-1]) + 1):
                    numbers.add(n)
    return numbers


def missing_references(doc, layout):
    # на каждый рисунок и таблицу в тексте должна быть ссылка: "(рис. 2)", "в таблице 1"
    text = ""
    for p in doc.paragraphs:
        if get_role(p, layout) in ("body", "list"):
            text += p.text.lower() + "\n"
    pictures = 0
    for p in doc.paragraphs:
        if p._p not in layout["title_el"] and has_picture(p) and not is_table_picture(p):
            pictures += 1  # таблица, вставленная картинкой, - это таблица, а не рисунок
    on_pictures = referenced_numbers(text, "рис")
    on_tables = referenced_numbers(text, "табл")
    missing = []
    for n in range(1, pictures + 1):
        if n not in on_pictures:
            missing.append("рис. " + str(n))
    for n in range(1, len(text_tables(doc, layout)) + 1):
        if n not in on_tables:
            missing.append("таблица " + str(n))
    return missing


def find_warnings(doc):
    layout = analyze_layout(doc)
    warnings = []
    if layout["first_section"] is None:
        warnings.append("Не найден первый раздел работы (например, «Введение»): "
                        "номера страниц поставлены на все страницы, кроме первой.")
    if has_tag(doc.element.body, "w:object"):
        warnings.append("В документе есть объект из другой программы (например, таблица Excel). "
                        "Таблицы нужно делать средствами Word: «Вставка» → «Таблица».")
    missing = missing_references(doc, layout)
    if missing:
        warnings.append("В тексте не найдены ссылки на: " + ", ".join(missing)
                        + ". На каждый рисунок и таблицу нужна ссылка, например «(рис. 1)».")
    return warnings
