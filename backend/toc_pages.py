import copy

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from word_helpers import clean, has_picture, split_toc

# Номера страниц в оглавлении.
# Сама программа страницы посчитать не может: на какой странице окажется заголовок,
# знает только Word, когда раскладывает текст по листам. Поэтому делаем так:
#   1) на каждый заголовок ставим невидимую закладку;
#   2) вместо номера, набранного руками, ставим поле PAGEREF - "номер страницы, где эта закладка";
#   3) просим Word обновить поля при открытии файла - и он сам впишет правильные номера.

BOOKMARK_PREFIX = "_TocOform"  # имя с "_" в начале - закладка скрыта от пользователя
# что в settings.xml идёт после <w:updateFields> (Word строго следит за порядком)
AFTER_UPDATE_FIELDS = [
    "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
    "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType",
    "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
]


def word_beginnings(text):
    # первые 5 букв слов: "Начало разработки" -> ["начал", "разра"]
    result = []
    for word in clean(text).replace(".", " ").split():
        if len(word) >= 3:
            result.append(word[:5])
    return result


def similarity(toc_title, text):
    # какая часть слов из строки оглавления есть в заголовке (от 0 до 1)
    words = word_beginnings(toc_title)
    if not words:
        return 0
    other = word_beginnings(text)
    same = 0
    for word in words:
        if word in other:
            same += 1
    return same / len(words)


def find_heading(toc_title, paragraphs, start):
    # ищем заголовок для строки оглавления, начиная с абзаца start
    # (заголовки идут в том же порядке, что и в оглавлении)
    best = None
    best_score = 0.6  # меньше - уже не похоже
    for i in range(start, len(paragraphs)):
        p = paragraphs[i]
        text = p.text.strip()
        if text == "" or len(text) > len(toc_title) * 2 + 30 or has_picture(p):
            continue
        if clean(text) == clean(toc_title):
            return i
        score = similarity(toc_title, text)
        if score > best_score:
            best = i
            best_score = score
    return best


def has_field(p):
    return p._p.find(".//" + qn("w:fldChar")) is not None or p._p.find(".//" + qn("w:fldSimple")) is not None


def next_bookmark_id(doc):
    biggest = 0
    for element in doc.element.body.iter(qn("w:bookmarkStart")):
        value = element.get(qn("w:id"))
        if value is not None and value.isdigit():
            biggest = max(biggest, int(value))
    return biggest + 1


def add_bookmark(p, name, number):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(number))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(number))
    # закладку ставим прямо перед текстом: если в начале абзаца разрыв страницы,
    # закладка до него показала бы номер предыдущей страницы
    for run in p._p.iter(qn("w:r")):
        if run.find(qn("w:t")) is not None:
            run.addprevious(start)
            break
    else:
        p._p.append(start)
    p._p.append(end)


def field_run(style, kind=None, instruction=None, text=None):
    run = OxmlElement("w:r")
    if style is not None:
        run.append(copy.deepcopy(style))
    if kind is not None:
        part = OxmlElement("w:fldChar")
        part.set(qn("w:fldCharType"), kind)
    elif instruction is not None:
        part = OxmlElement("w:instrText")
        part.set(qn("xml:space"), "preserve")
        part.text = instruction
    else:
        part = OxmlElement("w:t")
        part.text = text
    run.append(part)
    return run


def put_page_field(p, bookmark):
    # "Введение<tab>3" -> "Введение<tab>{PAGEREF закладка}", старый номер остаётся, пока Word не обновит
    title, page = split_toc(p.text)
    runs = p.runs
    if not runs or title == "" or "\t" not in p.text or p._p.find(qn("w:hyperlink")) is not None:
        return False
    style = runs[0]._r.find(qn("w:rPr"))
    runs[0].text = title + "\t"
    for run in runs[1:]:
        run._r.getparent().remove(run._r)
    after = runs[0]._r
    for new_run in [
        field_run(style, kind="begin"),
        field_run(style, instruction=" PAGEREF " + bookmark + " \\h "),
        field_run(style, kind="separate"),
        field_run(style, text=page or "1"),
        field_run(style, kind="end"),
    ]:
        after.addnext(new_run)
        after = new_run
    return True


def ask_word_to_update_fields(doc):
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is not None:
        return
    element = OxmlElement("w:updateFields")
    element.set(qn("w:val"), "true")
    for name in AFTER_UPDATE_FIELDS:
        found = settings.find(qn("w:" + name))
        if found is not None:
            found.addprevious(element)
            return
    settings.append(element)


def link_toc_pages(doc, layout):
    # возвращает True, если номера в оглавлении теперь обновляются сами
    entries = [p for p in layout["toc"] if p.text.strip() != ""]
    if not entries:
        return False
    if any(has_field(p) for p in entries):
        # оглавление уже собрано Word'ом (или нами) - номера в нём и так поля
        ask_word_to_update_fields(doc)
        return True

    toc_set = set(p._p for p in entries)
    last_toc = None
    paragraphs = list(doc.paragraphs)
    for i, p in enumerate(paragraphs):
        if p._p in toc_set:
            last_toc = i
    text_paragraphs = paragraphs[last_toc + 1:]

    number = next_bookmark_id(doc)
    start = 0
    linked = 0
    for p in entries:
        title = split_toc(p.text)[0]
        found = find_heading(title, text_paragraphs, start)
        if found is None:
            continue
        name = BOOKMARK_PREFIX + str(number)
        if put_page_field(p, name):
            add_bookmark(text_paragraphs[found], name, number)
            number += 1
            linked += 1
            start = found + 1
    if linked:
        ask_word_to_update_fields(doc)
    return linked > 0
