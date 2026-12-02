import os

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

# Если текста на слайде больше, чем это число символов, считаем,
# что текста слишком много и его стоит сократить.
MAX_CHARACTERS_PER_SLIDE = 400
MIN_PICTURE_DPI = 72  # меньше - на проекторе картинка будет размытой
MAX_STRETCH = 0.06  # картинка растянута, если пропорции отличаются больше чем на 6%
EDGE_TOLERANCE = Emu(91440)  # 0,1 дюйма: чуть-чуть за краем - не считаем
MIN_FONT_SIZE_PT = 12  # мельче с последнего ряда не прочитать
SHORT_TEXT = 25  # короткие подписи и номера слайдов бывают мелкими - их не считаем
MAX_FONTS = 3  # больше трёх разных шрифтов - презентация выглядит пёстро


def validate_pptx_file(file_path):
    if not file_path or not os.path.isfile(file_path):
        raise ValueError("Файл презентации не найден.")

    if not file_path.lower().endswith(".pptx"):
        raise ValueError("Можно выбрать только файл с расширением .pptx.")

    return True


def get_slide_title(slide):
    # Не у каждого слайда есть заголовок (например, у слайда с одной картинкой).
    if slide.shapes.title is None:
        return ""

    if slide.shapes.title.text is None:
        return ""

    return slide.shapes.title.text


def count_characters_on_slide(slide):
    total_characters = 0

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue

        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                total_characters += len(run.text)

    return total_characters


def check_title_ends_with_dot(slide_number, title, issues_list):
    title = title.strip()

    if title.endswith("."):
        issues_list.append(
            {
                "slide_number": slide_number,
                "issue_type": "Точка в конце заголовка",
                "details": "Заголовок «" + title + "» заканчивается точкой. По правилам оформления точка в конце заголовка не ставится.",
            }
        )


def check_too_much_text(slide_number, character_count, issues_list):
    if character_count > MAX_CHARACTERS_PER_SLIDE:
        issues_list.append(
            {
                "slide_number": slide_number,
                "issue_type": "Слишком длинный текст на слайде",
                "details": "На слайде " + str(character_count) + " символов текста. Рекомендуется не больше " + str(MAX_CHARACTERS_PER_SLIDE) + ".",
            }
        )


def add_issue(issues_list, slide_number, issue_type, details):
    issues_list.append({"slide_number": slide_number, "issue_type": issue_type, "details": details})


def all_shapes(shapes):
    # фигуры слайда вместе с теми, что лежат внутри групп
    result = []
    for shape in shapes:
        result.append(shape)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            result += all_shapes(shape.shapes)
    return result


def is_picture(shape):
    # обычная картинка или картинка, вставленная в рамку макета
    try:
        shape.image
    except (AttributeError, ValueError):
        return False
    return True


def picture_name(shape):
    return "Картинка «" + shape.name + "»"


def check_picture_quality(slide_number, shape, issues_list):
    width_px, height_px = shape.image.size
    if not shape.width or not shape.height or not width_px or not height_px:
        return
    # часть картинки могли обрезать - считаем только видимую часть
    visible_w = 1 - shape.crop_left - shape.crop_right
    visible_h = 1 - shape.crop_top - shape.crop_bottom
    if visible_w <= 0 or visible_h <= 0:
        return
    width_px *= visible_w
    height_px *= visible_h

    dpi = width_px / Emu(shape.width).inches
    if dpi < MIN_PICTURE_DPI:
        add_issue(issues_list, slide_number, "Размытая картинка",
                  picture_name(shape) + " маленькая (" + str(round(width_px)) + "×" + str(round(height_px)) +
                  " точек), а на слайде растянута крупно - на экране она будет мутной. "
                  "Найдите картинку большего размера.")

    picture_ratio = width_px / height_px
    shape_ratio = shape.width / shape.height
    if abs(shape_ratio / picture_ratio - 1) > MAX_STRETCH:
        add_issue(issues_list, slide_number, "Картинка растянута",
                  picture_name(shape) + " сплющена или растянута: пропорции не совпадают с исходными. "
                  "Тяните её за угол с зажатым Shift или нажмите «Сброс рисунка» в PowerPoint.")


def check_off_slide(slide_number, shape, slide_width, slide_height, issues_list):
    # фигура вылезает за край слайда - на показе её часть будет не видна
    if shape.left is None or shape.width is None:
        return
    if (shape.left < -EDGE_TOLERANCE or shape.top < -EDGE_TOLERANCE
            or shape.left + shape.width > slide_width + EDGE_TOLERANCE
            or shape.top + shape.height > slide_height + EDGE_TOLERANCE):
        if is_picture(shape):
            what = picture_name(shape)
        else:
            what = "Объект «" + shape.name + "»"
        add_issue(issues_list, slide_number, "Выходит за край слайда",
                  what + " частично за краем слайда - эту часть на показе не увидят.")


def small_font_sizes(shapes):
    sizes = []
    for shape in shapes:
        if not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            if len(paragraph.text.strip()) < SHORT_TEXT:
                continue
            for run in paragraph.runs:
                if run.text.strip() and run.font.size is not None and run.font.size.pt < MIN_FONT_SIZE_PT:
                    sizes.append(run.font.size.pt)
    return sizes


def font_names(shapes):
    names = set()
    for shape in shapes:
        if not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.text.strip() and run.font.name:
                    names.add(run.font.name)
    return names


def analyze_presentation(file_path):
    validate_pptx_file(file_path)
    presentation = Presentation(file_path)

    issues_list = []
    slide_number = 0
    used_fonts = set()
    slide_width = presentation.slide_width
    slide_height = presentation.slide_height

    for slide in presentation.slides:
        slide_number += 1

        title = get_slide_title(slide)
        check_title_ends_with_dot(slide_number, title, issues_list)

        character_count = count_characters_on_slide(slide)
        check_too_much_text(slide_number, character_count, issues_list)

        shapes = all_shapes(slide.shapes)
        pictures = 0
        for shape in shapes:
            if is_picture(shape):
                pictures += 1
                check_picture_quality(slide_number, shape, issues_list)
        for shape in slide.shapes:  # у фигур внутри группы свои координаты, их не проверяем
            check_off_slide(slide_number, shape, slide_width, slide_height, issues_list)

        sizes = small_font_sizes(shapes)
        if sizes:
            add_issue(issues_list, slide_number, "Мелкий шрифт",
                      "Есть текст размером " + str(int(min(sizes))) + " пт. С дальних рядов его не прочитать - "
                      "делайте не меньше " + str(MIN_FONT_SIZE_PT) + " пт.")

        if pictures == 0 and title.strip() == "" and character_count == 0:
            add_issue(issues_list, slide_number, "Пустой слайд",
                      "На слайде нет ни текста, ни картинок. Заполните его или удалите.")

        used_fonts |= font_names(shapes)

    if len(used_fonts) > MAX_FONTS:
        add_issue(issues_list, 0, "Слишком много шрифтов",
                  "Разных шрифтов в презентации: " + str(len(used_fonts)) + " (" + ", ".join(sorted(used_fonts)) + ")" +
                  ". Лучше оставить один-два - так слайды выглядят аккуратнее.")

    return issues_list
