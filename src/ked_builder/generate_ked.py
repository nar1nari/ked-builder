from importlib.resources import files

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from ked_builder.courses import Course, get_courses
from ked_builder.professional_activity import fill_professional_activity_table
from ked_builder.results import get_results
from ked_builder.study_plan import insert_study_plan_tables
from ked_builder.utils import find_paragraph, replace_placeholders

TEMPLATE_DOC = files("ked_builder").joinpath("templates/ked_template.docx")
TEMPLATE_DOC_ENG = files("ked_builder").joinpath("templates/ked_template_eng.docx")

# Заголовок, после которого нужно вставить описание элективных дисциплин.
# Ищем по вхождению подстроки, поэтому регистр и точная пунктуация не важны.
HEADING_ELECTIVES = "Элективті пәндердің сипаттамасы"

FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(11)


def format_requirements(
    requirements: list[str] | None,
    courses_by_number: dict[str, Course],
    language: str = "ru",
) -> str | None:
    if requirements is None:
        return None

    result = []

    for number in requirements:
        if "0" in number:
            if language == "kz":
                result.append("Мектеп курсы")
            elif language == "en":
                result.append("School course")
            else:
                result.append("Школьный курс")
        elif "9" in number:
            if language == "kz":
                result.append("Кәсіби қызмет")
            elif language == "en":
                result.append("Professional activity")
            else:
                result.append("Профессиональная деятельность")
        elif number in courses_by_number:
            course = courses_by_number[number]
            if language == "kz":
                result.append(course.name_kk or number)
            elif language == "en":
                result.append(course.name_en or number)
            else:
                result.append(course.name or number)
        else:
            result.append(number)

    return ", ".join(result)


def _insert_paragraph_after(paragraph: Paragraph) -> Paragraph:
    """
    Создаёт новый пустой абзац сразу ПОСЛЕ заданного - в отличие от
    doc.add_paragraph(), который всегда добавляет абзац в конец документа.
    python-docx не даёт такой метод "из коробки", поэтому абзац создаётся
    напрямую через XML и вставляется соседним элементом.
    """
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    return Paragraph(new_p, paragraph._parent)


def _set_run_font(run) -> None:
    """
    Ставит шрифт Times New Roman 11 на run. Обычного run.font.name
    недостаточно - Word хранит шрифт отдельно для обычных (ascii/hAnsi),
    кириллических/CJK (eastAsia) и специальных (cs) символов, поэтому
    прописываем явно все варианты, иначе кириллица может остаться
    в шрифте абзаца по умолчанию из шаблона.
    """
    run.font.name = FONT_NAME
    run.font.size = FONT_SIZE
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), FONT_NAME)


def _add_title_paragraph(anchor: Paragraph, text: str) -> Paragraph:
    """Название дисциплины: жирный текст, выровнен по центру."""
    p = _insert_paragraph_after(anchor)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = True
    _set_run_font(run)
    return p


def _add_blank_paragraph(anchor: Paragraph) -> Paragraph:
    return _insert_paragraph_after(anchor)


def _add_label_paragraph(
    anchor: Paragraph, label: str, text: str | None, highlight_missing: bool = False
) -> Paragraph:
    """
    Строка вида "[TAB] **Метка:** текст" - таб-отступ, жирная метка,
    обычный текст после неё, весь абзац выровнен по ширине.

    Если highlight_missing=True и text пуст, вместо пропуска значения
    печатается "None" с красной заливкой - сигнал автору документа, что для
    дисциплины не нашёлся преподаватель и поле нужно заполнить вручную
    (используется для "Руководитель программы"/"Бағдарлама жетекшісі").
    """
    p = _insert_paragraph_after(anchor)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    tab_run = p.add_run("\t")
    _set_run_font(tab_run)

    label_run = p.add_run(label)
    label_run.bold = True
    _set_run_font(label_run)

    if text:
        text_run = p.add_run(" " + text)
        _set_run_font(text_run)
    elif highlight_missing:
        missing_run = p.add_run(" None")
        _set_run_font(missing_run)
        missing_run.font.highlight_color = WD_COLOR_INDEX.RED

    return p


def _render_course_block(
    anchor: Paragraph,
    course: Course,
    courses_by_number: dict[str, Course],
    results_ru: dict[str, str],
    results_kz: dict[str, str],
    results_en: dict[str, str] | None = None,
    include_english: bool = False,
) -> Paragraph:
    """
    Вставляет одну дисциплину в документ (казахский блок, затем русский,
    а при include_english - ещё английский) и возвращает последний
    вставленный абзац - новый "якорь" для следующей дисциплины.
    """
    # --- казахский блок ---
    code_kk = course.code_kk.split(" ")[0] if course.code_kk else ""
    anchor = _add_title_paragraph(anchor, f"{code_kk} {course.name_kk or ''}".strip())
    anchor = _add_blank_paragraph(anchor)
    anchor = _add_label_paragraph(
        anchor,
        "Пререквизеттері:",
        format_requirements(course.prerequisites, courses_by_number, "kz"),
    )
    anchor = _add_label_paragraph(
        anchor,
        "Постреквизиттері:",
        format_requirements(course.postrequisites, courses_by_number, "kz"),
    )
    anchor = _add_label_paragraph(anchor, "Оқу мақсаты:", course.goal_kk)
    anchor = _add_label_paragraph(anchor, "Курстың қысқаша мазмұны:", course.summary_kk)
    if course.results is not None:
        anchor = _add_label_paragraph(
            anchor,
            "Оқыту нәтижесі:",
            " ".join(results_kz.get(r, r) for r in course.results),
        )
    anchor = _add_label_paragraph(
        anchor, "Бағдарлама жетекшісі:", course.mentor_kk, highlight_missing=True
    )
    anchor = _add_label_paragraph(anchor, "Кафедра:", course.department)
    anchor = _add_blank_paragraph(anchor)

    # --- русский блок ---
    code_ru = course.code.split(" ")[0] if course.code else ""
    anchor = _add_title_paragraph(anchor, f"{code_ru} {course.name or ''}".strip())
    anchor = _add_blank_paragraph(anchor)
    anchor = _add_label_paragraph(
        anchor,
        "Пререквизиты:",
        format_requirements(course.prerequisites, courses_by_number),
    )
    anchor = _add_label_paragraph(
        anchor,
        "Постреквизиты:",
        format_requirements(course.postrequisites, courses_by_number),
    )
    anchor = _add_label_paragraph(anchor, "Цель изучения:", course.goal)
    anchor = _add_label_paragraph(anchor, "Краткое содержание курса:", course.summary)
    if course.results is not None:
        anchor = _add_label_paragraph(
            anchor,
            "Результаты обучения:",
            " ".join(results_ru.get(r, r) for r in course.results),
        )
    anchor = _add_label_paragraph(
        anchor, "Руководитель программы:", course.mentor, highlight_missing=True
    )
    anchor = _add_label_paragraph(anchor, "Кафедра:", course.department)
    anchor = _add_blank_paragraph(anchor)

    # --- английский блок ---
    if include_english:
        code_en = course.code_en.split(" ")[0] if course.code_en else ""
        anchor = _add_title_paragraph(
            anchor, f"{code_en} {course.name_en or ''}".strip()
        )
        anchor = _add_blank_paragraph(anchor)
        anchor = _add_label_paragraph(
            anchor,
            "Prerequisites:",
            format_requirements(course.prerequisites, courses_by_number, "en"),
            highlight_missing=True,
        )
        anchor = _add_label_paragraph(
            anchor,
            "Postrequisites:",
            format_requirements(course.postrequisites, courses_by_number, "en"),
            highlight_missing=True,
        )
        anchor = _add_label_paragraph(
            anchor, "Course Objective:", course.goal_en, highlight_missing=True
        )
        anchor = _add_label_paragraph(
            anchor, "Course Summary:", course.summary_en, highlight_missing=True
        )
        results_en_text = None
        if course.results is not None and results_en:
            results_en_text = " ".join(
                results_en.get(result, result) for result in course.results
            )
        anchor = _add_label_paragraph(
            anchor, "Learning Outcomes:", results_en_text, highlight_missing=True
        )
        anchor = _add_label_paragraph(
            anchor, "Programme Leader:", course.mentor, highlight_missing=True
        )
        anchor = _add_label_paragraph(
            anchor, "Department:", course.department, highlight_missing=True
        )
        anchor = _add_blank_paragraph(anchor)

    return anchor


def build_ked(
    year: int,
    program_number: str,
    program_name: str,
    program_name_kk: str,
    xlsx_doc: str,
    ru_doc: str,
    kz_doc: str,
    output_doc: str,
    template_doc: str | None = None,
    pps_doc: str | None = None,
    en_doc: str | None = None,
    program_name_en: str | None = None,
) -> None:
    """
    :param year: год набора - подставляется вместо [YEAR], а [END_YEAR]/[YEAR_END]
                 (в шаблоне используется написание "[END_YEAR]") вычисляется
                 как год окончания 4-летнего обучения (year + 4)
    :param program_number: код образовательной программы, например "6В06150" -
                 подставляется вместо [PROGRAM_NUMBER]
    :param program_name: название программы на русском - вместо [PROGRAM_NAME],
                 а также название специальности, по которому в файле ППС
                 (pps_doc) ищутся преподаватели
    :param program_name_kk: название программы на казахском - вместо [PROGRAM_NAME_KK]
    :param pps_doc: (опционально) путь до файла ППС - для каждой дисциплины
                 из него подбираются mentor/mentor_kk (преподаватели на русском
                 и на казахском могут отличаться). Файл необязателен: если его
                 не передать, у всех дисциплин будет "Руководитель программы:
                 None", выделенное красным - как подсказка, что поле нужно
                 заполнить вручную. Красным выделяется и None для отдельных
                 дисциплин, для которых преподаватель не нашёлся в файле ППС -
                 это нормальная ситуация, а не ошибка.
    :param en_doc: (опционально) путь до английской ОП. Если передан, КЭД
                 генерируется по английскому шаблону с трилингвальными
                 таблицами и английским блоком для каждой дисциплины.
    :param program_name_en: название программы на английском - вместо
                 [PROGRAM_NAME_EN].
    """

    include_english = en_doc is not None
    if template_doc is None:
        template_doc = str(TEMPLATE_DOC_ENG if include_english else TEMPLATE_DOC)

    year_end = year + 4

    courses = get_courses(
        xlsx_doc,
        ru_doc,
        kz_doc,
        pps_xlsx_path=pps_doc,
        program_name=program_name,
        en_docx_path=en_doc,
    )
    results_ru = get_results(ru_doc)
    results_kz = get_results(kz_doc, "kz")
    results_en = get_results(en_doc, "en") if en_doc else {}

    courses_by_number = {c.number: c for c in courses if c.number is not None}
    # в каталог элективных дисциплин попадают только дисциплины
    # "Компонента по выбору" (см. Course.is_elective)
    electives = [c for c in courses if c.is_elective]

    missing_kk = [c.name for c in electives if not c.name_kk]
    missing_goal = [c.name for c in electives if not c.goal]
    missing_mentor = [c.name for c in electives if not c.mentor or not c.mentor_kk]
    if missing_kk:
        print("Внимание: нет казахского названия для дисциплин:")
        for name in missing_kk:
            print(f"  - {name}")
    if missing_goal:
        print("Внимание: не найдено описание (goal/summary) для дисциплин:")
        for name in missing_goal:
            print(f"  - {name}")
    if missing_mentor:
        print("Внимание: не найден преподаватель (mentor/mentor_kk) для дисциплин:")
        for name in missing_mentor:
            print(f"  - {name}")

    if include_english:
        missing_en = [
            c.name
            for c in electives
            if not c.name_en or not c.goal_en or not c.summary_en
        ]
        if missing_en:
            print("Внимание: не найдено английское название/описание для дисциплин:")
            for name in missing_en:
                print(f"  - {name}")

    doc = Document(template_doc)

    replace_placeholders(
        doc,
        {
            "[YEAR_END]": str(year_end),
            "[END_YEAR]": str(year_end),
            "[YEAR]": str(year),
            "[PROGRAM_NUMBER]": program_number,
            "[PROGRAM_NAME_KK]": program_name_kk,
            "[PROGRAM_NAME]": program_name,
            "[PROGRAM_NAME_EN]": program_name_en or program_name,
        },
    )

    insert_study_plan_tables(doc, xlsx_doc, include_english=include_english)
    fill_professional_activity_table(doc, ru_doc, kz_doc, en_docx_path=en_doc)

    heading_paragraph = find_paragraph(doc, HEADING_ELECTIVES)
    if heading_paragraph is None:
        raise ValueError(f'Заголовок "{HEADING_ELECTIVES}" не найден в шаблоне')

    anchor = heading_paragraph
    for course in electives:
        anchor = _render_course_block(
            anchor,
            course,
            courses_by_number,
            results_ru,
            results_kz,
            results_en=results_en,
            include_english=include_english,
        )

    doc.save(output_doc)
    print(f"Сохранено: {output_doc} ({len(electives)} дисциплин)")
