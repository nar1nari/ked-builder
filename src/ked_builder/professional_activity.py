from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from ked_builder.utils import find_table_after_any_heading, text_contains

HEADING_RU = "Модель выпускника и квалификационная"
HEADING_KK = "Түлек моделі және біліктілік сипаттамасы"

# Английский ОП может использовать разные формулировки заголовка.
HEADINGS_EN = [
    "Graduate model and qualification characteristics",
    "Graduate model and qualification characteristic",
    "Model of the graduate and qualification characteristics",
    "Graduate model",
]

FONT_NAME = "Times New Roman"
FONT_SIZE = Pt(11)

# В таблице "Модель выпускника ..." (и в ОП, и в шаблоне) 4 раздела идут в
# фиксированном порядке: сфера, объекты, предметы, виды профессиональной
# деятельности. В исходной таблице ОП это одна колонка, где строки
# чередуются: строка-заголовок раздела (индексы 0,2,4,6), затем строка с
# текстом (индексы 1,3,5,7) - отсюда и шаг 2 при переборе.
_FIELDS = ("sphere", "objects", "subjects", "types")

# Заголовки разделов в шаблоне с отдельной таблицей на каждый раздел
# (английский шаблон КЭД). Ключ - поле, значение - фрагменты заголовка.
_SECTION_HEADERS = {
    "sphere": ("Кәсіби қызмет саласы", "FIELD OF PROFESSIONAL ACTIVITY"),
    "objects": ("объектілері", "OBJECTS OF PROFESSIONAL ACTIVITY"),
    "subjects": ("нысандары", "SUBJECTS OF PROFESSIONAL ACTIVITY"),
    "types": ("түрлері", "TYPES OF PROFESSIONAL ACTIVITY"),
}


def get_professional_activity(
    docx_path: str, heading_text: str | list[str]
) -> dict[str, str]:
    """
    Возвращает {"sphere": ..., "objects": ..., "subjects": ..., "types": ...} -
    текст четырёх разделов ("Сфера/Объекты/Предметы/Виды профессиональной
    деятельности") из таблицы, идущей сразу после heading_text в документе ОП.
    heading_text может быть списком вариантов заголовка.
    """
    doc = Document(docx_path)

    headings = [heading_text] if isinstance(heading_text, str) else heading_text
    table = find_table_after_any_heading(doc, headings)
    if table is None:
        raise ValueError("Таблица после заголовка не найдена")

    result: dict[str, str] = {}
    for i, field in enumerate(_FIELDS):
        row_index = 1 + i * 2
        if row_index < len(table.rows):
            result[field] = table.rows[row_index].cells[0].text.strip()

    return result


def _apply_font(run) -> None:
    run.bold = False
    run.font.name = FONT_NAME
    run.font.size = FONT_SIZE
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), FONT_NAME)


def _set_cell_text(cell, text: str | None, highlight_missing: bool = False) -> None:
    """
    Заполняет ячейку текстом, где каждая строка исходного текста (в ОП они
    разделены переносом строки - фактически это пункты списка) становится
    отдельным абзацем-пунктом списка, начинающимся с длинного тире "—".

    Если highlight_missing=True и текст пуст, вместо пустой ячейки
    печатается красное "None" - сигнал, что английские данные не найдены.
    """
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    lines = [line.strip() for line in (text or "").split("\n") if line.strip()]
    if not lines and highlight_missing:
        lines = ["None"]

    paragraphs = cell.paragraphs
    # первый абзац ячейки уже существует - переиспользуем его для первой строки,
    # остальные строки получают новые абзацы через add_paragraph()
    first_p = paragraphs[0]
    for run in list(first_p.runs):
        run._element.getparent().remove(run._element)
    for extra_p in paragraphs[1:]:
        extra_p._p.getparent().remove(extra_p._p)

    for i, line in enumerate(lines):
        p = first_p if i == 0 else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        is_missing = highlight_missing and line == "None"
        prefix = "" if is_missing else ("— " if line else "")
        run = p.add_run(f"{prefix}{line}")
        _apply_font(run)
        if is_missing:
            run.font.highlight_color = WD_COLOR_INDEX.RED


def _find_section_tables(doc: DocumentObject) -> dict[str, object]:
    """
    Ищет таблицы английского шаблона, где каждый раздел профессиональной
    деятельности вынесен в отдельную таблицу из трёх колонок (KK/RU/EN).
    Возвращает {поле: таблица}.
    """
    found: dict[str, object] = {}
    for table in doc.tables:
        if len(table.columns) < 3 or not table.rows:
            continue
        header = " ".join(cell.text for cell in table.rows[0].cells).upper()
        for field, needles in _SECTION_HEADERS.items():
            if field in found:
                continue
            if any(needle.upper() in header for needle in needles):
                found[field] = table
                break
    return found


def fill_professional_activity_table(
    doc: DocumentObject,
    ru_docx_path: str,
    kk_docx_path: str,
    en_docx_path: str | None = None,
) -> None:
    """
    Находит в doc (шаблоне) таблицы профессиональной деятельности и заполняет
    их текстом из документов ОП: казахский, русский и (если передан
    en_docx_path) английский.

    Поддерживаются оба варианта шаблона:
    - текущий: одна таблица с четырьмя разделами и двумя колонками;
    - английский: четыре отдельные таблицы с тремя колонками KK/RU/EN,
      как в образце КЭД.
    """
    ru_data = get_professional_activity(ru_docx_path, HEADING_RU)
    kk_data = get_professional_activity(kk_docx_path, HEADING_KK)

    en_data: dict[str, str] = {}
    if en_docx_path:
        try:
            en_data = get_professional_activity(en_docx_path, HEADINGS_EN)
        except ValueError:
            print(
                "Внимание: в английском ОП не найдена таблица "
                '"Модель выпускника" - английские данные не заполнены.'
            )

    section_tables = _find_section_tables(doc)
    if len(section_tables) == len(_FIELDS):
        for field in _FIELDS:
            table = section_tables[field]
            if len(table.rows) < 2:  # ty: ignore[unsupported-operator]
                table.add_row()
            cells = table.rows[1].cells
            _set_cell_text(cells[0], kk_data.get(field, ""))
            _set_cell_text(cells[1], ru_data.get(field, ""))
            if len(cells) >= 3:
                _set_cell_text(
                    cells[2],
                    en_data.get(field, ""),
                    highlight_missing=bool(en_docx_path),
                )
        return

    target_table = None
    for table in doc.tables:
        if table.rows and text_contains(
            table.rows[0].cells[0].text, "Кәсіби қызмет саласы"
        ):
            target_table = table
            break
    if target_table is None:
        raise ValueError('Таблица "Кәсіби қызмет саласы" не найдена в шаблоне')

    for i, field in enumerate(_FIELDS):
        row_index = 1 + i * 2
        if row_index >= len(target_table.rows):
            continue
        row = target_table.rows[row_index]
        _set_cell_text(row.cells[0], kk_data.get(field, ""))
        _set_cell_text(row.cells[1], ru_data.get(field, ""))
        if en_docx_path and len(row.cells) >= 3:
            _set_cell_text(
                row.cells[2],
                en_data.get(field, ""),
                highlight_missing=True,
            )
