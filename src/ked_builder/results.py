from docx import Document

from ked_builder.utils import find_table_after_any_heading

HEADING_RU = "Формируемые результаты обучения"
HEADING_KK = "Білім беру бағдарламасын оқытудың қалыптастырылатын нәтижелері"

# Английский ОП может быть переведён разными формулировками, поэтому ищем
# таблицу по нескольким вариантам заголовка.
HEADINGS_EN = [
    "Formed learning outcomes",
    "Learning outcomes formed by the educational program",
    "Learning outcomes of the educational program",
    "Learning outcomes of the educational programme",
    "Formable learning outcomes",
    "The formed learning outcomes",
]


def get_results(docx_path: str, language: str = "ru") -> dict[str, str]:
    results = {}
    doc = Document(docx_path)

    if language == "en":
        headings = HEADINGS_EN
    elif language == "kz":
        headings = [HEADING_KK]
    else:
        headings = [HEADING_RU]

    table = find_table_after_any_heading(doc, headings)
    if table is None:
        # Для необязательного английского документа отсутствие раздела -
        # не ошибка: значения останутся пустыми и будут выделены в КЭД.
        if language == "en":
            print(
                "Внимание: в английском ОП не найдена таблица "
                "результатов обучения - английские результаты не заполнены."
            )
            return {}
        raise ValueError("Таблица с результатами обучения не найдена")

    for row in table.rows:
        cells = row.cells
        results[cells[0].text.strip()] = cells[1].text.strip()

    return results
