#!/usr/bin/env python3

import argparse
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

YELLOW = WD_COLOR_INDEX.YELLOW

LINE_SPACING = {
    "МР (Военная топография) 4.1 (ГЗ).docx": 1.3,
    "артиллеристы/МР (Военная топография) 2.1 (ГЗ).docx": 1.3,
    "артиллеристы/МР (Военная топография) 3.1 (ГЗ).docx": 1.3,
    "связисты/МР (Военная топография) 1.2 (ПЗ).docx": 1.3,
    "связисты/МР (Военная топография) 2.2 (ПЗ).docx": 1.3,
    "связисты/МР (Военная топография) 2.3 (ПЗ).docx": 1.3,
    "связисты/МР (Военная топография) 2.4 (ПЗ).docx": 1.3,
    "связисты/МР (Военная топография) 2.5 (ПЗ).docx": 1.3,
}

EXTRA_PAGE_BREAKS = {
    "МР (Военная топография) 4.1 (ГЗ).docx": {
        "III.2. Методическая карта организации занятия",
    },
    "связисты/МР (Военная топография) 2.2 (ПЗ).docx": {
        "III.2. Методическая карта организации занятия",
        "III.3. Критерии оценивания",
    },
    "связисты/МР (Военная топография) 2.3 (ПЗ).docx": {
        "III.2. Методическая карта организации занятия",
        "III.3. Критерии оценивания",
    },
    "связисты/МР (Военная топография) 2.4 (ПЗ).docx": {
        "III.2. Методическая карта организации занятия",
        "III.3. Критерии оценивания",
        "III.4. Параметры адаптации образовательной организации",
        "III.5. Справочный словарь темы",
    },
    "связисты/МР (Военная топография) 2.5 (ПЗ).docx": {
        "III.2. Методическая карта организации занятия",
        "III.3. Критерии оценивания",
    },
}

GLOSSARY = [
    ("топографическая карта", "Топографическая карта — уменьшенное изображение земной поверхности, созданное по математическим правилам с сохранением взаимного расположения объектов и рельефа."),
    ("масштаб", "Масштаб — отношение длины отрезка на карте к длине соответствующего отрезка на местности."),
    ("условные знаки", "Условные знаки — условные обозначения объектов местности, используемые для передачи их свойств и взаимного расположения на карте."),
    ("рельеф", "Рельеф — совокупность неровностей земной поверхности, изображаемых на карте горизонталями и специальными знаками."),
    ("горизонталь", "Горизонталь — линия на карте, соединяющая точки с одинаковой абсолютной высотой."),
    ("высота сечения", "Высота сечения рельефа — разность высот двух смежных горизонталей."),
    ("заложение", "Заложение — расстояние между смежными горизонталями, показывающее крутизну ската."),
    ("абсолютная высота", "Абсолютная высота — высота точки земной поверхности над уровнем моря."),
    ("превышение", "Превышение — разность абсолютных высот двух точек."),
    ("профиль местности", "Профиль местности — изображённое в вертикальном разрезе очертание поверхности по заданному направлению."),
    ("система координат", "Система координат — способ определения положения точки с помощью чисел или углов."),
    ("географические координаты", "Географические координаты — широта и долгота, определяющие положение точки на земной поверхности."),
    ("прямоугольные координаты", "Прямоугольные координаты — координаты точки в плоской системе X и Y, используемой на топографической карте."),
    ("полярная система координат", "Полярная система координат — способ определения положения точки углом и расстоянием от выбранной точки."),
    ("дирекционный угол", "Дирекционный угол — горизонтальный угол от северного направления вертикальной линии километровой сетки по ходу часовой стрелки."),
    ("магнитный азимут", "Магнитный азимут — угол от северного направления магнитного меридиана до направления на объект."),
    ("поправка направления", "Поправка направления — угол, учитываемый при переходе между дирекционным углом и магнитным азимутом."),
    ("ориентирование", "Ориентирование — определение и поддержание нужного направления относительно местности, карты или компаса."),
    ("точка стояния", "Точка стояния — место, в котором находится наблюдатель или объект относительно карты и местности."),
    ("боевые графические документы", "Боевые графические документы — документы, в которых обстановка и замысел отображаются графическими условными знаками."),
    ("стартовая позиция", "Стартовая позиция — исходное место размещения комплекса или средства перед выполнением задачи."),
    ("навигационная аппаратура", "Навигационная аппаратура — технические средства для определения координат, направления и параметров движения."),
    ("спутниковая навигация", "Спутниковая навигация — определение координат и параметров движения с использованием сигналов навигационных спутников."),
    ("компас", "Компас — прибор для определения магнитного направления на местности."),
    ("курвиметр", "Курвиметр — прибор для измерения длины извилистых линий на карте."),
    ("циркуль-измеритель", "Циркуль-измеритель — прибор для переноса и сравнения расстояний на карте."),
]


def norm(text):
    return " ".join(text.split())


def clear_paragraph(paragraph):
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def set_paragraph_text(paragraph, text, bold=None, highlight=False, size=14):
    clear_paragraph(paragraph)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if highlight:
        run.font.highlight_color = YELLOW
    return paragraph


def format_runs(paragraph, bold=None, highlight=False, size=14):
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        if bold is not None:
            run.font.bold = bold
        if highlight:
            run.font.highlight_color = YELLOW


def find_paragraph(doc, needle):
    for paragraph in doc.paragraphs:
        if needle in norm(paragraph.text):
            return paragraph
    raise ValueError(f"Paragraph not found: {needle}")


def replace_front_matter(doc):
    replacements = {
        "Министерство обороны Российской Федерации": "[Наименование образовательной организации]",
        "Московский военный округ": "[Город, регион]",
        "Войсковая часть полевая почта 43103": "Среднее профессиональное образование",
        "п. Калининец – 2026": "[Город] – 2026",
    }
    for paragraph in doc.paragraphs:
        text = norm(paragraph.text)
        if text in replacements:
            set_paragraph_text(paragraph, replacements[text], highlight=True)
    if doc.tables and "УТВЕРЖДАЮ" in doc.tables[0].cell(0, 0).text:
        cell = doc.tables[0].cell(0, 0)
        cell.text = (
            "«УТВЕРЖДАЮ»\n"
            "Директор ___________________ / [ФИО] /\n"
            "«___» __________ 2026 г.\n"
            "Рабочий вариант для педагогического коллектива"
        )
        for paragraph in cell.paragraphs:
            format_runs(paragraph, highlight=True)
    introduction = [
        "Дисциплина «Военная топография» входит в программу подготовки специалистов среднего профессионального образования и обеспечивает формирование знаний и практических умений работы с топографической картой, ориентирования на местности и оценки характеристик местности.",
        "Настоящая методическая разработка построена на компетентностном подходе: предусматривает теоретическое изучение материала, самостоятельную практическую работу студентов, контроль результатов и корректировку ошибок.",
        "Тема занятия, количество учебных часов и учебные вопросы соответствуют исходному учебному плану и сохраняются без изменений при адаптации документа к условиям образовательной организации.",
    ]
    try:
        heading = find_paragraph(doc, "ВВЕДЕНИЕ")
        next_heading = find_paragraph(doc, "МЕТОДИЧЕСКИЕ РЕКОМЕНДАЦИИ")
    except ValueError:
        return
    paragraphs = doc.paragraphs
    start = next(i for i, p in enumerate(paragraphs) if p._p is heading._p) + 1
    end = next(i for i, p in enumerate(paragraphs) if p._p is next_heading._p)
    content = [p for p in paragraphs[start:end] if norm(p.text)]
    for paragraph, text in zip(content, introduction):
        set_paragraph_text(paragraph, text, highlight=True)
    signature = next((p for p in doc.paragraphs if "Старший преподаватель" in p.text), None)
    if signature is not None:
        set_paragraph_text(signature, "Преподаватель ___________________ / [ФИО] /", highlight=True)


def metadata(doc):
    topic = ""
    lesson_type = ""
    for paragraph in doc.paragraphs:
        text = norm(paragraph.text)
        if not topic and text.startswith("по теме:"):
            topic = text.removeprefix("по теме:").strip()
        if not lesson_type and text.startswith("для подготовки и проведения"):
            lesson_type = text.removeprefix("для подготовки и проведения").strip()
    full_text = "\n".join(p.text for p in doc.paragraphs)
    full_text += "\n" + "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    question_headings = [norm(p.text) for p in doc.paragraphs if norm(p.text).startswith("Вопрос №")]
    return {
        "topic": topic,
        "lesson_type": lesson_type,
        "full_text": full_text,
        "question_count": len(question_headings),
    }


def add_paragraph(doc, signature, text="", bold=False, highlight=False, page_break=False, align=None, size=14):
    paragraph = signature.insert_paragraph_before(text)
    format_runs(paragraph, bold=bold, highlight=highlight, size=size)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.page_break_before = page_break
    if align is not None:
        paragraph.alignment = align
    return paragraph


def add_heading(doc, signature, text, page_break=False, main=False):
    return add_paragraph(
        doc,
        signature,
        text,
        bold=True,
        page_break=page_break,
        align=WD_ALIGN_PARAGRAPH.CENTER if main else None,
        size=16 if main else 14,
    )


def add_table(doc, signature, headers, rows, yellow_columns=()):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = {
        2: [5.5, 11.0],
        3: [4.5, 7.0, 5.0],
        4: [2.8, 5.0, 5.0, 4.0],
    }.get(len(headers), [16.5 / len(headers)] * len(headers))
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)
    for index, text in enumerate(headers):
        table.rows[0].cells[index].text = text
    for row in rows:
        cells = table.add_row().cells
        for index, text in enumerate(row):
            cells[index].text = str(text)
    for index, width in enumerate(widths):
        table.columns[index].width = Cm(width)
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            cell.width = Cm(widths[index])
    for row_index, row in enumerate(table.rows):
        for column_index, cell in enumerate(row.cells):
            for paragraph in cell.paragraphs:
                format_runs(
                    paragraph,
                    bold=row_index == 0,
                    highlight=column_index in yellow_columns and row_index > 0,
                    size=14,
                )
                paragraph.paragraph_format.space_after = Pt(3)
                paragraph.paragraph_format.line_spacing = 1.0
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    tr_pr.append(repeat)
    signature._p.addprevious(table._tbl)
    return table


def glossary_for(info):
    text = info["full_text"].lower()
    selected = []
    for keyword, definition in GLOSSARY:
        if keyword.lower() in text:
            selected.append((keyword.capitalize(), definition))
    generic = [
        ("Учебная карта", "Учебная карта — карта, используемая в образовательном процессе для отработки чтения, измерений и ориентирования."),
        ("Рабочая тетрадь", "Рабочая тетрадь — документ студента, в котором фиксируются задания, расчёты, схемы и выводы."),
        ("Самостоятельная работа", "Самостоятельная работа — деятельность студента по выполнению заданий без постоянного непосредственного участия преподавателя."),
    ]
    for keyword, definition in generic:
        if len(selected) >= 8:
            break
        if all(keyword.lower() != item[0].lower() for item in selected):
            selected.append((keyword, definition))
    return selected[:12]


def add_spo_section(doc, info):
    signature = next((p for p in doc.paragraphs if "Преподаватель ___________________" in p.text), None)
    if signature is None:
        signature = next(p for p in doc.paragraphs if "Старший преподаватель" in p.text)
    topic = info["topic"] or "Военная топография"
    add_heading(doc, signature, "III. МЕТОДИЧЕСКОЕ ОБЕСПЕЧЕНИЕ ДЛЯ СРЕДНЕГО ПРОФЕССИОНАЛЬНОГО ОБРАЗОВАНИЯ", page_break=True, main=True)
    add_paragraph(doc, signature, "Раздел адаптирует методическую разработку к компетентностному подходу СПО. Тема занятия, количество учебных часов и учебные вопросы сохранены без изменений.")
    add_paragraph(doc, signature, "Жёлтым цветом выделены участки, которые образовательная организация может изменить под свою рабочую программу и условия проведения занятия.", highlight=True)
    add_heading(doc, signature, "III.1. Планируемые результаты освоения темы")
    add_paragraph(doc, signature, f"Тема: {topic}")
    add_table(
        doc,
        signature,
        ["Результат", "Содержание", "Форма контроля"],
        [
            ("Знания", f"Знание основных понятий, терминов и элементов темы «{topic}».", "Устный или письменный контроль"),
            ("Умения", "Умение применять полученные знания при выполнении заданий по учебным вопросам занятия.", "Проверка выполнения заданий"),
            ("Навыки", "Навыки чтения карты, выполнения измерений, построения схем и оформления результатов.", "Практическая работа"),
            ("Самост.", "Способность планировать работу, проверять результат и исправлять ошибки.", "Наблюдение и самооценка"),
            ("Оформление", "Способность аккуратно вести рабочую тетрадь и представлять результаты работы.", "Проверка рабочей тетради"),
        ],
    )
    add_heading(doc, signature, "III.2. Методическая карта организации занятия")
    add_table(
        doc,
        signature,
        ["Этап", "Деятельность преподавателя и студентов", "Контроль"],
        [
            ("Подготовка", "Преподаватель проверяет готовность студентов и уточняет порядок работы. Студенты повторяют основные понятия и готовят материалы.", "Устный или письменный опрос"),
            ("Изучение", "Преподаватель объясняет понятия с использованием карты. Студенты анализируют карту, записывают определения и примеры.", "Наблюдение и контрольные задания"),
            ("Практика", "Преподаватель показывает последовательность действий и консультирует. Студенты выполняют задания по учебным вопросам с картой и инструментами.", "Проверка результатов"),
            ("Сам. работа", "Преподаватель ставит задания и уточняет требования к отчёту. Студенты выполняют работы в рабочей тетради и оформляют схемы.", "Проверка рабочей тетради"),
            ("Итоги", "Преподаватель обобщает результаты и указывает пути устранения ошибок. Студенты оценивают работу и формулируют выводы.", "Самооценка и обратная связь"),
        ],
    )
    add_heading(doc, signature, "III.3. Критерии оценивания")
    add_table(
        doc,
        signature,
        ["Критерий", "«Зачтено»", "«Требуется доработка»"],
        [
            ("Знание терминов", "Студент правильно называет основные понятия темы и объясняет их смысл.", "Есть ошибки в терминах; необходимо повторить материал."),
            ("Практические умения", "Задания выполнены правильно, результат оформлен и проверен.", "Есть ошибки в измерениях или расчётах; требуется дополнительная отработка."),
            ("Самост.", "Студент планирует работу, проверяет результат и исправляет ошибки.", "Требуется помощь преподавателя."),
            ("Оформление", "Рабочая тетрадь и схемы аккуратны, использованные источники указаны.", "Оформление требует исправления."),
        ],
    )
    add_heading(doc, signature, "III.4. Параметры адаптации образовательной организации")
    add_table(
        doc,
        signature,
        ["Параметр", "Значение для заполнения"],
        [
            ("Наименование образовательной организации", "[указать наименование]"),
            ("Группа и курс", "[указать группу и курс]"),
            ("Преподаватель", "[указать ФИО преподавателя]"),
            ("Компетенции рабочей программы", "[заполнить по рабочей программе]"),
            ("Учебные карты и приборы", "[указать имеющиеся материалы]"),
            ("Локальные критерии оценивания", "[уточнить по положению образовательной организации]"),
        ],
        yellow_columns=(1,),
    )
    add_heading(doc, signature, "III.5. Справочный словарь темы")
    add_table(doc, signature, ["Термин", "Определение"], glossary_for(info))
    add_heading(doc, signature, "IV. САМОСТОЯТЕЛЬНАЯ РАБОТА СТУДЕНТОВ", page_break=True, main=True)
    add_paragraph(doc, signature, "Задания выполняются в рабочей тетради с использованием учебных карт и материалов, выданных преподавателем. Форма отчёта может быть адаптирована образовательной организацией.")
    add_table(
        doc,
        signature,
        ["Этап", "Содержание работы", "Результат"],
        [
            ("Подготовительный", f"Повторить основные понятия темы «{topic}» и оформить словарь терминов.", "Словарь в рабочей тетради"),
            ("Работа по учебным вопросам", "Выполнить задания, соответствующие учебным вопросам занятия, с использованием карт и инструментов.", "Выполненные задания и схемы"),
            ("Практическое применение", "Выполнить расчёты, измерения или ориентирование в соответствии с содержанием занятия.", "Расчёты, схемы или протокол"),
            ("Самоконтроль", "Проверить результат по образцу, отметить ошибки и сформулировать выводы.", "Выводы и перечень ошибок"),
        ],
    )
    add_heading(doc, signature, "V. ПРИЛОЖЕНИЕ 1. РАБОЧАЯ ТЕТРАДЬ СТУДЕНТА", page_break=True, main=True)
    workbook = add_table(
        doc,
        signature,
        ["Поле", "Заполнение"],
        [
            ("ФИО студента", "[заполнить]"),
            ("Группа", "[заполнить]"),
            ("Дата", "[заполнить]"),
            ("Тема", topic),
            ("Результаты выполнения заданий", "[заполнить]"),
            ("Использованные карты и источники", "[заполнить]"),
            ("Выводы по результатам работы", "[заполнить]"),
        ],
        yellow_columns=(1,),
    )
    for paragraph in workbook.rows[4].cells[1].paragraphs:
        for run in paragraph.runs:
            run.font.highlight_color = None
    add_heading(doc, signature, "VI. ПРИЛОЖЕНИЕ 2. ЛИСТ САМООЦЕНКИ", page_break=True, main=True)
    add_table(
        doc,
        signature,
        ["Критерий", "Оценка студента", "Комментарий преподавателя"],
        [
            ("Знания", "[зачёт / не зачёт]", "[заполнить]"),
            ("Умения", "[зачёт / не зачёт]", "[заполнить]"),
            ("Самост.", "[зачёт / не зачёт]", "[заполнить]"),
            ("Оформление", "[зачёт / не зачёт]", "[заполнить]"),
        ],
        yellow_columns=(1, 2),
    )


def apply_layout(doc, relative):
    spacing = LINE_SPACING.get(str(relative))
    break_headings = EXTRA_PAGE_BREAKS.get(str(relative), set())
    paragraphs = list(doc.paragraphs)
    for paragraph in paragraphs:
        if spacing is not None:
            paragraph.paragraph_format.line_spacing = spacing
        if norm(paragraph.text) in break_headings:
            paragraph.paragraph_format.page_break_before = True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if spacing is not None:
                        paragraph.paragraph_format.line_spacing = spacing


def transform(input_path, output_path, relative):
    doc = docx.Document(input_path)
    info = metadata(doc)
    replace_front_matter(doc)
    add_spo_section(doc, info)
    apply_layout(doc, relative)
    doc.core_properties.title = f"Методическая разработка по дисциплине «Военная топография» — СПО: {info['topic']}"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)


def main():
    parser = argparse.ArgumentParser()
    repo = Path(__file__).resolve().parent.parent
    parser.add_argument("--input", default=str(repo / "source" / "materials"))
    parser.add_argument("--output", default=str(repo / "output"))
    args = parser.parse_args()
    source = Path(args.input)
    output = Path(args.output)
    files = sorted(source.rglob("*.docx"))
    if not files:
        raise SystemExit(f"No DOCX files found in {source}")
    for input_path in files:
        relative = input_path.relative_to(source)
        output_path = output / relative
        transform(input_path, output_path, relative)
        print(f"[ok] {relative}")
    print(f"[done] {len(files)} documents")


if __name__ == "__main__":
    main()
