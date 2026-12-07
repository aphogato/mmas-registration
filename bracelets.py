import sys
from pathlib import Path

import pandas as pd
from docx import Document
from docx.shared import Pt
from docxcompose.composer import Composer


# Конфиг
# =========================
BASE_DIR = Path(__file__).parent

INPUT_FILE = BASE_DIR / "data" / "Таблица участников.xlsx"
TEMPLATE_FILE = BASE_DIR / "templates" / "template.docx"

OUTPUT_DIR = BASE_DIR / "output"

EVENT_NAME = "New Year Martial Arts\nChallenge 2026"

DIVISION_COLUMNS = [
    "FJR",
    "FC",
    "FT",
    "FCW",
    "FTW",
    "FI",
    "SP",
    "SC",
    "SK",
    "ST",
    "BP",
    "SD"
]


# Проверка структуры
# =========================
def clean_path(path):
    """Возвращает относительный путь"""
    return path.relative_to(BASE_DIR).as_posix()


def check_structure():
    """Проверяет структуру проекта"""

    if not OUTPUT_DIR.exists():
        OUTPUT_DIR.mkdir(parents=True)
        print(
            f"Создана папка: {OUTPUT_DIR.name}"
        )

    required_files = (
        INPUT_FILE,
        TEMPLATE_FILE
    )

    for file in required_files:
        if not file.exists():
            print(
                f"Ошибка: не найден файл "
                f"{clean_path(file)}."
            )
            sys.exit(1)


# Загрузка данных
# =========================
def load_source():
    """Загружает итоговую таблицу участников"""

    df = pd.read_excel(INPUT_FILE)

    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
    )

    df = df[df["ФИО"].notna()]

    return df


# Вспомогательные функции
# =========================
def clean(value):
    """Преобразует значение ячейки в строку"""
    if pd.isna(value):
        return ""

    return str(value).strip()


def participant_name(row):
    """Возвращает имя участника"""
    return clean(
        row["ФИО"]
    )


def participant_studio(row):
    """Возвращает студию участника"""
    return clean(
        row["Студия"]
    )


def format_divisions(divisions):
    """Возвращает список дивизионов в 1 или 2 строки в зависимости от количества"""
    count = len(divisions)

    if count <= 4:
        return " ".join(divisions)
    else:
        return (
            " ".join(divisions[:3])
            + "\n"
            + " ".join(divisions[3:])
        )

    # запасной вариант
    # return (
    #     " ".join(divisions[:4])
    #     + "\n"
    #     + " ".join(divisions[4:])
    # )


def extract_divisions(row):
    """Возвращает список дивизионов для браслета"""

    value = clean(
        row.get("Список дивизионов", "")
    )

    if not value:
        return ""

    divisions = value.split()

    # Для FJR убираем название формы, если оно попало в список
    divisions = [
        div.split()[0]
        if "FJR" in div
        else div
        for div in divisions
    ]

    return format_divisions(divisions)


# Подготовка данных
# =========================
def build_studios(df):
    """Разбивает участников по студиям и сортирует участников"""

    studios = {}

    for studio, group in sorted(
        df.groupby("Студия"),
        key=lambda item: clean(item[0]).casefold()
    ):

        group = (
            group
            .sort_values(
                by="ФИО",
                key=lambda column: column.str.casefold()
            )
            .reset_index(drop=True)
        )

        studios[studio] = group

    return studios


def flatten_studios(studios):
    """Объединяет участников всех студий в один список"""
    
    participants = []

    for _, group in studios.items():
        for _, row in group.iterrows():
            participants.append(row)

    return participants


# Работа с шаблоном
# =========================
def load_template():
    """Открывает шаблон Word"""

    return Document(TEMPLATE_FILE)


def bracelet_blocks(doc):
    """
    Возвращает список браслетов из таблицы шаблона.

    Каждый браслет:
        - первая строка: название турнира
        - вторая строка: ФИО
        - третья строка: дивизионы
    """

    blocks = []

    for table in doc.tables:

        for row in table.rows:

            for cell in row.cells:

                paragraphs = cell.paragraphs

                for i, paragraph in enumerate(paragraphs):

                    if paragraph.text.strip() != "ФИО":
                        continue

                    if i == 0:
                        continue

                    if i + 1 >= len(paragraphs):
                        continue

                    blocks.append({
                        "event": paragraphs[i - 1],
                        "name": paragraph,
                        "divisions": paragraphs[i + 1]
                    })

    return blocks


def clear_paragraph(paragraph):
    """Полностью очищает содержимое абзаца"""
    p = paragraph._element

    for child in list(p):
        if child.tag.endswith("}pPr"):
            continue

        p.remove(child)


def set_paragraph_text(paragraph, text):
    """Заменяет текст абзаца, сохраняя оформление первого run"""

    if paragraph.runs:

        first_run = paragraph.runs[0]

        font_name = first_run.font.name
        font_size = first_run.font.size

        bold = first_run.bold
        italic = first_run.italic
        underline = first_run.underline

        clear_paragraph(paragraph)

        run = paragraph.add_run(text)

        run.bold = bold
        run.italic = italic
        run.underline = underline

        run.font.name = font_name
        run.font.size = font_size

    else:
        paragraph.text = text


def set_event_text(paragraph, text):
    """
    Устанавливает название турнира:
    Times New Roman, 13 pt, жирный.
    """
    clear_paragraph(paragraph)

    parts = str(text).split("\n")

    for index, part in enumerate(parts):

        run = paragraph.add_run(part)

        run.font.name = "Times New Roman"
        run.font.size = Pt(13)
        run.bold = True

        if index < len(parts) - 1:
            run.add_break()


def fill_bracelet(block, participant):
    """Заполняет один браслет"""
    set_event_text(
        block["event"],
        EVENT_NAME
    )

    set_paragraph_text(
        block["name"],
        participant_name(participant)
    )

    set_paragraph_text(
        block["divisions"],
        extract_divisions(participant)
    )


def append_template_tables(doc):
    """Добавляет таблицы браслетов из шаблона"""

    template = load_template()

    for table in template.tables:
        new_table = doc.add_table(
            rows=len(table.rows),
            cols=len(table.columns)
        )

        for r, row in enumerate(table.rows):
            for c, cell in enumerate(row.cells):
                new_cell = new_table.cell(r, c)

                # удаляем стандартный абзац
                new_cell.text = ""

                for paragraph in cell.paragraphs:
                    new_paragraph = new_cell.add_paragraph(
                        paragraph.text
                    )

                    if paragraph.runs:
                        source = paragraph.runs[0]

                        for run in new_paragraph.runs:
                            run.font.name = source.font.name
                            run.font.size = source.font.size
                            run.bold = source.bold


def remove_empty_blocks(doc, blocks, used_count):
    """Удаляет незаполненные браслеты из шаблона"""
    for block in blocks[used_count:]:
        for paragraph in block.values():
            paragraph._element.getparent().remove(
                paragraph._element
            )


def remove_empty_paragraphs_before_tables(doc):
    """Удаляет пустые абзацы между таблицами"""
    body = doc.element.body

    elements = list(body)

    for i, element in enumerate(elements[:-1]):

        # ищем пустой абзац
        if not element.tag.endswith("}p"):
            continue

        text = "".join(
            node.text or ""
            for node in element.iter()
            if node.tag.endswith("}t")
        )

        if text.strip():
            continue

        next_element = elements[i + 1]

        # если после него таблица —
        # скорее всего это служебный абзац
        if next_element.tag.endswith("}tbl"):
            body.remove(element)


def merge_bracelet_files():
    """Объединяет файлы браслетов и удаляет промежуточные"""

    files = sorted(
        OUTPUT_DIR.glob("Браслеты_*.docx")
    )

    if not files:
        print("Файлы для объединения не найдены")
        return

    output_file = OUTPUT_DIR / "браслеты.docx"

    master = Document(files[0])

    composer = Composer(master)

    for file in files[1:]:

        doc = Document(file)

        composer.append(doc)

    composer.save(output_file)

    # удаляем пустые абзацы
    doc = Document(output_file)

    remove_empty_paragraphs_before_tables(doc)

    doc.save(output_file)

    # удаляем промежуточные файлы
    # for file in files:
    #     file.unlink()

    print(
        f"Создан файл: {output_file}"
    )


# Main
# =========================
def main():
    check_structure()

    source = load_source()

    # Сортировка участников:
    # студия -> ФИО
    studios = build_studios(source)

    participants = []

    for _, group in studios.items():
        for _, participant in group.iterrows():
            participants.append(participant)

    template = load_template()

    bracelet_count = len(
        bracelet_blocks(template)
    )

    file_number = 1

    for start in range(
        0,
        len(participants),
        bracelet_count
    ):

        batch = participants[
            start:start + bracelet_count
        ]

        doc = load_template()

        blocks = bracelet_blocks(doc)

        for index, participant in enumerate(batch):

            fill_bracelet(
                blocks[index],
                participant
            )

        # удаляем незаполненные браслеты
        if len(batch) < bracelet_count:

            remove_empty_blocks(
                doc,
                blocks,
                len(batch)
            )

        output = OUTPUT_DIR / (
            f"Браслеты_{file_number:03}.docx"
        )

        doc.save(output)

        print(
            f"Создан файл: {output} "
            f"({start + 1}-{start + len(batch)})"
        )

        file_number += 1

    merge_bracelet_files()


if __name__ == "__main__":
    main()
